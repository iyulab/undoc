//! Opening a compound file, with the tolerance readers in the wild have for damage that does not
//! touch the streams being read.
//!
//! The `cfb` crate's [`cfb::CompoundFile::open`] validates permissively. A file-allocation table
//! that lists more sectors than the file holds -- the last FAT sector is always whole, and writers
//! fill its unused entries with `FREESECT`, with `ENDOFCHAIN` (the regression file of Apache POI
//! bug 47950 does) or leave the sectors off the end of the file -- is cut to the file; a chain that
//! runs past the end, or into a sector another chain already uses, is ended there, and so is a
//! MiniFAT entry that points where another already does. POI, `olefile` and Microsoft's own readers
//! open such files. A stream whose chain was ended early is not read short: reading it is an error.
//!
//! The header and the DIFAT sectors list the sectors of the table, each once ([MS-CFB] 2.5). The
//! crate refuses a list that names a sector twice before reading that sector again (zeros, which
//! some writers leave where `FREESECT` belongs, are skipped), so opening a file takes memory in
//! proportion to the file.

#[cfg(any(test, feature = "doc", feature = "xls", feature = "ppt"))]
use std::io::Cursor;
use std::io::{Read, Seek};

/// A compound file over borrowed bytes.
#[cfg(any(test, feature = "doc", feature = "xls", feature = "ppt"))]
pub(crate) type Container<'a> = cfb::CompoundFile<Cursor<&'a [u8]>>;

/// Open the compound file in `data`.
#[cfg(any(test, feature = "doc", feature = "xls", feature = "ppt"))]
pub(crate) fn open(data: &[u8]) -> std::io::Result<Container<'_>> {
    open_reader(Cursor::new(data))
}

/// Open the compound file `reader` holds.
pub(crate) fn open_reader<R: Read + Seek>(reader: R) -> std::io::Result<cfb::CompoundFile<R>> {
    cfb::CompoundFile::open(reader)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    /// The value a FAT entry has for the last sector of a chain.
    const ENDOFCHAIN: u32 = 0xFFFF_FFFE;
    /// The value of a FAT or DIFAT entry that names nothing.
    const FREESECT: u32 = 0xFFFF_FFFF;

    fn u32_at(data: &[u8], at: usize) -> Option<u32> {
        Some(u32::from_le_bytes(data.get(at..at + 4)?.try_into().ok()?))
    }

    /// A compound file (512-byte sectors) holding one small stream, in bytes, and how many of its
    /// sectors, header excluded, hold something.
    fn small_file() -> (Vec<u8>, usize) {
        let mut file =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))
                .unwrap();
        file.create_stream("/Data")
            .unwrap()
            .write_all(b"hello compound file")
            .unwrap();
        file.flush().unwrap();
        let data = file.into_inner().into_inner();
        // The first FAT sector's id is in the header's DIFAT; entries from the last used sector
        // on are free.
        let fat_at = (u32_at(&data, 76).unwrap() as usize + 1) * 512;
        let used = (0..128)
            .filter(|&i| u32_at(&data, fat_at + i * 4).unwrap() != FREESECT)
            .max()
            .unwrap()
            + 1;
        (data, used)
    }

    fn read_data(container: &mut Container<'_>) -> Vec<u8> {
        let mut out = Vec::new();
        container
            .open_stream("/Data")
            .unwrap()
            .read_to_end(&mut out)
            .unwrap();
        out
    }

    #[test]
    fn a_fat_whose_unused_entries_are_end_of_chain_is_opened() {
        let (mut whole, used) = small_file();
        // The unused entries of the FAT, as POI's bug 47950 file has them: ENDOFCHAIN.
        let fat_at = (u32_at(&whole, 76).unwrap() as usize + 1) * 512;
        for entry in used..128 {
            let at = fat_at + entry * 4;
            whole[at..at + 4].copy_from_slice(&ENDOFCHAIN.to_le_bytes());
        }
        let mut container = open(&whole).expect("the entries past the end are unused, it opens");
        assert_eq!(read_data(&mut container), b"hello compound file");
    }

    #[test]
    fn a_file_that_lacks_a_used_sector_stays_an_error() {
        let (whole, used) = small_file();
        // Cut into the sectors the FAT marks as used: a truncated file, not a short one.
        let cut = &whole[..512 * used];
        // Refused on opening, or when the stream that ran into the missing sector is read --
        // never read short without an error.
        if let Ok(mut container) = open(cut) {
            let mut out = Vec::new();
            let read = container
                .open_stream("/Data")
                .and_then(|mut stream| stream.read_to_end(&mut out));
            assert!(
                read.is_err(),
                "read {out:?} from a file that lacks its sector"
            );
        }
    }

    #[test]
    fn a_difat_sector_filled_with_zeros_is_still_opened() {
        let (mut data, _) = small_file();
        // A DIFAT sector the file does not need, filled with zeros instead of `FREESECT`.
        let added = (data.len() / 512 - 1) as u32;
        data.extend([0u8; 508]);
        data.extend(ENDOFCHAIN.to_le_bytes());
        data[68..72].copy_from_slice(&added.to_le_bytes());
        data[72..76].copy_from_slice(&1u32.to_le_bytes());
        assert!(
            cfb::CompoundFile::open(Cursor::new(&data[..])).is_ok(),
            "the cfb crate refuses it, so this proves nothing"
        );
        let mut container = open(&data).expect("the zeros are filler, not 127 more FAT sectors");
        assert_eq!(read_data(&mut container), b"hello compound file");
    }

    /// A compound file (512-byte sectors) whose two small streams live in the mini stream: `/A`
    /// over mini sectors 0-2, `/B` in mini sector 3.
    fn mini_file() -> Vec<u8> {
        let mut file =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))
                .unwrap();
        file.create_stream("/A")
            .unwrap()
            .write_all(&[b'a'; 150])
            .unwrap();
        file.create_stream("/B").unwrap().write_all(b"bee").unwrap();
        file.flush().unwrap();
        file.into_inner().into_inner()
    }

    fn read(container: &mut Container<'_>, name: &str) -> Vec<u8> {
        let mut out = Vec::new();
        container
            .open_stream(name)
            .unwrap()
            .read_to_end(&mut out)
            .unwrap();
        out
    }

    #[test]
    fn a_mini_sector_pointed_to_twice_ends_the_second_chain() {
        let mut data = mini_file();
        // The MiniFAT's first sector, and in it the entry of `/B`'s only mini sector: it ends the
        // chain. Make it point into `/A` instead, as an entry the writer left stale would.
        let minifat_at = (u32_at(&data, 60).unwrap() as usize + 1) * 512;
        assert_eq!(u32_at(&data, minifat_at + 3 * 4), Some(ENDOFCHAIN));
        data[minifat_at + 12..minifat_at + 16].copy_from_slice(&1u32.to_le_bytes());
        let mut container = open(&data).expect("the second pointer ends its chain");
        assert_eq!(read(&mut container, "/A"), vec![b'a'; 150]);
        assert_eq!(read(&mut container, "/B"), b"bee");
    }

    #[test]
    fn unused_mini_sectors_filled_with_zeros_are_opened() {
        let mut data = mini_file();
        // The mini stream grown to 8 mini sectors (it fits in the sector it has), its unused
        // MiniFAT entries 4-7 left as zeros instead of FREESECT: each points to mini sector 0.
        let root = (u32_at(&data, 48).unwrap() as usize + 1) * 512;
        data[root + 120..root + 124].copy_from_slice(&512u32.to_le_bytes());
        let minifat_at = (u32_at(&data, 60).unwrap() as usize + 1) * 512;
        for entry in 4..8 {
            assert_eq!(u32_at(&data, minifat_at + entry * 4), Some(FREESECT));
            data[minifat_at + entry * 4..minifat_at + entry * 4 + 4].fill(0);
        }
        let mut container = open(&data).expect("only the repeated pointers end their chains");
        assert_eq!(read(&mut container, "/A"), vec![b'a'; 150]);
        assert_eq!(read(&mut container, "/B"), b"bee");
    }

    #[test]
    fn an_intact_file_is_opened_untouched() {
        let (whole, _) = small_file();
        let mut container = open(&whole).unwrap();
        assert_eq!(read_data(&mut container), b"hello compound file");
    }

    /// A compound file (512-byte sectors) with two streams in regular sectors, `/Big` (8 KiB) and
    /// `/Other` (4 KiB), and `/Big`'s chain of sectors as the FAT lists it.
    fn two_stream_file() -> (Vec<u8>, Vec<u32>) {
        let mut file =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))
                .unwrap();
        file.create_stream("/Big")
            .unwrap()
            .write_all(&[b'b'; 8192])
            .unwrap();
        file.create_stream("/Other")
            .unwrap()
            .write_all(&[b'o'; 4096])
            .unwrap();
        file.flush().unwrap();
        let data = file.into_inner().into_inner();
        let fat_at = (u32_at(&data, 76).unwrap() as usize + 1) * 512;
        let next = |sector: u32| u32_at(&data, fat_at + sector as usize * 4).unwrap();
        // The directory's entries are 128 bytes; find `/Big` by its UTF-16 name.
        let dir_at = (u32_at(&data, 48).unwrap() as usize + 1) * 512;
        let name: Vec<u8> = "Big".encode_utf16().flat_map(u16::to_le_bytes).collect();
        let entry = (0..4)
            .map(|e| dir_at + e * 128)
            .find(|&at| data[at..at + name.len()] == name[..])
            .unwrap();
        let mut chain = vec![u32_at(&data, entry + 116).unwrap()];
        while next(*chain.last().unwrap()) <= 0xFFFF_FFFA {
            chain.push(next(*chain.last().unwrap()));
        }
        assert_eq!(chain.len(), 16, "8 KiB in 512-byte sectors");
        (data, chain)
    }

    /// What reading `name` gives: `None` when the file is refused on opening.
    fn read_whole(data: &[u8], name: &str) -> Option<std::io::Result<Vec<u8>>> {
        let mut container = open(data).ok()?;
        let mut out = Vec::new();
        Some(
            container
                .open_stream(name)
                .and_then(|mut stream| stream.read_to_end(&mut out))
                .map(|_| out),
        )
    }

    #[test]
    fn a_regular_stream_cut_mid_chain_is_not_read_short() {
        let (data, chain) = two_stream_file();
        let cut = (chain[8] as usize + 1) * 512;
        let read = read_whole(&data[..cut], "/Big").expect("the directory and FAT are whole");
        assert!(read.is_err(), "read {} bytes of 8192", read.unwrap().len());
    }

    #[test]
    fn a_chain_ended_where_it_runs_into_another_is_not_read_short() {
        let (mut data, chain) = two_stream_file();
        let fat_at = (u32_at(&data, 76).unwrap() as usize + 1) * 512;
        // `/Big`'s fourth sector made to point at its sixth, which its fifth already points to:
        // one of the two pointers ends its chain there, and `/Big` is short of its length.
        let at = fat_at + chain[3] as usize * 4;
        data[at..at + 4].copy_from_slice(&chain[5].to_le_bytes());
        let big = read_whole(&data, "/Big").expect("the directory and FAT are whole");
        assert!(big.is_err(), "read {} bytes of 8192", big.unwrap().len());
        let other = read_whole(&data, "/Other").expect("the directory and FAT are whole");
        assert_eq!(other.unwrap(), vec![b'o'; 4096]);
    }
}
