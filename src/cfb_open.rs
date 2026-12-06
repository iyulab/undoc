//! Opening a compound file: with the tolerance readers in the wild have for a file-allocation
//! table that lists more sectors than the file holds, and without taking a file's word for how
//! long that table is.
//!
//! The last sector of the FAT is always whole, so for a file whose sector count is not a multiple
//! of the FAT's capacity the table has entries for sectors past the end of the file. Nothing
//! points at them, so they do not matter ([MS-CFB] 2.3 calls them unused) -- though writers fill
//! them with `FREESECT`, with `ENDOFCHAIN` (the Word document that is the regression file of
//! Apache POI bug 47950 does), or leave the sectors off the end of the file. POI, `olefile` and
//! Microsoft's own readers open such files. The `cfb` crate refuses the ones whose unused
//! entries are not `FREESECT` (`Malformed FAT (FAT has 128 entries, but file has only 52
//! sectors)`), so those are padded with the missing sectors first -- only when every entry past the
//! end of the file is that `ENDOFCHAIN` filler and no entry inside the file, and none of the
//! header's start sectors, points past the end of it; a file that does is truncated and stays an
//! error. Only the table's last sector can reach past the end, so a table that claims a whole
//! further sector is not padded for either.
//!
//! The header and the DIFAT sectors list the sectors of the table, each once ([MS-CFB] 2.5). The
//! `cfb` crate reads one sector for every entry of that list before it checks the entries against
//! each other, so a list that repeats a sector makes it hold up to 127 times the file (1023 times
//! with 4 KiB sectors). [`open_reader`] refuses a list longer than the file before the crate sees
//! it.
//!
//! TODO: remove the padding once the `cfb` crate opens such a file itself.
//! TODO(upstream: https://github.com/mdsteele/rust-cfb/issues/98): remove the list check once the
//! crate bounds the table by the file.

use std::borrow::Cow;
use std::collections::HashSet;
use std::io::{self, Cursor, Read, Seek, SeekFrom};

/// A compound file over bytes that may have been padded to the FAT's length.
pub(crate) type Container<'a> = cfb::CompoundFile<Cursor<Cow<'a, [u8]>>>;

/// The largest id of a sector that holds data; above it are the special values (`DIFSECT`,
/// `FATSECT`, `ENDOFCHAIN`, `FREESECT`).
const MAX_REGULAR_SECTOR: u32 = 0xFFFF_FFFA;
/// The value a FAT entry has for the last sector of a chain.
const ENDOFCHAIN: u32 = 0xFFFF_FFFE;
/// The header's DIFAT holds the first 109 FAT sector ids.
const HEADER_DIFAT: usize = 109;
/// The value of a DIFAT entry, or of a FAT entry, that names nothing.
const FREESECT: u32 = 0xFFFF_FFFF;
/// The bytes a compound file begins with.
const SIGNATURE: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

/// Open the compound file in `data`.
pub(crate) fn open(data: &[u8]) -> io::Result<Container<'_>> {
    match open_reader(Cursor::new(Cow::Borrowed(data))) {
        Ok(container) => Ok(container),
        Err(error) => {
            let padded = padded(data);
            let repaired = minifat_repaired(padded.as_deref().unwrap_or(data));
            match repaired.or(padded) {
                Some(bytes) => open_reader(Cursor::new(Cow::Owned(bytes))),
                None => Err(error),
            }
        }
    }
}

/// [`cfb::CompoundFile::open`], once the file's list of FAT sectors has been found to be no longer
/// than the file.
pub(crate) fn open_reader<R: Read + Seek>(mut reader: R) -> io::Result<cfb::CompoundFile<R>> {
    check_fat_sector_list(&mut reader)?;
    cfb::CompoundFile::open(reader)
}

/// Refuse a compound file whose header and DIFAT sectors list more FAT sectors than the file has.
///
/// The list is gathered and trimmed as the `cfb` crate gathers and trims it, so that what is
/// counted is what the crate would read. Anything else wrong with the file is left for the crate
/// to report. The list may exceed the file by the header's 109 slots, which a small file with a
/// carelessly filled header can do and which costs at most that many sectors.
fn check_fat_sector_list<R: Read + Seek>(reader: &mut R) -> io::Result<()> {
    let length = reader.seek(SeekFrom::End(0))?;
    let mut header = [0u8; 512];
    if length < header.len() as u64 {
        return Ok(());
    }
    reader.seek(SeekFrom::Start(0))?;
    reader.read_exact(&mut header)?;
    let sector_len: usize = match u16::from_le_bytes([header[30], header[31]]) {
        9 => 512,
        12 => 4096,
        _ => return Ok(()),
    };
    if header[..8] != SIGNATURE {
        return Ok(());
    }
    // The header takes the first sector's length; the last sector may be cut short.
    let sectors = length.div_ceil(sector_len as u64).saturating_sub(1);
    let word = |at: usize| u32_at(&header, at).unwrap_or(FREESECT);

    let mut listed: Vec<u32> = (0..HEADER_DIFAT).map(|slot| word(76 + slot * 4)).collect();
    let mut seen = HashSet::new();
    let mut next = word(68);
    let mut sector = vec![0u8; sector_len];
    // A chain that leaves the file or returns to itself is the crate's error to report; it stops
    // there before reading any FAT sector.
    while next <= MAX_REGULAR_SECTOR && u64::from(next) < sectors && seen.insert(next) {
        reader.seek(SeekFrom::Start((u64::from(next) + 1) * sector_len as u64))?;
        if reader.read_exact(&mut sector).is_err() {
            return Ok(());
        }
        let entries = sector_len / 4 - 1;
        listed.extend((0..entries).filter_map(|entry| u32_at(&sector, entry * 4)));
        next = u32_at(&sector, entries * 4).unwrap_or(FREESECT);
    }
    // Some writers fill a DIFAT sector with zeros where `FREESECT` belongs.
    let declared = word(44) as usize;
    while listed.len() > HEADER_DIFAT && listed.len() > declared && listed.last() == Some(&0) {
        listed.pop();
    }
    while listed.last() == Some(&FREESECT) {
        listed.pop();
    }
    if listed.len() as u64 > sectors + HEADER_DIFAT as u64 {
        return Err(io::Error::new(
            io::ErrorKind::InvalidData,
            format!(
                "Malformed DIFAT (it lists {} FAT sectors, but the file has only {sectors} sectors)",
                listed.len()
            ),
        ));
    }
    Ok(())
}

fn u32_at(data: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(
        data.get(at..at.checked_add(4)?)?.try_into().ok()?,
    ))
}

/// `data` with each MiniFAT entry that points where another already does, or past the mini
/// stream, made the end of its chain -- what the `cfb` crate's own permissive validation does on
/// its main branch (`89a0a22`, not yet in a release; 0.16 refuses the file with `mini sector N
/// pointed to twice`). Only the entries the mini stream covers are looked at, as the crate
/// truncates the rest. `None` when there is nothing to change or the file's tables cannot be
/// followed (it then stays the crate's error).
///
/// TODO(upstream: https://github.com/mdsteele/rust-cfb/commit/89a0a22): remove once a `cfb`
/// release repairs the MiniFAT itself.
fn minifat_repaired(data: &[u8]) -> Option<Vec<u8>> {
    let sector = match u16::from_le_bytes(data.get(30..32)?.try_into().ok()?) {
        9 => 512,
        12 => 4096,
        _ => return None,
    };
    let fat_sectors = u32_at(data, 44)? as usize;
    if fat_sectors > HEADER_DIFAT {
        return None;
    }
    let entries = sector / 4;
    // Checked: a free or end-of-chain id (0xFFFFFFFF) plus one overflows a 32-bit `usize`.
    let offset = |id: u32| (id as usize).checked_add(1)?.checked_mul(sector);
    let mut fat = Vec::with_capacity(fat_sectors * entries);
    for index in 0..fat_sectors {
        let base = offset(u32_at(data, 76 + index * 4)?)?;
        for entry in 0..entries {
            fat.push(u32_at(data, base.checked_add(entry * 4)?)?);
        }
    }
    // The MiniFAT's sectors, by its chain in the FAT; a chain that loops is no table.
    let mut minifat_sectors = Vec::new();
    let mut seen = HashSet::new();
    let mut id = u32_at(data, 60)?;
    while id <= MAX_REGULAR_SECTOR {
        if !seen.insert(id) {
            return None;
        }
        minifat_sectors.push(id);
        id = *fat.get(id as usize)?;
    }
    // The mini stream's length is the root entry's stream size, the first entry of the directory.
    let root = offset(u32_at(data, 48)?)?;
    let mini_sectors = (u32_at(data, root.checked_add(120)?)? as usize) / 64;
    let limit = mini_sectors.min(minifat_sectors.len() * entries);
    let mut bytes = data.to_vec();
    let mut pointees = HashSet::new();
    let mut changed = false;
    for index in 0..limit {
        let at = offset(minifat_sectors[index / entries])?.checked_add((index % entries) * 4)?;
        let to = u32_at(&bytes, at)?;
        if to <= MAX_REGULAR_SECTOR && (to as usize >= limit || !pointees.insert(to)) {
            bytes[at..at + 4].copy_from_slice(&ENDOFCHAIN.to_le_bytes());
            changed = true;
        }
    }
    changed.then_some(bytes)
}

/// `data` with free sectors added up to the length of its FAT, when that is what is missing.
fn padded(data: &[u8]) -> Option<Vec<u8>> {
    let sector = match u16::from_le_bytes(data.get(30..32)?.try_into().ok()?) {
        9 => 512,
        12 => 4096,
        _ => return None,
    };
    let fat_sectors = u32_at(data, 44)? as usize;
    if fat_sectors == 0 || fat_sectors > HEADER_DIFAT {
        return None;
    }
    // Sector 0 follows the header, which takes a sector's length (512 or, for 4 KiB sectors, 4096).
    let present = data.len().checked_sub(sector)? / sector;
    let entries = sector / 4;
    let listed = fat_sectors * entries;
    // Only the table's last sector can reach past the end. A table with a whole further sector is
    // not one a writer produced, and padding for it would let a small file ask for a large one.
    if listed <= present || fat_sectors > present.div_ceil(entries) {
        return None;
    }
    // Nothing in the file may point past its end: not the header's start sectors (directory,
    // mini FAT, DIFAT) and not a FAT entry of a sector that is there.
    let past = |id: u32| id <= MAX_REGULAR_SECTOR && id as usize >= present;
    if [48, 60, 68]
        .into_iter()
        .any(|at| u32_at(data, at).is_none_or(past))
    {
        return None;
    }
    for index in 0..fat_sectors {
        let id = u32_at(data, 76 + index * 4)? as usize;
        if id >= present {
            return None;
        }
        let base = (id + 1).checked_mul(sector)?;
        for entry in 0..entries {
            let value = u32_at(data, base + entry * 4)?;
            if index * entries + entry < present {
                if past(value) {
                    return None;
                }
            } else if value != ENDOFCHAIN {
                // Entries past the end of the file are the filler this module is about; any other
                // value is a sector the file lacks (the cfb crate already takes a FREESECT tail).
                return None;
            }
        }
    }
    let mut bytes = data.to_vec();
    bytes.resize((listed + 1) * sector, 0);
    Some(bytes)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::{Read, Write};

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
        assert!(
            cfb::CompoundFile::open(Cursor::new(&whole[..])).is_err(),
            "the cfb crate reads it, so this proves nothing"
        );
        let mut container = open(&whole).expect("padded with the missing sectors, it opens");
        assert_eq!(read_data(&mut container), b"hello compound file");
    }

    #[test]
    fn a_file_that_lacks_a_used_sector_stays_an_error() {
        let (whole, used) = small_file();
        // Cut into the sectors the FAT marks as used: a truncated file, not a short one.
        let cut = &whole[..512 * used];
        assert!(open(cut).is_err());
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

    /// Header start sectors that are free or end-of-chain ids are no table to repair -- and
    /// reading them must not overflow on a 32-bit target, where `0xFFFFFFFF + 1` wraps.
    #[test]
    fn header_start_sectors_that_are_no_sector_are_not_repaired() {
        for at in [48, 60, 76] {
            for id in [FREESECT, ENDOFCHAIN] {
                let mut data = mini_file();
                data[at..at + 4].copy_from_slice(&id.to_le_bytes());
                assert!(minifat_repaired(&data).is_none(), "offset {at}, id {id:#x}");
            }
        }
    }

    #[test]
    fn a_mini_sector_pointed_to_twice_ends_the_second_chain() {
        let mut data = mini_file();
        // The MiniFAT's first sector, and in it the entry of `/B`'s only mini sector: it ends the
        // chain. Make it point into `/A` instead, as an entry the writer left stale would.
        let minifat_at = (u32_at(&data, 60).unwrap() as usize + 1) * 512;
        assert_eq!(u32_at(&data, minifat_at + 3 * 4), Some(ENDOFCHAIN));
        data[minifat_at + 12..minifat_at + 16].copy_from_slice(&1u32.to_le_bytes());
        let refused = cfb::CompoundFile::open(Cursor::new(&data[..])).err();
        assert!(
            refused.is_some_and(|e| e.to_string().contains("mini sector 1 pointed to twice")),
            "the cfb crate reads it, so this proves nothing"
        );
        let mut container =
            open(&data).expect("the second pointer ends its chain, as cfb's master");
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
        let refused = cfb::CompoundFile::open(Cursor::new(&data[..])).err();
        assert!(
            refused.is_some_and(|e| e.to_string().contains("mini sector 0 pointed to twice")),
            "the cfb crate reads it, so this proves nothing"
        );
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
}
