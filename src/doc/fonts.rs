//! The font table's names, by which a symbol character's font is known.

use super::fib::FcLcb;

/// The font names of the font table ([MS-DOC] 2.9.284 `SttbfFfn`), by font index. An
/// unreadable table yields none — fonts only refine symbol characters.
pub(super) fn read_font_names(table: &[u8], sttbf_ffn: FcLcb) -> Vec<String> {
    let start = sttbf_ffn.fc as usize;
    let Some(data) = table.get(start..start + sttbf_ffn.lcb as usize) else {
        return Vec::new();
    };
    let Some(count) = data.get(0..2).map(|b| u16::from_le_bytes([b[0], b[1]])) else {
        return Vec::new();
    };
    let mut names = Vec::with_capacity(count as usize);
    let mut at = 4;
    for _ in 0..count {
        let Some(&size) = data.get(at) else { break };
        let ffn = data.get(at + 1..at + 1 + size as usize).unwrap_or(&[]);
        at += 1 + size as usize;
        // `xszFfn` follows the 39 fixed bytes of the FFN: a NUL-terminated UTF-16 name.
        let units: Vec<u16> = ffn
            .get(39..)
            .unwrap_or(&[])
            .as_chunks::<2>()
            .0
            .iter()
            .map(|&c| u16::from_le_bytes(c))
            .take_while(|&u| u != 0)
            .collect();
        names.push(String::from_utf16_lossy(&units));
    }
    names
}
