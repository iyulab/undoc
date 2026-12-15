//! Format detection for Office Open XML documents.

use crate::container::decode_xml_bytes;
use crate::error::{Error, Result};
use serde::{Deserialize, Serialize};
#[cfg(not(target_arch = "wasm32"))]
use std::fs::File;
#[cfg(not(target_arch = "wasm32"))]
use std::io::BufReader;
use std::io::{Read, Seek};
#[cfg(not(target_arch = "wasm32"))]
use std::path::Path;

/// ZIP file magic bytes: PK\x03\x04
const ZIP_MAGIC: [u8; 4] = [0x50, 0x4B, 0x03, 0x04];

/// Compound File Binary (OLE2) magic bytes: D0 CF 11 E0 A1 B1 1A E1.
///
/// Two kinds of file arrive with this header: the legacy binary Office formats
/// (.doc/.xls/.ppt) and an OOXML document protected with ECMA-376 encryption, whose ZIP
/// package is wrapped inside a CFB container. The header alone cannot tell them apart —
/// [`classify_cfb_container`] walks the directory, because the two answers send a caller
/// in opposite directions: one looks for a converter, the other for a password.
pub(crate) const CFB_MAGIC: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

/// Stream that marks a CFB container as an ECMA-376 encrypted OOXML package.
///
/// Such a file also carries `EncryptionInfo` (the key derivation data), but the payload
/// stream is the one that says "there is a document in here, behind a password".
const ENCRYPTED_PACKAGE_STREAM: &str = "/EncryptedPackage";

/// Content type for DOCX main document part.
const DOCX_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";

/// Content type for XLSX workbook part.
const XLSX_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";

/// Content type for PPTX presentation part.
const PPTX_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml";

/// Detected Office document format.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum FormatType {
    /// Microsoft Word document (.docx)
    #[default]
    Docx,
    /// Microsoft Excel workbook (.xlsx)
    Xlsx,
    /// Microsoft PowerPoint presentation (.pptx)
    Pptx,
    /// Microsoft Word 97-2003 binary document (.doc)
    Doc,
    /// Microsoft Excel 97-2003 binary workbook (.xls)
    Xls,
    /// Microsoft PowerPoint 97-2003 binary presentation (.ppt)
    Ppt,
}

impl FormatType {
    /// Every format this library knows.
    ///
    /// The enumeration lives here so that consumers do not have to keep their own copy.
    /// A consumer deciding whether to hand a file to this library otherwise hardcodes the
    /// extension list on its side, and that copy goes quietly stale the moment the library
    /// learns a new format -- with nothing to notice the drift. Adding a variant without
    /// adding it here is caught by `all_variants_are_listed` below.
    ///
    /// Each format's parser sits behind a cargo feature of the same name, so a build may
    /// parse fewer than this; [`FormatType::is_enabled`] says which ones this build parses.
    pub const ALL: [FormatType; 6] = [
        FormatType::Docx,
        FormatType::Xlsx,
        FormatType::Pptx,
        FormatType::Doc,
        FormatType::Xls,
        FormatType::Ppt,
    ];

    /// Whether this build parses the format.
    ///
    /// Each format's parser is behind a cargo feature named after it (`docx`, `xlsx`, `pptx`,
    /// `doc`, `xls`, `ppt`; all on by default). A build without one still recognises the
    /// format, and [`parse_bytes`](crate::parse_bytes) rejects it with
    /// [`Error::UnsupportedFormat`]. A caller filtering files by extension asks this rather
    /// than assuming every entry of [`FormatType::ALL`] is parseable.
    pub const fn is_enabled(self) -> bool {
        match self {
            FormatType::Docx => cfg!(feature = "docx"),
            FormatType::Xlsx => cfg!(feature = "xlsx"),
            FormatType::Pptx => cfg!(feature = "pptx"),
            FormatType::Doc => cfg!(feature = "doc"),
            FormatType::Xls => cfg!(feature = "xls"),
            FormatType::Ppt => cfg!(feature = "ppt"),
        }
    }

    /// Returns the file extension for this format.
    pub fn extension(&self) -> &'static str {
        match self {
            FormatType::Docx => "docx",
            FormatType::Xlsx => "xlsx",
            FormatType::Pptx => "pptx",
            FormatType::Doc => "doc",
            FormatType::Xls => "xls",
            FormatType::Ppt => "ppt",
        }
    }

    /// Returns a human-readable name for this format.
    pub fn name(&self) -> &'static str {
        match self {
            FormatType::Docx => "Word Document",
            FormatType::Xlsx => "Excel Workbook",
            FormatType::Pptx => "PowerPoint Presentation",
            FormatType::Doc => "Word 97-2003 Document",
            FormatType::Xls => "Excel 97-2003 Workbook",
            FormatType::Ppt => "PowerPoint 97-2003 Presentation",
        }
    }
}

impl std::fmt::Display for FormatType {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "{}", self.name())
    }
}

/// Detect the format type from a file path.
///
/// This function reads the file, verifies it's a valid ZIP archive,
/// and inspects the `[Content_Types].xml` to determine the specific format.
///
/// # Example
///
/// ```no_run
/// use undoc::detect::detect_format_from_path;
///
/// let format = detect_format_from_path("document.docx")?;
/// println!("Detected format: {}", format);
/// # Ok::<(), undoc::Error>(())
/// ```
#[cfg(not(target_arch = "wasm32"))]
pub fn detect_format_from_path(path: impl AsRef<Path>) -> Result<FormatType> {
    let path = path.as_ref();
    let file = File::open(path).map_err(|e| Error::read_file(path, e))?;
    let reader = BufReader::new(file);
    detect_format_from_reader(reader)
}

/// Detect the format type from a byte slice.
///
/// # Example
///
/// ```no_run
/// use undoc::detect::detect_format_from_bytes;
///
/// let data = std::fs::read("document.docx")?;
/// let format = detect_format_from_bytes(&data)?;
/// # Ok::<(), undoc::Error>(())
/// ```
pub fn detect_format_from_bytes(data: &[u8]) -> Result<FormatType> {
    detect_format_from_reader(std::io::Cursor::new(data))
}

/// Classify the container by its leading bytes.
///
/// Runs before the ZIP layer gets involved, so that a file we can *recognise* but not
/// open is reported as such instead of surfacing as a damaged archive — which would send
/// the caller off to repair a file that is not broken.
fn classify_container_magic<R: Read + Seek>(reader: &mut R) -> Result<Option<FormatType>> {
    let mut head = [0u8; CFB_MAGIC.len()];
    let mut filled = 0;
    while filled < head.len() {
        match reader.read(&mut head[filled..])? {
            0 => break,
            n => filled += n,
        }
    }
    reader.seek(std::io::SeekFrom::Start(0))?;

    if filled == CFB_MAGIC.len() && head == CFB_MAGIC {
        let format = classify_cfb_container(reader)?;
        reader.seek(std::io::SeekFrom::Start(0))?;
        return Ok(Some(format));
    }

    if is_bare_biff(&head[..filled]) {
        return Ok(Some(FormatType::Xls));
    }

    if filled < ZIP_MAGIC.len() || head[..ZIP_MAGIC.len()] != ZIP_MAGIC {
        return Err(Error::UnknownFormat);
    }

    Ok(None)
}

/// Say which kind of CFB container this is, having established that it is one.
///
/// An ECMA-376 encrypted OOXML document is a CFB wrapper around the encrypted ZIP
/// package; a legacy binary Office file is a CFB holding its own well-known streams. The
/// header is identical, so only the directory distinguishes them — and the distinction is
/// the whole point: `Encrypted` tells the caller to supply a password, while
/// `UnsupportedFormat` tells them to convert the file. Reporting the disjunction leaves
/// them to guess.
///
/// A Word binary document is answered with its format; the binary formats not yet read, and
/// an unrecognised CFB, are reported as unsupported — naming the format where the directory
/// shows which it is, which is what the header proved.
fn classify_cfb_container<R: Read + Seek>(reader: &mut R) -> Result<FormatType> {
    match crate::cfb_open::open_reader(&mut *reader) {
        Ok(container) => classify_opened_container(&container),
        // A CFB header whose directory will not parse. Still an Office container, still
        // unopenable; guessing which kind would claim more than was established -- so the
        // message names neither, and says what the container reader found instead.
        Err(e) => Err(Error::UnsupportedFormat(format!(
            "OLE/CFB container whose directory could not be read: {e}"
        ))),
    }
}

/// [`classify_cfb_container`] once the container is open.
fn classify_opened_container<F: Read + Seek>(
    container: &cfb::CompoundFile<F>,
) -> Result<FormatType> {
    if container.exists(ENCRYPTED_PACKAGE_STREAM) {
        return Err(Error::Encrypted);
    }

    if container.exists("/WordDocument") {
        return Ok(FormatType::Doc);
    }
    // `Book` is the workbook stream of Excel 5.0/95 (BIFF5/BIFF7).
    if container.exists("/Workbook") || container.exists("/Book") {
        return Ok(FormatType::Xls);
    }
    if container.exists("/PowerPoint Document") {
        return Ok(FormatType::Ppt);
    }

    Err(Error::UnsupportedFormat(
        "OLE/CFB container that is not a recognised Office document or encrypted OOXML package"
            .to_string(),
    ))
}

/// Whether `head` begins a bare BIFF record stream — how Excel 2.x–4.0 saved a workbook, with
/// no container around it: a `BOF` record of BIFF2, BIFF3 or BIFF4, its expected length, and
/// a substream type a workbook can start with.
fn is_bare_biff(head: &[u8]) -> bool {
    let [k0, k1, s0, s1, _, _, t0, t1, ..] = *head else {
        return false;
    };
    let (kind, size, substream) = (
        u16::from_le_bytes([k0, k1]),
        u16::from_le_bytes([s0, s1]),
        u16::from_le_bytes([t0, t1]),
    );
    let expected_size = match kind {
        0x0009 => 4,
        0x0209 | 0x0409 => 6,
        _ => return false,
    };
    // Worksheet, chart, macro sheet, BIFF4 workbook.
    size == expected_size && matches!(substream, 0x0010 | 0x0020 | 0x0040 | 0x0100)
}

/// Detect the format type from a reader.
///
/// The leading bytes are inspected before the ZIP layer is involved, so the reader is
/// rewound to absolute position 0 rather than continued from wherever the caller left
/// it, and the container must *begin* with a recognised signature — a ZIP archive with
/// data prepended to it (a self-extracting stub, say) is reported as
/// [`Error::UnknownFormat`] instead of being recovered from its central directory.
pub fn detect_format_from_reader<R: Read + Seek>(reader: R) -> Result<FormatType> {
    let mut reader = reader;
    if let Some(format) = classify_container_magic(&mut reader)? {
        return Ok(format);
    }

    let mut archive = zip::ZipArchive::new(reader)?;

    // Try to read [Content_Types].xml
    let name = crate::container::part_name(&archive, "[Content_Types].xml");
    let content_types = match archive.by_name(&name) {
        Ok(file) => {
            let compressed = file.compressed_size();
            let bytes = crate::container::read_entry("[Content_Types].xml", file, compressed)?;
            decode_xml_bytes(&bytes)?
        }
        // Only an absent part is a missing component. A container that is damaged or
        // needs a password must say so — reporting either as "the part isn't there"
        // points the caller at the wrong problem.
        Err(zip::result::ZipError::FileNotFound) => {
            return Err(Error::MissingComponent("[Content_Types].xml".to_string()));
        }
        Err(e) => return Err(Error::from(e)),
    };

    // Check content types to determine format
    if content_types.contains(DOCX_CONTENT_TYPE) {
        Ok(FormatType::Docx)
    } else if content_types.contains(XLSX_CONTENT_TYPE) {
        Ok(FormatType::Xlsx)
    } else if content_types.contains(PPTX_CONTENT_TYPE) {
        Ok(FormatType::Pptx)
    } else {
        // Fallback: check for format-specific folders
        detect_by_folder_structure(&mut archive)
    }
}

/// Fallback detection by checking folder structure.
fn detect_by_folder_structure<R: Read + Seek>(
    archive: &mut zip::ZipArchive<R>,
) -> Result<FormatType> {
    let names = archive
        .file_names()
        .map(|name| name.map(String::from))
        .collect::<zip::result::ZipResult<Vec<String>>>()?;

    // Check for format-specific paths
    let has_word = names.iter().any(|n| n.starts_with("word/"));
    let has_xl = names.iter().any(|n| n.starts_with("xl/"));
    let has_ppt = names.iter().any(|n| n.starts_with("ppt/"));

    match (has_word, has_xl, has_ppt) {
        (true, false, false) => Ok(FormatType::Docx),
        (false, true, false) => Ok(FormatType::Xlsx),
        (false, false, true) => Ok(FormatType::Pptx),
        _ => Err(Error::UnknownFormat),
    }
}

/// Check if data starts with ZIP magic bytes.
pub fn is_zip_file(data: &[u8]) -> bool {
    data.len() >= 4 && data[..4] == ZIP_MAGIC
}

#[cfg(test)]
mod tests {
    #[test]
    fn all_variants_are_listed() {
        // The match is what does the work. Adding a variant to FormatType without adding it
        // to ALL stops this from compiling -- which is the only thing keeping a consumer's
        // copy of the extension list from going quietly stale behind a new format.
        for format in FormatType::ALL {
            match format {
                FormatType::Docx
                | FormatType::Xlsx
                | FormatType::Pptx
                | FormatType::Doc
                | FormatType::Xls
                | FormatType::Ppt => {}
            }
        }

        // The list is only useful to a consumer if each entry maps to a distinct extension.
        let mut extensions: Vec<&str> = FormatType::ALL.iter().map(|f| f.extension()).collect();
        extensions.sort_unstable();
        extensions.dedup();
        assert_eq!(extensions.len(), FormatType::ALL.len());
        assert_eq!(extensions, ["doc", "docx", "ppt", "pptx", "xls", "xlsx"]);

        // Both fields are pinned here rather than only at the binding that serialises them:
        // this test runs on every host, whereas the wasm crate's does not always build
        // locally. What a consumer reads is (extension, name), so that pair is the contract.
        let pairs: Vec<(&str, &str)> = FormatType::ALL
            .iter()
            .map(|f| (f.extension(), f.name()))
            .collect();
        assert_eq!(
            pairs,
            [
                ("docx", "Word Document"),
                ("xlsx", "Excel Workbook"),
                ("pptx", "PowerPoint Presentation"),
                ("doc", "Word 97-2003 Document"),
                ("xls", "Excel 97-2003 Workbook"),
                ("ppt", "PowerPoint 97-2003 Presentation"),
            ]
        );
    }

    use super::*;

    #[test]
    fn test_format_type_display() {
        assert_eq!(FormatType::Docx.to_string(), "Word Document");
        assert_eq!(FormatType::Xlsx.to_string(), "Excel Workbook");
        assert_eq!(FormatType::Pptx.to_string(), "PowerPoint Presentation");
    }

    #[test]
    fn test_format_type_extension() {
        assert_eq!(FormatType::Docx.extension(), "docx");
        assert_eq!(FormatType::Xlsx.extension(), "xlsx");
        assert_eq!(FormatType::Pptx.extension(), "pptx");
    }

    #[test]
    fn test_is_zip_file() {
        assert!(is_zip_file(&[0x50, 0x4B, 0x03, 0x04, 0x00]));
        assert!(!is_zip_file(&[0x00, 0x00, 0x00, 0x00]));
        assert!(!is_zip_file(&[0x50, 0x4B])); // Too short
    }

    #[test]
    fn test_detect_invalid_data() {
        let result = detect_format_from_bytes(&[0x00, 0x00, 0x00, 0x00]);
        assert!(matches!(result, Err(Error::UnknownFormat)));
    }

    /// A legacy binary Office file — or an ECMA-376 encrypted one — is a container we
    /// recognise and cannot open. Reporting it as unrecognised sends the caller looking
    /// for a file-type problem they do not have, and letting it reach the ZIP layer
    /// reports it as damaged, which is worse: it invites a pointless repair attempt.
    #[test]
    fn test_ole_cfb_container_is_unsupported_not_unknown_or_damaged() {
        let mut data = CFB_MAGIC.to_vec();
        data.extend_from_slice(&[0u8; 64]);

        let err = detect_format_from_bytes(&data).unwrap_err();

        assert_eq!(
            err.kind(),
            crate::ErrorKind::UnsupportedFormat,
            "got: {err}"
        );
    }

    /// A CFB whose header is intact but whose directory sector is not readable.
    ///
    /// Built by filling the first directory sector of a valid container with `0xFF`. The
    /// header still passes every check that gets the file this far -- magic, version,
    /// sector size -- so the failure is exactly the one the branch documents: a container
    /// that is provably an Office file and provably unopenable. A truncated header does
    /// not exercise that; it fails before the directory is ever read.
    fn cfb_with_unreadable_directory() -> Vec<u8> {
        const SECTOR_SHIFT_OFFSET: usize = 0x1E;
        const FIRST_DIR_SECTOR_OFFSET: usize = 0x30;

        let mut data = cfb_with_streams(&["/WordDocument"]);
        let le_u16 = |at: usize| u16::from_le_bytes(data[at..at + 2].try_into().unwrap());
        let le_u32 = |at: usize| u32::from_le_bytes(data[at..at + 4].try_into().unwrap());

        // Sector size is declared, not assumed: this crate's containers are version 4
        // (4096-byte sectors), while a file written by Office 97-2003 is version 3 (512).
        let sector_size = 1usize << le_u16(SECTOR_SHIFT_OFFSET);
        let first_dir_sector = le_u32(FIRST_DIR_SECTOR_OFFSET) as usize;
        // The header occupies sector 0, so sector N begins one sector later.
        let start = sector_size * (first_dir_sector + 1);
        assert!(
            start + sector_size <= data.len(),
            "the directory sector should lie inside the file"
        );

        data[start..start + sector_size].fill(0xFF);
        data
    }

    /// Build a CFB container holding the named root streams, and nothing else.
    fn cfb_with_streams(names: &[&str]) -> Vec<u8> {
        let mut container = cfb::CompoundFile::create(std::io::Cursor::new(Vec::new()))
            .expect("create CFB container");
        for name in names {
            container.create_stream(name).expect("create stream");
        }
        container.flush().expect("flush CFB container");
        container.into_inner().into_inner()
    }

    /// The distinction this branch exists for. Both files carry the CFB header, and the
    /// two answers send the caller in opposite directions — a password versus a
    /// converter — so reporting the disjunction leaves them to guess.
    #[test]
    fn test_ecma376_encrypted_package_is_encrypted_not_unsupported() {
        let data = cfb_with_streams(&["/EncryptedPackage", "/EncryptionInfo"]);

        // Same header as a legacy binary file, so the directory is what decides.
        assert_eq!(data[..CFB_MAGIC.len()], CFB_MAGIC);

        let err = detect_format_from_bytes(&data).unwrap_err();

        assert_eq!(err.kind(), crate::ErrorKind::Encrypted, "got: {err}");
        assert!(matches!(err, Error::Encrypted));
    }

    #[test]
    fn test_word_binary_document_is_detected_as_doc() {
        let format = detect_format_from_bytes(&cfb_with_streams(&["/WordDocument"])).unwrap();
        assert_eq!(format, FormatType::Doc);
    }

    #[test]
    fn test_excel_binary_workbook_is_detected_as_xls() {
        let format = detect_format_from_bytes(&cfb_with_streams(&["/Workbook"])).unwrap();
        assert_eq!(format, FormatType::Xls);
    }

    #[test]
    fn test_powerpoint_binary_presentation_is_detected_as_ppt() {
        let format =
            detect_format_from_bytes(&cfb_with_streams(&["/PowerPoint Document"])).unwrap();
        assert_eq!(format, FormatType::Ppt);
    }

    /// Excel 5.0/95 keeps its workbook in a `Book` stream rather than `Workbook`.
    #[test]
    fn test_excel_95_workbook_is_detected_as_xls() {
        let format = detect_format_from_bytes(&cfb_with_streams(&["/Book"])).unwrap();
        assert_eq!(format, FormatType::Xls);
    }

    /// Excel 2.x–4.0 saved the record stream with no container: the BOF record is the
    /// signature. Anything else that starts with those two bytes is not taken for one.
    #[test]
    fn test_bare_biff_streams_are_detected_as_xls() {
        for head in [
            &[0x09, 0x00, 0x04, 0x00, 0x02, 0x00, 0x10, 0x00][..],
            &[0x09, 0x02, 0x06, 0x00, 0x00, 0x00, 0x10, 0x00, 0, 0],
            &[0x09, 0x04, 0x06, 0x00, 0x00, 0x00, 0x00, 0x01, 0, 0],
        ] {
            assert_eq!(detect_format_from_bytes(head).unwrap(), FormatType::Xls);
        }
        for not_biff in [
            &[0x09, 0x04, 0x07, 0x00, 0x00, 0x00, 0x10, 0x00, 0, 0][..], // wrong length
            &[0x09, 0x04, 0x06, 0x00, 0x00, 0x00, 0x99, 0x00, 0, 0],     // no such substream
            &[0x09, 0x04, 0x06],                                         // too short
        ] {
            let err = detect_format_from_bytes(not_biff).unwrap_err();
            assert_eq!(err.kind(), crate::ErrorKind::UnknownFormat, "got: {err}");
        }
    }

    /// The branch that exists for a container whose header proves it is an Office file
    /// and whose directory proves nothing else. It must not claim which kind -- naming one
    /// would send the caller after a password or a converter on no evidence -- and it must
    /// not be indistinguishable from the "recognised nothing" answer, which is reached only
    /// when the directory *was* read.
    #[test]
    fn test_cfb_with_unreadable_directory_names_neither_kind() {
        let err = detect_format_from_bytes(&cfb_with_unreadable_directory()).unwrap_err();

        assert_eq!(
            err.kind(),
            crate::ErrorKind::UnsupportedFormat,
            "got: {err}"
        );
        let message = err.to_string();
        assert!(
            message.contains("directory could not be read"),
            "should say the directory is what failed: {message}"
        );
        // The same bytes name a Word stream when the directory is intact, so a message
        // that still names it would be reporting a directory it never read.
        assert!(
            !message.contains("Word 97-2003"),
            "must not name a format it could not read: {message}"
        );
        // Nor encryption: a caller reading the message for it would ask for a password.
        assert!(
            !message.to_lowercase().contains("encrypt"),
            "must not suggest encryption it could not see: {message}"
        );
        // What the container reader found is the one thing established; it is kept.
        let cause = message
            .split_once("could not be read: ")
            .map(|(_, c)| c.trim())
            .unwrap_or("");
        assert!(
            !cause.is_empty(),
            "should carry the reader's finding: {message}"
        );
    }

    /// A CFB that is neither encrypted OOXML nor a format we can name stays unsupported.
    /// Naming is best-effort; the header is what was proved.
    #[test]
    fn test_unrecognised_cfb_is_still_unsupported() {
        let err = detect_format_from_bytes(&cfb_with_streams(&["/SomethingElse"])).unwrap_err();

        assert_eq!(
            err.kind(),
            crate::ErrorKind::UnsupportedFormat,
            "got: {err}"
        );
    }

    /// Truncated input must not be mistaken for a CFB header on a prefix match.
    #[test]
    fn test_truncated_cfb_prefix_is_unknown_format() {
        let err = detect_format_from_bytes(&CFB_MAGIC[..4]).unwrap_err();

        assert!(matches!(err, Error::UnknownFormat));
    }

    /// The ZIP path must keep working through the new magic-byte gate, including the
    /// damaged-archive case that still has to read as damaged.
    #[test]
    fn test_zip_magic_still_reaches_the_archive_layer() {
        let mut data = ZIP_MAGIC.to_vec();
        data.extend_from_slice(b"not a real central directory");

        let err = detect_format_from_bytes(&data).unwrap_err();

        assert_eq!(err.kind(), crate::ErrorKind::ZipArchive, "got: {err}");
    }

    /// A package whose only content is its main part, declared under `content_type`.
    fn package(main_part: &str, content_type: &str) -> Vec<u8> {
        use std::io::Write;
        let mut zip = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);
        zip.start_file("[Content_Types].xml", options).unwrap();
        write!(
            zip,
            r#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Override PartName="/{main_part}" ContentType="{content_type}"/>
</Types>"#
        )
        .unwrap();
        zip.start_file(main_part, options).unwrap();
        zip.write_all(b"<root/>").unwrap();
        zip.finish().unwrap().into_inner()
    }

    /// Each format is told apart by the content type of its main part -- the only thing
    /// available for bytes that arrive without a file name.
    #[test]
    fn test_detects_each_format_from_its_content_type() {
        for (main_part, content_type, expected) in [
            ("word/document.xml", DOCX_CONTENT_TYPE, FormatType::Docx),
            ("xl/workbook.xml", XLSX_CONTENT_TYPE, FormatType::Xlsx),
            ("ppt/presentation.xml", PPTX_CONTENT_TYPE, FormatType::Pptx),
        ] {
            let data = package(main_part, content_type);
            assert_eq!(
                detect_format_from_bytes(&data).unwrap(),
                expected,
                "{main_part}"
            );
        }
    }

    /// The path-based entry point reads the same bytes from disk.
    #[test]
    fn test_detects_format_from_a_file_on_disk() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("deck.pptx");
        std::fs::write(&path, package("ppt/presentation.xml", PPTX_CONTENT_TYPE)).unwrap();

        assert_eq!(detect_format_from_path(&path).unwrap(), FormatType::Pptx);
    }

    #[test]
    fn test_format_type_default_is_docx() {
        assert_eq!(FormatType::default(), FormatType::Docx);
    }

    #[test]
    fn test_format_type_serde_roundtrip() {
        let json = serde_json::to_string(&FormatType::Xlsx).unwrap();
        assert_eq!(json, "\"xlsx\"");
        let back: FormatType = serde_json::from_str(&json).unwrap();
        assert_eq!(back, FormatType::Xlsx);
    }
}
