//! # undoc
//!
//! High-performance Microsoft Office document extraction to Markdown.
//!
//! This library provides tools for parsing DOCX, XLSX, and PPTX files
//! and converting them to Markdown, plain text, or structured JSON.
//!
//! ## Quick Start
//!
//! ```no_run
//! use undoc::{parse_file, to_markdown};
//!
//! // Simple text extraction
//! let text = undoc::extract_text("document.docx")?;
//! println!("{}", text);
//!
//! // Convert to Markdown
//! let markdown = to_markdown("document.docx")?;
//! std::fs::write("output.md", markdown)?;
//!
//! // Full parsing with access to structure
//! let doc = parse_file("document.docx")?;
//! println!("Sections: {}", doc.sections.len());
//! println!("Resources: {}", doc.resources.len());
//! # Ok::<(), undoc::Error>(())
//! ```
//!
//! ## Format-Specific APIs
//!
//! ```no_run
//! use undoc::docx::DocxParser;
//! use undoc::xlsx::XlsxParser;
//! use undoc::pptx::PptxParser;
//!
//! // Word documents
//! let doc = DocxParser::open("report.docx")?.parse()?;
//!
//! // Excel spreadsheets
//! let workbook = XlsxParser::open("data.xlsx")?.parse()?;
//!
//! // PowerPoint presentations
//! let presentation = PptxParser::open("slides.pptx")?.parse()?;
//! # Ok::<(), undoc::Error>(())
//! ```
//!
//! ## Features
//!
//! - `docx` (default): Word document support
//! - `xlsx` (default): Excel spreadsheet support
//! - `pptx` (default): PowerPoint presentation support
//! - `doc` (default): Word 97-2003 binary document support
//! - `xls` (default): Excel 97-2003 binary workbook support
//! - `ppt` (default): PowerPoint 97-2003 binary presentation support
//! - `codepages` (default): decode 97-2003 document properties in any Windows code page
//! - `ffi`: C-ABI bindings for foreign language integration

mod cfb_open;
#[cfg(any(feature = "docx", feature = "pptx"))]
mod charts;
#[cfg(any(feature = "doc", feature = "xls", feature = "ppt"))]
mod codepage;
pub mod container;
mod decode;
pub mod detect;
#[cfg(any(feature = "docx", feature = "xlsx", feature = "pptx"))]
mod diagrams;
#[cfg(any(feature = "docx", feature = "xlsx", feature = "pptx"))]
mod drawing;
pub mod error;
// OfficeArt records: the pictures of Word and PowerPoint 97-2003 files.
#[cfg(any(feature = "xlsx", feature = "xls"))]
mod cell_date;
#[cfg(any(feature = "xlsx", feature = "xls"))]
mod cell_format;
#[cfg(any(feature = "xlsx", feature = "xls"))]
mod cell_number;
#[cfg(feature = "raster")]
mod geometry;
pub mod model;
#[cfg(any(feature = "doc", feature = "ppt", feature = "xls"))]
mod officeart;
#[cfg(feature = "raster")]
pub mod raster;
#[cfg(any(feature = "xlsx", feature = "xls"))]
mod sheet;
#[cfg(any(feature = "docx", feature = "xlsx", feature = "pptx", feature = "xls"))]
mod stored_number;
pub mod streaming;
#[cfg(any(feature = "doc", feature = "xls", feature = "ppt"))]
mod summary;
mod xmlns;

#[cfg(any(feature = "docx", feature = "doc"))]
mod fields;
#[cfg(any(feature = "docx", feature = "doc", feature = "pptx"))]
mod number_format;
#[cfg(any(feature = "docx", feature = "doc"))]
mod symbol_font;

#[cfg(feature = "docx")]
pub mod docx;

#[cfg(feature = "xlsx")]
pub mod xlsx;

#[cfg(feature = "pptx")]
pub mod pptx;

#[cfg(feature = "doc")]
pub mod doc;

#[cfg(feature = "xls")]
pub mod xls;

#[cfg(feature = "ppt")]
pub mod ppt;

pub mod render;

#[cfg(feature = "ffi")]
pub mod ffi;

// Re-exports
pub use container::{OoxmlContainer, Relationship, Relationships};
pub use detect::detect_format_from_bytes;
#[cfg(not(target_arch = "wasm32"))]
pub use detect::detect_format_from_path;
pub use detect::FormatType;
pub use error::{Error, ErrorKind, Result};
pub use model::{
    Block, Cell, CellAlignment, Document, HeadingLevel, ListInfo, ListType, Metadata, Paragraph,
    Resource, ResourceRole, ResourceType, Row, Section, Table, TextAlignment, TextRun, TextStyle,
};
pub use render::SectionMarkerStyle;
#[cfg(not(target_arch = "wasm32"))]
pub use streaming::{parse_file_streaming, ParseEvent, SectionStreamOptions};

#[cfg(not(target_arch = "wasm32"))]
use std::path::Path;

/// Parse a document file and return a Document model.
///
/// This function auto-detects the file format and uses the appropriate parser.
///
/// # Example
///
/// ```no_run
/// use undoc::parse_file;
///
/// let doc = parse_file("document.docx")?;
/// println!("Sections: {}", doc.sections.len());
/// # Ok::<(), undoc::Error>(())
/// ```
#[cfg(not(target_arch = "wasm32"))]
pub fn parse_file(path: impl AsRef<Path>) -> Result<Document> {
    let path = path.as_ref();
    let format = detect_format_from_path(path)?;

    match format {
        #[cfg(feature = "docx")]
        FormatType::Docx => {
            let mut parser = docx::DocxParser::open(path)?;
            parser.parse()
        }
        #[cfg(feature = "xlsx")]
        FormatType::Xlsx => {
            let mut parser = xlsx::XlsxParser::open(path)?;
            parser.parse()
        }
        #[cfg(feature = "pptx")]
        FormatType::Pptx => {
            let mut parser = pptx::PptxParser::open(path)?;
            parser.parse()
        }
        #[cfg(feature = "doc")]
        FormatType::Doc => {
            let mut parser = doc::DocParser::open(path)?;
            parser.parse()
        }
        #[cfg(feature = "xls")]
        FormatType::Xls => {
            let mut parser = xls::XlsParser::open(path)?;
            parser.parse()
        }
        #[cfg(feature = "ppt")]
        FormatType::Ppt => {
            let mut parser = ppt::PptParser::open(path)?;
            parser.parse()
        }
        #[cfg(not(all(
            feature = "docx",
            feature = "xlsx",
            feature = "pptx",
            feature = "doc",
            feature = "xls",
            feature = "ppt"
        )))]
        _ => Err(Error::UnsupportedFormat(format!("{:?}", format))),
    }
}

/// Parse a document from bytes.
///
/// # Example
///
/// ```no_run
/// use undoc::parse_bytes;
///
/// let data = std::fs::read("document.docx")?;
/// let doc = parse_bytes(&data)?;
/// # Ok::<(), undoc::Error>(())
/// ```
pub fn parse_bytes(data: &[u8]) -> Result<Document> {
    let format = detect_format_from_bytes(data)?;

    match format {
        #[cfg(feature = "docx")]
        FormatType::Docx => {
            let mut parser = docx::DocxParser::from_bytes(data.to_vec())?;
            parser.parse()
        }
        #[cfg(feature = "xlsx")]
        FormatType::Xlsx => {
            let mut parser = xlsx::XlsxParser::from_bytes(data.to_vec())?;
            parser.parse()
        }
        #[cfg(feature = "pptx")]
        FormatType::Pptx => {
            let mut parser = pptx::PptxParser::from_bytes(data.to_vec())?;
            parser.parse()
        }
        #[cfg(feature = "doc")]
        FormatType::Doc => {
            let mut parser = doc::DocParser::from_bytes(data.to_vec())?;
            parser.parse()
        }
        #[cfg(feature = "xls")]
        FormatType::Xls => {
            let mut parser = xls::XlsParser::from_bytes(data.to_vec())?;
            parser.parse()
        }
        #[cfg(feature = "ppt")]
        FormatType::Ppt => {
            let mut parser = ppt::PptParser::from_bytes(data.to_vec())?;
            parser.parse()
        }
        #[cfg(not(all(
            feature = "docx",
            feature = "xlsx",
            feature = "pptx",
            feature = "doc",
            feature = "xls",
            feature = "ppt"
        )))]
        _ => Err(Error::UnsupportedFormat(format!("{:?}", format))),
    }
}

/// Extract plain text from a document.
///
/// # Example
///
/// ```no_run
/// use undoc::extract_text;
///
/// let text = extract_text("document.docx")?;
/// println!("{}", text);
/// # Ok::<(), undoc::Error>(())
/// ```
#[cfg(not(target_arch = "wasm32"))]
pub fn extract_text(path: impl AsRef<Path>) -> Result<String> {
    let doc = parse_file(path)?;
    Ok(doc.plain_text())
}

/// Convert a document to Markdown.
///
/// # Example
///
/// ```no_run
/// use undoc::to_markdown;
///
/// let markdown = to_markdown("document.docx")?;
/// std::fs::write("output.md", markdown)?;
/// # Ok::<(), undoc::Error>(())
/// ```
#[cfg(not(target_arch = "wasm32"))]
pub fn to_markdown(path: impl AsRef<Path>) -> Result<String> {
    let doc = parse_file(path)?;
    render::to_markdown(&doc, &render::RenderOptions::default())
}

/// Convert a document to Markdown with options.
///
/// # Example
///
/// ```no_run
/// use undoc::{to_markdown_with_options, render::RenderOptions};
///
/// let options = RenderOptions::default()
///     .with_frontmatter(true);
///
/// let markdown = to_markdown_with_options("document.docx", &options)?;
/// # Ok::<(), undoc::Error>(())
/// ```
#[cfg(not(target_arch = "wasm32"))]
pub fn to_markdown_with_options(
    path: impl AsRef<Path>,
    options: &render::RenderOptions,
) -> Result<String> {
    let doc = parse_file(path)?;
    render::to_markdown(&doc, options)
}

/// Convert a document to plain text with render options.
///
/// # Example
///
/// ```no_run
/// use undoc::{to_text, render::RenderOptions};
///
/// let text = to_text("document.docx", &RenderOptions::default())?;
/// # Ok::<(), undoc::Error>(())
/// ```
#[cfg(not(target_arch = "wasm32"))]
pub fn to_text(path: impl AsRef<Path>, options: &render::RenderOptions) -> Result<String> {
    let doc = parse_file(path)?;
    render::to_text(&doc, options)
}

/// Convert a document to JSON.
///
/// # Example
///
/// ```no_run
/// use undoc::{to_json, render::JsonFormat};
///
/// let json = to_json("document.docx", JsonFormat::Pretty)?;
/// std::fs::write("output.json", json)?;
/// # Ok::<(), undoc::Error>(())
/// ```
#[cfg(not(target_arch = "wasm32"))]
pub fn to_json(path: impl AsRef<Path>, format: render::JsonFormat) -> Result<String> {
    let doc = parse_file(path)?;
    render::to_json(&doc, format)
}

/// Tests that a reader gives the same output every time it reads the same input.
///
/// The standard library seeds each `HashMap` differently, so a reader whose output depends on
/// the order a map hands its entries out in — resources listed, a tie between two counts decided
/// by whichever came last — gives different output on each parse, even inside one process.
/// `parse` is called afresh for each run, so every run builds its maps anew.
#[cfg(test)]
pub(crate) fn assert_deterministic(what: &str, parse: impl Fn() -> Document) {
    let render = |doc: &Document| {
        (
            doc.to_json().expect("the document serializes"),
            render::to_markdown(doc, &render::RenderOptions::default()).expect("it renders"),
        )
    };
    let first = render(&parse());
    for run in 1..24 {
        assert_eq!(
            render(&parse()),
            first,
            "{what}: run {run} differs from the first"
        );
    }
}
