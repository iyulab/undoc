//! Output rendering for documents.
//!
//! This module provides renderers for converting Document models
//! to various output formats: Markdown, plain text, and JSON.
//!
//! # Example
//!
//! ```no_run
//! use undoc::{parse_file, render::*};
//!
//! let doc = parse_file("document.docx")?;
//!
//! // Render to Markdown
//! let md = to_markdown(&doc, &RenderOptions::default())?;
//!
//! // Render to plain text
//! let text = to_text(&doc, &RenderOptions::default())?;
//!
//! // Render to JSON
//! let json = to_json(&doc, JsonFormat::Pretty)?;
//! # Ok::<(), undoc::Error>(())
//! ```

mod cleanup;
mod grid;
pub mod heading_analyzer;
mod json;
mod markdown;
mod options;
pub mod style_mapping;
mod text;

pub use cleanup::{clean_text, detect_mojibake};
pub use heading_analyzer::{DocumentStats, HeadingAnalyzer, HeadingConfig, HeadingDecision};
pub use json::{to_json, to_json_default, to_json_with_options, JsonFormat};
pub use markdown::{render_section_to_string, to_markdown};
pub use options::{
    CleanupOptions, CleanupPreset, RenderOptions, RevisionHandling, SectionMarkerStyle,
    TableFallback,
};
pub use style_mapping::StyleMapping;
pub use text::{render_section_to_text, to_text};
#[cfg(feature = "refine")]
pub use unparser_shared::refine::{refine, RefineOptions};
