//! undoc CLI - Microsoft Office document extraction tool
//!
//! A command-line tool for extracting content from DOCX, XLSX, and PPTX files.

mod writer;

use clap::{Parser, Subcommand, ValueEnum};
use colored::*;
use indicatif::{ProgressBar, ProgressStyle};
use std::io::{self, Write};
use std::path::PathBuf;
use undoc::model::HiddenContent;
use undoc::render::{CleanupPreset, HeadingConfig, JsonFormat, RenderOptions, TableFallback};
use unparser_shared::cli_update::{self, Tool, UpdateCheck};
use unparser_shared::fs_path;
use writer::{MultiFormatWriter, OutputFormat, StreamingWriter};

/// The subdirectory `convert` extracts images into, relative to its output directory.
///
/// The markdown link prefix is derived from this constant rather than written out a
/// second time: the command writes the files and renders the links that point at them,
/// and those two halves must not be able to disagree about where the images are.
const IMAGES_SUBDIR: &str = "images";

/// The subdirectory `convert` extracts non-image media into.
const MEDIA_SUBDIR: &str = "media";

/// Microsoft Office document extraction to Markdown, text, and JSON
/// This tool, for the update notice and the `update` command.
const TOOL: Tool = Tool {
    repo_owner: "iyulab",
    repo_name: "undoc",
    bin_name: "undoc",
    crate_name: "undoc-cli",
    current_version: env!("CARGO_PKG_VERSION"),
};

#[derive(Parser)]
#[command(
    name = "undoc",
    author = "iyulab",
    version,
    about = "Extract content from Office documents",
    long_about = "undoc - High-performance Microsoft Office document extraction tool.\n\n\
                  Converts DOCX, XLSX, and PPTX files to Markdown, plain text, or JSON.\n\n\
                  Usage:\n  \
                  undoc <file>              Extract all formats to output directory\n  \
                  undoc <file> <output>     Extract to specified directory\n  \
                  undoc md <file>           Convert to Markdown only"
)]
struct Cli {
    /// Do not check GitHub for a newer release (also: `UNDOC_NO_UPDATE_CHECK=1`, or
    /// `UNPARSER_NO_UPDATE_CHECK=1` for every tool of the family). No check is made in CI or
    /// when stderr is not a terminal either.
    #[arg(long, global = true)]
    no_update_check: bool,

    #[command(subcommand)]
    command: Option<Commands>,

    /// Input file path (for default conversion)
    #[arg(global = false)]
    input: Option<PathBuf>,

    /// Output directory (for default conversion)
    #[arg(global = false)]
    output: Option<PathBuf>,

    /// Output directory, as `convert -o` takes it -- the same as OUTPUT
    #[arg(
        short = 'o',
        long = "output",
        value_name = "DIR",
        conflicts_with = "output"
    )]
    output_dir: Option<PathBuf>,

    /// Apply text cleanup preset
    #[arg(long, global = true)]
    cleanup: Option<CleanupMode>,

    /// Apply the markdown shape-refinement pass (table shape, list numbering,
    /// link/image paths, frontmatter, section anchors)
    #[arg(long, global = true)]
    refine: bool,

    /// Write hidden content too (for default conversion): hidden text, sheets and slides
    #[arg(long)]
    include_hidden: bool,
}

#[derive(Subcommand)]
enum Commands {
    /// Convert a document (Markdown output by default; use --all or --formats for more)
    Convert {
        /// Input file path
        input: PathBuf,

        /// Output directory (default: <stem>_<ext>_output next to the input)
        #[arg(short, long)]
        output: Option<PathBuf>,

        /// Apply text cleanup
        #[arg(long)]
        cleanup: Option<CleanupMode>,

        /// Apply the markdown shape-refinement pass (table shape, list
        /// numbering, link/image paths, frontmatter, section anchors)
        #[arg(long)]
        refine: bool,

        /// Output formats to produce (comma-separated: md,txt,json; default: md)
        #[arg(long, value_delimiter = ',', default_value = "md")]
        formats: Vec<String>,

        /// Produce all output formats (md + txt + json)
        #[arg(long)]
        all: bool,

        /// Skip image extraction (images are extracted by default)
        #[arg(long)]
        no_images: bool,

        /// Suppress progress output
        #[arg(short, long)]
        quiet: bool,

        /// Emit `\n\n---\n\n` for hard page breaks (default: off — markdown has
        /// no page concept).
        #[arg(long)]
        emit_page_breaks: bool,

        /// Include DOCX section headers/footers as blockquoted lines around
        /// the body (default: off — they are typically page-chrome noise).
        #[arg(long)]
        include_headers_footers: bool,

        /// Leave out the comments people left on the document.
        #[arg(long)]
        no_comments: bool,

        /// Shortcut: enable both `--emit-page-breaks` and
        /// `--include-headers-footers` (i.e. `RenderOptions::lossless()`).
        #[arg(long)]
        lossless: bool,

        /// Insert HTML section boundary markers (<!-- slide N: Name -->, <!-- sheet N: Name -->).
        /// No effect on DOCX documents.
        #[arg(long)]
        section_markers: bool,

        /// Write hidden content too: hidden text, hidden sheets and hidden slides. Left out by
        /// default, as the application that opens the document does, and reported.
        #[arg(long)]
        include_hidden: bool,
    },

    /// Convert a document to Markdown
    #[command(visible_alias = "md")]
    Markdown {
        /// Input file path
        input: PathBuf,

        /// Output file path (default: stdout)
        #[arg(short, long)]
        output: Option<PathBuf>,

        /// Include YAML frontmatter with metadata
        #[arg(short, long)]
        frontmatter: bool,

        /// Table rendering mode
        #[arg(long, default_value = "markdown")]
        table_mode: TableMode,

        /// Apply text cleanup
        #[arg(long)]
        cleanup: Option<CleanupMode>,

        /// Apply the markdown shape-refinement pass (table shape, list
        /// numbering, link/image paths, frontmatter, section anchors)
        #[arg(long)]
        refine: bool,

        /// Maximum heading level (1-6, default: 4)
        #[arg(long, default_value = "4")]
        max_heading: u8,

        /// Emit `\n\n---\n\n` for hard page breaks (default: off — markdown has
        /// no page concept).
        #[arg(long)]
        emit_page_breaks: bool,

        /// Include DOCX section headers/footers as blockquoted lines around
        /// the body (default: off — they are typically page-chrome noise).
        #[arg(long)]
        include_headers_footers: bool,

        /// Leave out the comments people left on the document.
        #[arg(long)]
        no_comments: bool,

        /// Shortcut: enable both `--emit-page-breaks` and
        /// `--include-headers-footers` (i.e. `RenderOptions::lossless()`).
        #[arg(long)]
        lossless: bool,

        /// Insert HTML section boundary markers (<!-- slide N: Name -->, <!-- sheet N: Name -->).
        /// No effect on DOCX documents.
        #[arg(long)]
        section_markers: bool,

        /// Write hidden content too: hidden text, hidden sheets and hidden slides. Left out by
        /// default, as the application that opens the document does, and reported.
        #[arg(long)]
        include_hidden: bool,
    },

    /// Convert a document to plain text
    Text {
        /// Input file path
        input: PathBuf,

        /// Output file path (default: stdout)
        #[arg(short, long)]
        output: Option<PathBuf>,

        /// Apply text cleanup
        #[arg(long)]
        cleanup: Option<CleanupMode>,

        /// Accepted for API consistency with other subcommands; has no
        /// effect since plain text output is not markdown.
        #[arg(long)]
        refine: bool,

        /// Leave out the comments people left on the document.
        #[arg(long)]
        no_comments: bool,

        /// Write hidden content too: hidden text, hidden sheets and hidden slides. Left out by
        /// default, as the application that opens the document does, and reported.
        #[arg(long)]
        include_hidden: bool,
    },

    /// Convert a document to JSON
    Json {
        /// Input file path
        input: PathBuf,

        /// Output file path (default: stdout)
        #[arg(short, long)]
        output: Option<PathBuf>,

        /// Output compact JSON (no indentation)
        #[arg(long)]
        compact: bool,
    },

    /// Show document information and metadata
    Info {
        /// Input file path
        input: PathBuf,
    },

    /// Extract resources (images, media) from a document
    Extract {
        /// Input file path
        input: PathBuf,

        /// Output directory for resources
        #[arg(short, long, default_value = ".")]
        output: PathBuf,
    },

    /// Extract the tables as CSV (RFC 4180), one per table
    ///
    /// Without --output the tables are written to standard output, a blank line between
    /// two. With --output each table is a file in that directory, named for the section it
    /// is in (a sheet, a slide, a document section) and its place there: s2-t1.csv,
    /// s2-t2.csv, … A merged cell's text is in its top-left position and the positions it
    /// covers are empty. A table nested in a cell is a table of its own, right after the
    /// table that holds it.
    Tables {
        /// Input file path
        input: PathBuf,

        /// Output directory (stdout if not specified)
        #[arg(short, long, value_name = "DIR")]
        output: Option<PathBuf>,

        /// Write tab-separated values (.tsv) instead of CSV
        #[arg(long)]
        tsv: bool,

        /// Write hidden content too: hidden text, hidden sheets and hidden slides. Left out by
        /// default, as the application that opens the document does, and reported.
        #[arg(long)]
        include_hidden: bool,
    },

    /// Update undoc to the latest version
    Update {
        /// Check only, don't install
        #[arg(long)]
        check: bool,

        /// Force update even if on latest version
        #[arg(long)]
        force: bool,
    },

    /// Show version information
    Version,
}

/// Table rendering mode
#[derive(Clone, ValueEnum)]
enum TableMode {
    /// Standard Markdown tables
    Markdown,
    /// HTML tables (for complex layouts)
    Html,
    /// Markdown tables with a merged cell's text in every cell it spans
    Repeat,
}

impl From<TableMode> for TableFallback {
    fn from(mode: TableMode) -> Self {
        match mode {
            TableMode::Markdown => TableFallback::Markdown,
            TableMode::Html => TableFallback::Html,
            TableMode::Repeat => TableFallback::Repeat,
        }
    }
}

/// Cleanup mode
#[derive(Clone, Copy, ValueEnum)]
enum CleanupMode {
    /// No cleanup
    None,
    /// Minimal cleanup
    Minimal,
    /// Standard cleanup (default)
    Standard,
    /// Aggressive cleanup
    Aggressive,
}

impl CleanupMode {
    fn to_preset(self) -> Option<CleanupPreset> {
        match self {
            Self::None => None,
            Self::Minimal => Some(CleanupPreset::Minimal),
            Self::Standard => Some(CleanupPreset::Default),
            Self::Aggressive => Some(CleanupPreset::Aggressive),
        }
    }
}

/// Check if we should perform background update check.
/// Skip for update/version commands to avoid redundant checks.
fn should_check_update(cli: &Cli) -> bool {
    !matches!(
        &cli.command,
        Some(Commands::Update { .. }) | Some(Commands::Version)
    )
}

fn main() {
    let cli = Cli::parse();

    // Start background update check (except for update/version commands)
    let update_check = if should_check_update(&cli) {
        UpdateCheck::start(TOOL, cli.no_update_check)
    } else {
        None
    };

    // Run the main command
    let result = run(cli);

    // Check for update result and show notification if available
    if let Some(check) = update_check {
        check.finish();
    }

    // Handle errors
    if let Err(e) = result {
        eprintln!("{}: {}", "Error".red().bold(), e);
        std::process::exit(1);
    }
}

fn run(cli: Cli) -> Result<(), Box<dyn std::error::Error>> {
    // Handle default command (undoc <file> [output])
    if cli.command.is_none() {
        if let Some(input) = cli.input {
            return run_convert(ConvertParams {
                input: &input,
                output: cli.output.as_ref().or(cli.output_dir.as_ref()),
                cleanup: cli.cleanup,
                refine: cli.refine,
                formats: &[OutputFormat::Markdown],
                no_images: false,
                quiet: false,
                emit_page_breaks: false,
                include_headers_footers: false,
                no_comments: false,
                lossless: false,
                section_markers: false,
                include_hidden: cli.include_hidden,
            });
        } else {
            // No input provided, show help
            use clap::CommandFactory;
            Cli::command().print_help()?;
            return Ok(());
        }
    }

    match cli.command.unwrap() {
        Commands::Convert {
            input,
            output,
            cleanup,
            refine,
            formats,
            all,
            no_images,
            quiet,
            emit_page_breaks,
            include_headers_footers,
            no_comments,
            lossless,
            section_markers,
            include_hidden,
        } => {
            let resolved: Vec<OutputFormat> = if all {
                vec![
                    OutputFormat::Markdown,
                    OutputFormat::Text,
                    OutputFormat::Json,
                ]
            } else {
                formats
                    .iter()
                    .filter_map(|s| OutputFormat::parse(s))
                    .collect()
            };
            let resolved = if resolved.is_empty() {
                vec![OutputFormat::Markdown]
            } else {
                resolved
            };
            run_convert(ConvertParams {
                input: &input,
                output: output.as_ref(),
                cleanup,
                refine,
                formats: &resolved,
                no_images,
                quiet,
                emit_page_breaks,
                include_headers_footers,
                no_comments,
                lossless,
                section_markers,
                include_hidden,
            })?;
        }

        Commands::Markdown {
            input,
            output,
            frontmatter,
            table_mode,
            cleanup,
            refine,
            max_heading,
            emit_page_breaks,
            include_headers_footers,
            no_comments,
            lossless,
            section_markers,
            include_hidden,
        } => {
            let pb = create_spinner("Parsing document...");

            let doc = undoc::parse_file(&input)?;
            pb.set_message("Rendering to Markdown...");

            let heading_config = HeadingConfig::default().with_default_style_mapping();
            let base = if lossless {
                RenderOptions::lossless()
            } else {
                RenderOptions::new()
                    .with_emit_page_breaks(emit_page_breaks)
                    .with_include_headers_footers(include_headers_footers)
            };
            let mut options = base
                .with_frontmatter(frontmatter)
                .with_table_fallback(table_mode.into())
                .with_max_heading(max_heading)
                .with_include_hidden(include_hidden)
                .with_include_comments(!no_comments)
                .with_heading_config(heading_config);

            if section_markers {
                options = options.with_section_markers(undoc::SectionMarkerStyle::Comment);
            }

            if let Some(mode) = cleanup {
                if let Some(preset) = mode.to_preset() {
                    options = options.with_cleanup_preset(preset);
                }
            }
            if refine {
                options = options.with_refine();
            }

            let markdown = undoc::render::to_markdown(&doc, &options)?;

            pb.finish_and_clear();
            write_output(output.as_ref(), &markdown)?;
            report_hidden(doc.hidden_content(), include_hidden);
            report_unread(unread_objects(&doc));

            if let Some(path) = &output {
                println!(
                    "{} Converted to Markdown: {}",
                    "✓".green().bold(),
                    path.display()
                );
            }
        }

        Commands::Text {
            input,
            output,
            cleanup,
            refine,
            no_comments,
            include_hidden,
        } => {
            let pb = create_spinner("Parsing document...");

            let doc = undoc::parse_file(&input)?;
            pb.set_message("Rendering to text...");

            // Mirror Markdown/Convert: enable the heading analyzer for
            // consistency. The text renderer currently ignores heading levels,
            // so this is a no-op for output today, but keeps the three
            // commands aligned for future heading-aware text rendering.
            let heading_config = HeadingConfig::default().with_default_style_mapping();
            let mut options = RenderOptions::new()
                .with_include_hidden(include_hidden)
                .with_include_comments(!no_comments)
                .with_heading_config(heading_config);
            if let Some(mode) = cleanup {
                if let Some(preset) = mode.to_preset() {
                    options = options.with_cleanup_preset(preset);
                }
            }

            // Suppress unused variable warning - refine is accepted for API
            // consistency; it is a markdown-shape pass and has nothing to do
            // on plain text output.
            let _ = refine;

            let text = undoc::render::to_text(&doc, &options)?;

            pb.finish_and_clear();
            write_output(output.as_ref(), &text)?;
            report_hidden(doc.hidden_content(), include_hidden);
            report_unread(unread_objects(&doc));

            if let Some(path) = &output {
                println!(
                    "{} Converted to text: {}",
                    "✓".green().bold(),
                    path.display()
                );
            }
        }

        Commands::Json {
            input,
            output,
            compact,
        } => {
            let pb = create_spinner("Parsing document...");

            let doc = undoc::parse_file(&input)?;
            pb.set_message("Rendering to JSON...");

            let format = if compact {
                JsonFormat::Compact
            } else {
                JsonFormat::Pretty
            };
            let json = undoc::render::to_json(&doc, format)?;

            pb.finish_and_clear();
            write_output(output.as_ref(), &json)?;

            if let Some(path) = &output {
                println!(
                    "{} Converted to JSON: {}",
                    "✓".green().bold(),
                    path.display()
                );
            }
        }

        Commands::Info { input } => {
            let pb = create_spinner("Analyzing document...");

            let format = undoc::detect_format_from_path(&input)?;
            let doc = undoc::parse_file(&input)?;

            pb.finish_and_clear();

            println!("{}", "Document Information".cyan().bold());
            println!("{}", "─".repeat(40));
            println!(
                "{}: {}",
                "File".bold(),
                input.file_name().unwrap_or_default().to_string_lossy()
            );
            println!("{}: {:?}", "Format".bold(), format);
            println!("{}: {}", "Sections".bold(), doc.sections.len());
            println!("{}: {}", "Resources".bold(), doc.resources.len());
            if let Some(hidden) = describe_left_out(doc.hidden_content()) {
                println!("{}: {}", "Hidden".bold(), hidden);
            }
            if let Some(hidden) = describe_written(doc.hidden_content()) {
                println!("{}: {}", "Hidden in sheets".bold(), hidden);
            }
            if let Some(unread) = describe_unread(unread_objects(&doc)) {
                println!("{}: {}", "Not read".bold(), unread);
            }

            if let Some(ref title) = doc.metadata.title {
                println!("{}: {}", "Title".bold(), title);
            }
            if let Some(ref author) = doc.metadata.author {
                println!("{}: {}", "Author".bold(), author);
            }
            if let Some(pages) = doc.metadata.page_count {
                println!("{}: {}", "Pages/Slides/Sheets".bold(), pages);
            }
            if let Some(ref created) = doc.metadata.created {
                println!("{}: {}", "Created".bold(), created);
            }
            if let Some(ref modified) = doc.metadata.modified {
                println!("{}: {}", "Modified".bold(), modified);
            }

            let text = doc.plain_text();
            let word_count = text.split_whitespace().count();
            let char_count = text.len();
            println!("\n{}", "Content Statistics".cyan().bold());
            println!("{}", "─".repeat(40));
            println!("{}: {}", "Words".bold(), word_count);
            println!("{}: {}", "Characters".bold(), char_count);
        }

        Commands::Extract { input, output } => {
            let pb = create_spinner("Extracting resources...");

            let doc = undoc::parse_file(&input)?;

            fs_path::create_dir_all(&output)?;

            let mut count = 0;
            for (id, resource) in &doc.resources {
                let raw = resource.suggested_filename(id);
                let safe_name = std::path::Path::new(&raw)
                    .file_name()
                    .unwrap_or_else(|| std::ffi::OsStr::new(&raw));
                let path = output.join(safe_name);
                fs_path::write(&path, &resource.data)?;
                count += 1;
            }

            pb.finish_and_clear();

            if count > 0 {
                println!(
                    "{} Extracted {} resources to {}",
                    "✓".green().bold(),
                    count,
                    output.display()
                );
            } else {
                println!("{} No resources found in document", "!".yellow().bold());
            }
        }

        Commands::Tables {
            input,
            output,
            tsv,
            include_hidden,
        } => {
            run_tables(&input, output.as_deref(), tsv, include_hidden)?;
        }

        Commands::Update { check, force } => {
            if let Err(e) = cli_update::run_update(&TOOL, check, force) {
                eprintln!("{}: {}", "Error".red().bold(), e);
                std::process::exit(1);
            }
        }

        Commands::Version => {
            print_version();
        }
    }

    Ok(())
}

struct ConvertParams<'a> {
    input: &'a PathBuf,
    output: Option<&'a PathBuf>,
    cleanup: Option<CleanupMode>,
    refine: bool,
    formats: &'a [OutputFormat],
    no_images: bool,
    quiet: bool,
    emit_page_breaks: bool,
    include_headers_footers: bool,
    no_comments: bool,
    lossless: bool,
    section_markers: bool,
    include_hidden: bool,
}

fn run_convert(p: ConvertParams<'_>) -> Result<(), Box<dyn std::error::Error>> {
    let pb = if p.quiet {
        ProgressBar::hidden()
    } else {
        create_spinner("Parsing document...")
    };

    let output_dir = match p.output {
        Some(p) => p.clone(),
        None => default_output_dir(p.input),
    };

    fs_path::create_dir_all(&output_dir)?;

    let heading_config = HeadingConfig::default().with_default_style_mapping();
    let base = if p.lossless {
        RenderOptions::lossless()
    } else {
        RenderOptions::new()
            .with_emit_page_breaks(p.emit_page_breaks)
            .with_include_headers_footers(p.include_headers_footers)
    };
    let mut options = base
        .with_frontmatter(true)
        .with_include_hidden(p.include_hidden)
        .with_include_comments(!p.no_comments)
        .with_heading_config(heading_config);
    if p.no_images {
        // The files are not written, so the references must not be rendered either --
        // markdown that looks complete and resolves to nothing is the worse failure.
        options = options.with_images(false);
    } else {
        // `convert` lays out the directory itself, so the links it renders must carry
        // the subdirectory it writes into. Without this the markdown points at
        // `image1.png` beside `extract.md`, where nothing is ever written.
        options = options.with_image_prefix(format!("{}/", IMAGES_SUBDIR));
    }
    if p.section_markers {
        options = options.with_section_markers(undoc::SectionMarkerStyle::Comment);
    }
    if let Some(mode) = p.cleanup {
        if let Some(preset) = mode.to_preset() {
            options = options.with_cleanup_preset(preset);
        }
    }
    if p.refine {
        options = options.with_refine();
    }

    pb.set_message("Generating output...");

    let format = undoc::detect_format_from_path(p.input)?;
    let mfw = MultiFormatWriter::new(&output_dir, p.formats, &options);

    let (summary, image_count, media_count) = match format {
        undoc::FormatType::Pptx | undoc::FormatType::Xlsx => {
            run_convert_streaming(p.input, p.no_images, &output_dir, mfw, format)?
        }
        _ => run_convert_batch(p.input, p.no_images, &output_dir, mfw)?,
    };
    let word_count = summary.word_count;

    pb.finish_and_clear();

    if !p.quiet {
        println!("{}", "Conversion Complete".green().bold());
        println!("{}", "─".repeat(40));
        println!("{}: {}", "Output".bold(), output_dir.display());
        if summary.md_path.is_some() {
            println!("  {} extract.md", "✓".green());
        }
        if summary.txt_path.is_some() {
            println!("  {} extract.txt", "✓".green());
        }
        if summary.json_path.is_some() {
            println!("  {} content.json", "✓".green());
        }
        if image_count > 0 {
            println!("  {} images/ ({} files)", "✓".green(), image_count);
        }
        if media_count > 0 {
            println!("  {} media/ ({} files)", "✓".green(), media_count);
        }

        println!("\n{}", "Statistics".cyan().bold());
        println!("{}", "─".repeat(40));
        println!("{}: {}", "Sections".bold(), summary.section_count);
        if summary.md_path.is_some() {
            println!("{}: {}", "Words".bold(), word_count);
        }
        println!(
            "{}: {} (images: {}, media: {})",
            "Resources".bold(),
            image_count + media_count,
            image_count,
            media_count
        );
        // JSON has the hidden content, marked.
        if summary.md_path.is_some() || summary.txt_path.is_some() {
            report_hidden(summary.hidden, p.include_hidden);
            report_unread(summary.unread);
        }
    }

    Ok(())
}

/// Say on standard error what the output leaves out, so that nothing is dropped unnoticed and
/// piped output stays the document alone.
///
/// Hidden rows and columns are written, and nothing in the output tells them from the others.
fn report_hidden(hidden: HiddenContent, included: bool) {
    if let Some(left_out) = describe_left_out(hidden).filter(|_| !included) {
        eprintln!("Left out hidden content: {left_out} (--include-hidden to keep it)");
    }
    if let Some(written) = describe_written(hidden) {
        eprintln!("Wrote what the sheet hides with the rest: {written}");
    }
}

/// Objects the document shows and that were not read.
fn unread_objects(doc: &undoc::Document) -> usize {
    let shown = doc.sections.iter().filter(|s| s.visibility.is_visible());
    shown.map(|section| section.unread_objects).sum()
}

fn describe_unread(unread: usize) -> Option<String> {
    counted(&[(unread, "chart or other object", "charts or other objects")])
}

/// Say on standard error that the output lacks something the document shows.
fn report_unread(unread: usize) {
    if let Some(unread) = describe_unread(unread) {
        eprintln!("Not read, and missing from the output: {unread}");
    }
}

/// How much of what is hidden is left out by default, in words, or nothing where nothing is.
fn describe_left_out(hidden: HiddenContent) -> Option<String> {
    counted(&[
        (hidden.sections, "sheet or slide", "sheets or slides"),
        (hidden.characters, "character of text", "characters of text"),
        (hidden.images, "picture", "pictures"),
    ])
}

/// How much of what is hidden is written all the same.
fn describe_written(hidden: HiddenContent) -> Option<String> {
    counted(&[
        (hidden.rows, "hidden row", "hidden rows"),
        (hidden.filtered_rows, "filtered row", "filtered rows"),
        (hidden.columns, "hidden column", "hidden columns"),
    ])
}

fn counted(counts: &[(usize, &str, &str)]) -> Option<String> {
    let parts: Vec<String> = counts
        .iter()
        .filter(|(n, _, _)| *n > 0)
        .map(|(n, one, many)| format!("{n} {}", if *n == 1 { one } else { many }))
        .collect();
    (!parts.is_empty()).then(|| parts.join(", "))
}

fn print_version() {
    println!("{} {}", "undoc".green().bold(), env!("CARGO_PKG_VERSION"));
    println!("High-performance Microsoft Office document extraction to Markdown");
    println!();
    println!("Supported formats: DOCX, XLSX, PPTX");
    println!("Repository: https://github.com/iyulab/undoc");
}

fn create_spinner(message: &str) -> ProgressBar {
    let pb = ProgressBar::new_spinner();
    pb.set_style(
        ProgressStyle::default_spinner()
            .tick_strings(&["⠋", "⠙", "⠹", "⠸", "⠼", "⠴", "⠦", "⠧", "⠇", "⠏"])
            .template("{spinner:.blue} {msg}")
            .unwrap(),
    );
    pb.set_message(message.to_string());
    pb.enable_steady_tick(std::time::Duration::from_millis(100));
    pb
}

type ConvertResult = (writer::WriteSummary, usize, usize);

fn run_convert_batch(
    input: &std::path::Path,
    no_images: bool,
    output_dir: &std::path::Path,
    mfw: MultiFormatWriter<'_>,
) -> Result<ConvertResult, Box<dyn std::error::Error>> {
    let doc = undoc::parse_file(input)?;
    let summary = mfw.write_document(&doc)?;
    let (image_count, media_count) = extract_resources_to_dir(&doc, no_images, output_dir)?;
    Ok((summary, image_count, media_count))
}

fn run_convert_streaming(
    input: &std::path::Path,
    no_images: bool,
    output_dir: &std::path::Path,
    mfw: MultiFormatWriter<'_>,
    doc_format: undoc::FormatType,
) -> Result<ConvertResult, Box<dyn std::error::Error>> {
    use std::ops::ControlFlow;
    use undoc::{parse_file_streaming, ParseEvent, SectionStreamOptions};

    let stream_opts = SectionStreamOptions {
        lenient: false,
        extract_resources: !no_images,
    };

    let mut sw: Option<StreamingWriter> = None;
    let mut image_count = 0usize;
    let mut media_count = 0usize;
    let images_dir = output_dir.join(IMAGES_SUBDIR);
    let media_dir = output_dir.join(MEDIA_SUBDIR);
    // The first write that fails ends the stream: the callback cannot return an error, and a
    // file that was not written must not be reported as written.
    let mut write_error: Option<std::io::Error> = None;

    parse_file_streaming(input, stream_opts, |event| {
        match event {
            ParseEvent::DocumentStart { image_map, .. } => {
                match mfw.open_streaming(doc_format, image_map) {
                    Ok(mut writer) => {
                        if let Err(e) = writer.write_json_start() {
                            write_error = Some(e);
                            return ControlFlow::Break(());
                        }
                        sw = Some(writer);
                    }
                    Err(_) => return ControlFlow::Break(()),
                }
            }
            ParseEvent::SectionParsed(section) => {
                if let Some(ref mut writer) = sw {
                    if let Err(e) = writer.write_section(section) {
                        write_error = Some(e);
                        return ControlFlow::Break(());
                    }
                }
            }
            ParseEvent::SectionFailed { .. } | ParseEvent::DocumentEnd => {}
            ParseEvent::ResourceExtracted { name, data } => {
                let safe_name = std::path::Path::new(&name)
                    .file_name()
                    .unwrap_or_else(|| std::ffi::OsStr::new(&name));
                let ext = std::path::Path::new(&name)
                    .extension()
                    .and_then(|e| e.to_str())
                    .unwrap_or("");
                let is_image = matches!(
                    ext.to_lowercase().as_str(),
                    "png" | "jpg" | "jpeg" | "gif" | "bmp" | "tiff" | "tif" | "wmf" | "emf" | "svg"
                );
                if is_image {
                    if let Err(e) = fs_path::create_dir_all(&images_dir)
                        .and_then(|()| fs_path::write(images_dir.join(safe_name), &data))
                    {
                        write_error = Some(e);
                        return ControlFlow::Break(());
                    }
                    image_count += 1;
                } else {
                    if let Err(e) = fs_path::create_dir_all(&media_dir)
                        .and_then(|()| fs_path::write(media_dir.join(safe_name), &data))
                    {
                        write_error = Some(e);
                        return ControlFlow::Break(());
                    }
                    media_count += 1;
                }
            }
        }
        ControlFlow::Continue(())
    })?;
    if let Some(e) = write_error {
        return Err(e.into());
    }

    // If streaming path didn't initialize (e.g., empty document), fall back to batch
    let summary = match sw {
        Some(writer) => writer.finish()?,
        None => {
            let doc = undoc::parse_file(input)?;
            mfw.write_document(&doc)?
        }
    };

    Ok((summary, image_count, media_count))
}

fn extract_resources_to_dir(
    doc: &undoc::Document,
    no_images: bool,
    output_dir: &std::path::Path,
) -> Result<(usize, usize), Box<dyn std::error::Error>> {
    let mut image_count = 0;
    let mut media_count = 0;

    if !no_images && !doc.resources.is_empty() {
        let images_dir = output_dir.join(IMAGES_SUBDIR);
        let media_dir = output_dir.join(MEDIA_SUBDIR);

        for (id, resource) in &doc.resources {
            let raw = resource.suggested_filename(id);
            let safe_name = std::path::Path::new(&raw)
                .file_name()
                .unwrap_or_else(|| std::ffi::OsStr::new(&raw));
            if resource.is_image() {
                fs_path::create_dir_all(&images_dir)?;
                fs_path::write(images_dir.join(safe_name), &resource.data)?;
                image_count += 1;
            } else {
                fs_path::create_dir_all(&media_dir)?;
                fs_path::write(media_dir.join(safe_name), &resource.data)?;
                media_count += 1;
            }
        }
    }

    Ok((image_count, media_count))
}

/// Write every table of the document as delimited text: to standard output, a blank line
/// between two, or one file per table in `output`, named `s<section>-t<n>.<ext>`.
fn run_tables(
    input: &std::path::Path,
    output: Option<&std::path::Path>,
    tsv: bool,
    include_hidden: bool,
) -> Result<(), Box<dyn std::error::Error>> {
    let doc = undoc::parse_file(input)?;

    let (delimiter, extension) = if tsv { ('\t', "tsv") } else { (',', "csv") };
    let tables: Vec<(usize, usize, String)> = doc
        .as_rendered(include_hidden)
        .tables()
        .map(|(section, n, table)| (section, n, table.to_delimited(delimiter)))
        .collect();

    match output {
        // Standard output carries the tables alone, so it can be piped into another tool.
        None => {
            let text: Vec<&str> = tables.iter().map(|(_, _, t)| t.as_str()).collect();
            print!("{}", text.join("\r\n"));
        }
        Some(dir) => {
            fs_path::create_dir_all(dir)?;
            for (section, n, text) in &tables {
                let name = format!("s{section}-t{n}.{extension}");
                fs_path::write(dir.join(&name), text)?;
                println!("{} {}", "Extracted".green(), name);
            }
            println!(
                "\n{} {} tables extracted",
                "Done!".green().bold(),
                tables.len()
            );
        }
    }
    report_hidden(doc.hidden_content(), include_hidden);
    report_unread(unread_objects(&doc));
    Ok(())
}

fn write_output(path: Option<&PathBuf>, content: &str) -> Result<(), Box<dyn std::error::Error>> {
    match path {
        Some(p) => {
            fs_path::write(p, content)?;
        }
        None => {
            let stdout = io::stdout();
            let mut handle = stdout.lock();
            writeln!(handle, "{}", content)?;
        }
    }
    Ok(())
}

/// The directory a conversion writes to when no `--output` is given: next to the input,
/// named after its stem *and* its extension.
///
/// The extension is what tells `report.docx` and `report.pptx` apart; a directory named
/// after the stem alone sends both to the same place, where the second conversion
/// silently overwrites the first one's files. Lowercased, because on the file systems
/// that ignore case `report.PDF` and `report.pdf` are the same file.
fn default_output_dir(input: &std::path::Path) -> PathBuf {
    let stem = input.file_stem().unwrap_or_default().to_string_lossy();
    let name = match input.extension() {
        Some(ext) => format!("{}_{}_output", stem, ext.to_string_lossy().to_lowercase()),
        None => format!("{}_output", stem),
    };
    input
        .parent()
        .unwrap_or(std::path::Path::new("."))
        .join(name)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn default_output_dirs_differ_for_inputs_differing_only_in_extension() {
        let a = default_output_dir(std::path::Path::new("dir/A2.docx"));
        let b = default_output_dir(std::path::Path::new("dir/A2.pptx"));
        assert_ne!(a, b);
        assert_eq!(a, std::path::Path::new("dir").join("A2_docx_output"));
    }

    #[test]
    fn default_output_dir_lowercases_the_extension_and_handles_none() {
        assert_eq!(
            default_output_dir(std::path::Path::new("Report.DOCX")),
            std::path::Path::new("").join("Report_docx_output")
        );
        assert_eq!(
            default_output_dir(std::path::Path::new("README")),
            std::path::Path::new("").join("README_output")
        );
    }

    #[test]
    fn test_cli_parse() {
        use clap::CommandFactory;
        Cli::command().debug_assert();
    }
}
