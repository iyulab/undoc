# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.42.0] - 2027-01-03

### Added

- **A date whose format leaves out the year, the month or the day has what the sheet shows as the cell's `displayed`**:
  `9-May` beside the text `2024-05-09` under `d-mmm`, `Sep-07` under `mmm-yy`. A name that a worksheet took for a date
  (`SEPT7`) can be told from it. For XLSX and XLS; the names of months and days are the English ones, and a format that
  asks for those of another language has none.

### Changed

- **A month or a year that is stored as its first day is written without that day** where the format shows none:
  `2007-09` under `mmm-yy`, not `2007-09-01`, and `2007` under `yyyy`. Nobody wrote the first. Any other day is kept.

## [0.41.0] - 2027-01-02

### Added

- **The text of diagrams (SmartArt) is read**, in PPTX, DOCX and XLSX: as a list where the diagram stands, each item under the one
  it belongs to, with the text on connecting lines between the items they join. It was left out, and nothing said so.
- **`omissions()` counts the objects that are shown and not read** -- an object of another application without a picture of it, a
  chart of a kind that is not read, any chart of a sheet, a damaged diagram -- as `unsupported` `objects`, with `lost` set.
  `Section::unread_objects` has the count of each section, and the commands report it on standard error. For PPTX, DOCX and XLSX.

### Changed

- `Section` has a new field, `unread_objects`. Code that builds one field by field needs it, or `..Default::default()`.

## [0.40.1] - 2027-01-02

### Fixed

- **The title of a slide comes before the rest of it**, in PPTX and PPT. A slide whose title was added last, or brought to the front,
  had it after its text.
- **An empty line in a cell no longer cuts an HTML table short.** In Markdown a blank line ends a block of HTML, so the rest of the
  table was read as text.

## [0.40.0] - 2026-12-30

### Added

- `render::render_section_to_text()`: one section of the plain text, for a program that writes a workbook or a presentation
  section by section, as `render_section_to_string()` is for Markdown.

### Fixed

- **`--no-comments` leaves the comments out of the text the commands write**, for `.xlsx` and `.pptx`. They stayed in
  `extract.txt`. Thanks to [@maximillions-dev](https://github.com/iyulab/undoc/pull/19).
- **The commands write the plain text the library gives**, for `.xlsx` and `.pptx`: with the names of the sheets, a table's row on
  one line, and the notes of a slide. They wrote each cell on a line of its own.
- **A cell whose number has white space round it is read**, `<v>0 </v>`. A text cell came out as its index and not its text. An index
  that is no number is an error, as one out of range is.
- **A date shown as its weekday is a date**: the formats `aaa` and `aaaa`, which Korean, Japanese and Chinese Excel write, gave
  `46385` for `2026-12-29`.
- **What stands beside a fraction, a script or a function in an equation is no part of it.** `x²y` was written `x^2y`, which
  reads as x to the power 2y; it is `x^2 y`.

## [0.39.0] - 2026-12-28

### Added

- **What the output leaves out, in one list**: `Document::omissions()`, `undoc_omissions` in C, `omissions` in Python, `GetOmissions()` in C#
  and `omissions()` in JavaScript. An entry says why (`hidden`), how much, whether it was `lost` -- the document
  shows it and it could not be read -- and which option decides it. `unpdf`, `undoc` and `unhwp` report it in one shape.
  Text that tracked changes delete is in it as `deleted`.
- **How many hidden rows and columns the output holds**: `rows`, `filtered_rows` and `columns` of `hidden_content()`, in every
  binding, on standard error from the commands and in `undoc info`. They are written with the rest, and Markdown did not
  say so.

### Changed

- `HiddenContent::is_empty` is `false` for a workbook that only hides rows or columns.

### Fixed

- **A zero in a sheet set to show no zeros is marked as not shown**: its cell's `displayed` is empty, as for a number the
  format `;;;` hides. The text is still `0`. `.xlsx` and `.xls`.

## [0.38.1] - 2026-12-27

### Fixed

- **How a cell's text is read aloud is not part of it.** A workbook written with a Japanese input method keeps the
  reading beside the text, and `削除` came out as `削除サクジョ`. In cells and comments, `.xlsx`; `.xls` was right.
- **A threaded comment is what its people wrote**, `Kim: Which city?`, a line for each reply. It was the notice for versions
  of Excel that do not know threads, `[Threaded comment] Your version of Excel allows you to…`, with the text after it.
- The runs of a comment are joined as they are written. A space was put between them, inside a word whose
  parts are formatted differently.
- An empty entry of the shared strings, `<si/>`, keeps its place. Each cell that uses a later entry had the text of the
  one after it.

## [0.38.0] - 2026-12-26

### Added

- **Comments on a Word document's text are read.** Each is a note where the commented text ends, with who wrote it:
  `Due Friday[^c0]` and `[^c0]: Comment by Reviewer: Which Friday?`; `Block::Note` has a `comment` for one, in the
  JSON too. They were left out without a word. `.docx` and `.doc` (Word 97 and later).
- **Comments on a slide are read**, with who wrote each: `Section::comments`, and a `> **Comments:**` list after the slide.
  Replies follow the comment they answer. Both the comments of ECMA-376 and the threaded ones later versions write.
  `.pptx` and `.ppt`.
- `RenderOptions::include_comments` (on by default), `--no-comments`, `include_comments` in the C ABI, C# and Python:
  leave comments out, those of a worksheet's cells and of slides too.
- **A cell that holds text has `displayed` too** where its number format shows something else: `No. A-1` for `A-1` under
  `"No. "@`, an empty string under `;;;`. `.xlsx` and `.xls`.

### Changed

- `Block::Note` has a new field, `comment`. A `match` that names its fields needs `..`.

### Fixed

- **A character a workbook writes as `_xHHHH_` is that character.** A line break saved as CR LF came out as
  `one_x000D_` and a new line, a tab as `_x0009_`, and a text that says `_x000D_` as `_x005F_x000D_`. In cells, the text a
  formula gives, comments and sheet names. `.xlsx`.
- The paragraphs and lines of a footnote or an endnote are set apart by a space. Two paragraphs ran together as one word.
  `.docx`.
- **A field in a footnote or an endnote is its result**, `19/11/2010`; its instruction, `DATE \* MERGEFORMAT`, was written
  too. `.doc`.
- **A `.doc` has no footnote more than it refers to.** What follows the last footnote could be written as one.
- **Tables nested in tables are read once.** Each level read all of those inside it again. `.docx`.

## [0.37.0] - 2026-12-26

### Added

- **A worksheet's cell says what the sheet shows where that is not its text**: `Cell::displayed`, `displayed` in the
  JSON. The text keeps the digits a number format rounds off, `86.9166666666667%`; under `0.0%` the sheet shows
  `86.9%`. Halves are rounded away from zero on the 15 digits a worksheet has. It is there too for a number under an
  exponent (`1.23E+04`), in thousands, and under a format that shows nothing (an empty string), and is left out where
  the text is what is seen. `.xlsx` and `.xls`.

### Fixed

- **A number format written as `<numFmt ...></numFmt>` is read**, as `<numFmt .../>` is. A date under one came out as its
  serial number, 44986 for 2023-03-01. `.xlsx`.
- **A date or a time is one by the section of the format that shows it.** Under `[=0]"-";yyyy/m/d` only the first section
  was looked at, and dates and times came out as numbers. `.xlsx` and `.xls`.

## [0.36.0] - 2026-12-25

### Added

- **A worksheet's cells say their column.** A cell read from `.xlsx` or `.xls` carries `sheet_column`, counted from 1
  (column A), in the model and the JSON; with its row's `sheet_row` that is its address.
- **A merged cell says the last row it covers**: `sheet_last_row`, by the number the sheet shows. Its `row_span` counts
  the rows of the table, which leaves the empty rows of a sheet out.
- **A cell that holds an error says so**: `Cell::is_error`, `is_error` in the JSON.

### Changed

- **An error in a worksheet is written as the sheet shows it**, `#REF!` and not `#ERROR:#REF!`. `.xlsx` and `.xls`.
- **A number written as stored has the 15 digits a worksheet has.** 128.61369 is kept in a file as 128.61368999999999,
  and was written so. A whole number is written as before, and `number` is the stored one. Numbers of a chart too.

### Fixed

- **Values under an empty merged cell stay in their columns.** Where the first row of a merge writes no cell for it, the
  rows below lost its columns, and their values moved to the left.
- **A cell written without its address stands after the last one written**, an empty one too. `.xlsx` files of some
  writers leave the address out, and after an empty cell the values moved to the left.

## [0.35.0] - 2026-12-25

### Added

- **A worksheet's hidden rows and columns are marked.** A table row read from `.xlsx` or `.xls` that the sheet does not
  show carries `visibility` in the model and the JSON: `hidden` when it is hidden by hand or folded away with its
  outline group, `filtered` when a filter in force leaves it out. The table's `hidden_columns` lists the columns it
  hides, counted from 1 (column A). Both are left out where everything is shown. Their cells are written as before, in
  every output.
  A file marks a filtered row like one hidden by hand, so any hidden row under a filter in force is said to be
  `filtered`. Workbooks older than Excel 97 say `hidden` for both.
- **A worksheet cell that shows a number has the number itself beside its text**: `Cell::number` in the model, `number`
  in the JSON. Dates and times have none.
- **A formula the file has no result for is marked**: `Cell::uncalculated`, `uncalculated` in the JSON. Writers that do
  not calculate leave the result out, and the cell read as an empty one. A row of such cells at the end of a sheet is
  now a row of the table. `.xlsx`.
- **A table made from a chart says so**: `Table::source`, `"source": "chart"` in the JSON. `.docx` and `.pptx`.

### Changed

- **A number in a worksheet is written the way its cell shows it.** The thousands separator, padding zeros, a currency,
  a unit or other text in the format, and the sign its sections give a negative number were left out: 3500 under
  `#,##0` is `3,500`, 7 under `000` is `007`, 12345 under `#,##0" kg"` is `12,345 kg`, -3 under `#,##0;(#,##0)` is
  `(3)`, 0.4 under `0.0%` is `40.0%`. Digits a format would round off are still kept: 1234.56 under `#,##0` is
  `1,234.56`. So a format that shows thousands or millions moves the point: 1234567 under `#,##0,` is `1,234.567`. An
  exponent, a fraction and a format that shows nothing leave the number as stored. `.xlsx` and `.xls`.
- **A chart's title is the caption of its table** (`Table::caption`), written above the table in Markdown and text. It
  was put in the table's first heading.

### Fixed

- **A chart's table has no words the file has not.** Its first heading was `Category`, and a series without a name was
  `Series 1`. The first heading is now the title of the category axis, and where the file names nothing it is empty.
- **The title of a chart's axis is not taken for the chart's title.**

## [0.34.0] - 2026-12-24

### Added

- **A worksheet's rows say their row number.** A table row read from `.xlsx` or `.xls` carries `sheet_row`, counted from
  1 as the sheet shows it, in the model and the JSON. Empty rows of a sheet are not table rows, so a value's address
  could not be told from its place in the table. Its column can: a sheet's table starts at column A.

### Changed

- **A cell's comment is apart from the cell's text**: `Cell::comment` in the model and `comment` in the JSON. It was an
  italic run ` [Comment: ...]` after the value, which only its shape told from the value. Markdown and text output are
  as before (`Cell::text_with_comment()`); `Cell::plain_text()` and a table's CSV now hold the value alone.
- **A percentage in a worksheet keeps its unit**: a cell formatted `0%` that holds 0.25 is `25%`, where it was `0.25`.
  No digit is rounded away: 0.2534 is `25.34%`. `.xlsx` and `.xls`.

### Fixed

- **A time in a worksheet is written as a time.** A cell whose format shows only a time (`h:mm`, `mm:ss`, `h:mm AM/PM`)
  came out as the fraction of a day it is stored as, `0.7048611111111112` for `16:55`. It is written on the 24-hour
  clock, with seconds when the format shows them or they are not zero, and an elapsed time (`[h]:mm`) with all its
  hours: `26:30`. `.xlsx` and `.xls`.
- **`.pptx`: an empty placeholder is empty.** A box left empty on a slide was read as the text its layout or master
  holds for it -- `Click to edit Master text styles` -- which PowerPoint only shows while the slide is edited. What a
  placeholder inherits is its bullets, not text. Reported by DarkSorrow in #18.
- **`.xlsx`: dates of a workbook that counts its days from 1904** were four years and a day early.
- **A format with a word in quotes is not taken for a date.** In `.xlsx`, `0 "days"` made a date of the number.
- **`.xlsx`: a sheet name with `&`, `<` or `>` in it** was read with the XML entity (`Q&amp;A`).
- **`.xlsx`: a comment on an empty cell is read** when the sheet does not write that cell or its row, as in `.xls`.
- **`.xlsx`: a comment on a cell that shows a picture is read** when the file keeps `#VALUE!` as the cell's value.

## [0.33.0] - 2026-12-24

### Added

- **Linux on arm64 and Windows on arm64.** The NuGet and PyPI packages carry native libraries for `linux-arm64`,
  `linux-musl-arm64` and `win-arm64` -- the first is what a container on an Apple Silicon machine runs, where loading
  the library failed -- and each release has a command-line binary and a C-ABI library for them. The Linux (glibc)
  library asks for glibc 2.35, as the x64 one does.
- **How much of a document is hidden**: `Document::hidden_content()` counts the hidden sheets or slides, the characters
  of hidden text and the pictures in it -- `undoc_hidden_content` in the C ABI, `GetHiddenContent()` in C#,
  `hidden_content` in Python, `hiddenContent()` in JavaScript, and a line of `undoc info`. The README has a table of
  what is left out and what is not.

### Fixed

- **DOCX: bold, italic, strikethrough and hidden set by a paragraph's style and a character style both are off**
  (toggle properties, ECMA-376 17.7.3): emphasis in an italic quotation is upright. They were on.
- **DOCX: the formatting a paragraph or a run had before a tracked change is not its formatting.** What
  `w:pPrChange` and `w:rPrChange` keep was read over the current properties: text once bold was bold.
- **`.doc`: text shown in a paragraph of a hidden style is read.** Such a run reverses what its style says
  (`sprmCFVanish` 0x81), which was taken for hidden text and dropped.
- **A paragraph numbered by its style is a list item, and a numbered heading says its number.** Only a paragraph's own
  numbering was read, so the items of `List Bullet` and `List Number` were plain paragraphs and the number of a heading
  (`제1장`, `1.2`) was nowhere. In DOCX the list comes from the style and the styles it is based on, at the level tied to
  the style (ECMA-376 17.3.1.19, 17.9.23), and `numId` 0 turns it off; in `.doc` it comes from the paragraph properties
  of the style sheet, as does the outline level of a style that is not a built-in heading.
- **DOCX: a table cell keeps every paragraph.** One that repeated the paragraph before it was dropped, and so was the
  second half of a cell whose halves are alike: a cell of `3,520`, `0`, `0`, `0`, `17,542` came out as `3,520`, `0`,
  `17,542`, its values no longer in line with the labels beside them.
- **DOCX: a paragraph that sets its own outline level is a heading.** `w:outlineLvl` was read from styles only, so the
  headings of a document that formats them by hand -- as one converted from a web page does -- were body text
  (ECMA-376 17.3.1.20). Level 9 on a paragraph makes body text of a heading style. `.doc` files were read this way.
- **DOCX: a list defined through a numbering style has its markers** (`w:numStyleLink`, `w:styleLink`), and neither the
  numbering a paragraph had before a tracked change nor that of a text box in it is taken for its own.

### Changed

- **Breaking: what a document hides is left out of Markdown, plain text and extracted tables.** Hidden text in DOCX
  (`w:vanish`, on the run or through its styles), hidden and very hidden sheets in XLSX and XLS, and hidden slides in
  PPTX and PPT were written like the rest, with nothing to tell them apart. They are now marked in the model and in
  JSON (`hidden`, `visibility`), and `RenderOptions::include_hidden` -- `--include-hidden`, `include_hidden`,
  `IncludeHidden` -- writes them as before. The commands say on standard error what they left out. Hidden text of
  `.doc` files, which was dropped, is marked too, and is found where a style hides it.
- **Breaking: `render_section_to_string` takes `follows`**, whether another section was written before this one. It was
  taken from the section's number, which is wrong once the first sheet or slide is left out.
- **Shapes and pictures that are not displayed are left out** of what is rendered, marked and counted like hidden text:
  `hidden` on the properties of a DrawingML object, or of the group it is in, in DOCX, XLSX and PPTX. They were written,
  and drawn on a rendered slide.
- **A paragraph in a heading style is a heading in Markdown when it is numbered or bulleted too**: `## 1.2 Scope`, the
  number before the text as the document shows it. It was a list item, and its heading was lost. A bullet is not
  written. A paragraph whose text reads as a list item or as running text stays an item.

## [0.32.0] - 2026-12-20

### Added

- **A list item carries its marker as the document shows it: `list_info.marker_text`.** In Word documents
  it is the level's text with each number in its own format — `제1조`, `가)`, `1.2.ii`, `※` — following
  ECMA-376 17.9 and, where Word departs from it, what Word does (`ganada` starts over after 하).
  `w:lvlOverride`, `w:startOverride`, `w:lvlRestart` and `w:isLgl` count, and lists sharing one abstract
  definition number on together unless one starts over. `.doc` files read the same from their list tables, and
  slides from their autonumber scheme. The field is absent where the text is not known: a picture bullet, a
  number format or a symbol font without a known mapping. Plain text, and Markdown table cells, write a number
  as it is shown (`가) `); Markdown lists stay `1.`.
- **DOCX: equations are text.** `m:oMath` is written on one line in linear form (Unicode Technical Note 28):
  `x^2`, `(a+b)/2`, `∑_(i=1)^n i`. It was dropped.
- **DOCX: symbol characters (`w:sym`) are text.** Symbol codes are read through Adobe's mapping, and the
  bullets, check boxes and arrows of Wingdings, Monotype Sorts and Zapf Dingbats as the characters Unicode has
  for them, in `.doc` files too. A code with no known character stays the private-use character Word stores.
- **`cargo binstall undoc-cli` installs the release binary** instead of building from source: the package says where
  each platform's archive is. (#17, @Retengart)

### Fixed

- **DOCX: every number format makes a numbered list.** Formats other than decimal, letters and Roman numerals
  (`ganada`, `decimalEnclosedCircle`, `koreanDigital`, …) were read as bullets.
- **DOCX: text moved away is no longer text of the document.** `w:moveFrom` is a deletion and `w:moveTo` an
  insertion, so moved text reads once, and a paragraph moved or deleted whole uses up no list number.
- **DOCX: `ShowMarkup` and `RejectAll` show deleted text.** `w:delText` was never read. JSON now holds such
  runs with `"revision": "deleted"`.
- **Plain text leaves deleted text out, and follows `revision_handling`.** It held the deleted text of `.doc` files.
- **DOCX: a code listing only some of whose lines carry a code style is one block.** In a listing typed
  in a monospaced face, a line styled `HTML Preformatted` was fenced by itself and the lines around it
  were paragraphs. A line set in a monospaced face throughout, next to a code paragraph, is now a line
  of its block, as are the empty paragraphs between two such lines. A monospaced face alone still
  makes no block, nor does it count where it is the face of the document's default paragraph style.

### Changed

- **`unparser-shared` 0.13.** The errors that name the path they failed on come from its `fs_path`
  module instead of a copy here; the messages are the same. `pulldown-cmark-to-cmark`, which the
  `refine` pass writes with, goes from 22 to 23.

## [0.31.1] - 2026-12-15

### Added

- **`undoc <file> -o <dir>` works.** Without a subcommand the output directory was taken only as
  the second argument, and `-o` -- which `convert` takes -- was refused as an unexpected argument. It
  is now accepted there too; giving both is an error.

### Changed

- The native libraries, command-line tool and bindings link `serde_json` 1.0.157, outside the
  range of RUSTSEC-2026-0649, -0650 (a stack overflow parsing a `Value` from untrusted input) and
  -0659; `serde` 1.0.230 and `pin-project-lite` 0.2.19 replace releases that were yanked.
- Compound files (`.doc`, `.xls`, `.ppt`) are opened with `cfb` 0.17, which repairs under its
  permissive validation what undoc repaired itself before handing a file over: a FAT with entries
  past the end of the file (the Apache POI bug 47950 file), a MiniFAT pointing to a mini sector twice,
  and a DIFAT repeating a FAT sector, which it refuses before reading the sector again. Classifying a
  container no longer reads the whole file a second time when the first opening fails. A file cut
  short inside the sectors its streams use may now open, and reading the stream that runs into the
  missing part is the error.

### Fixed

- **A compound file whose MiniFAT points to a mini sector twice was refused** with `Malformed
  MiniFAT (mini sector 0 pointed to twice)` -- reported for Word 97 documents written by macOS
  TextEdit and `textutil`, which LibreOffice opens (#15). undoc now opens compound files with `cfb`
  0.17, whose permissive validation ends the second chain at such an entry; unused entries left as
  zeros instead of `FREESECT` give exactly that error. Applies to `.doc`, `.xls` and `.ppt` alike.
- **A paragraph in a built-in heading style without an outline level came out as bold text**
  (#16). Heading levels came from `w:outlineLvl` (through `w:basedOn`) and the names Title and
  Subtitle, so a `heading 1` style without an outline level -- as LibreOffice writes it -- gave
  `**Quarterly report**` instead of `# Quarterly report`. A built-in style is identified by its
  name, which stays `heading 1` ... `heading 9` while its ID may be localized; when no style of
  the chain sets an outline level, that name now gives the level, as the binary `.doc` reader
  already does by the built-in style identifier. An outline level set on the style still wins.
- **The error for a compound file whose directory cannot be read says why, and no longer
  suggests encryption.** It read `… — a legacy binary Office format (.doc/.xls/.ppt) or an ECMA-376
  encrypted document`, with a run of spaces in the middle, and dropped what the compound-file reader
  had found; a caller that looked for "encrypted" in the message asked for a password for a file
  that has none. It now reads `OLE/CFB container whose directory could not be read: <reason>`. An
  encrypted document is still reported with `ErrorKind::Encrypted`, which is reached only when the
  directory was read.

## [0.31.0] - 2026-12-05

### Added

- **`TableFallback::Repeat`: a Markdown table in which a merged cell's content fills every cell it
  spans.** With the default, a row under a vertical merge has an empty first cell, so a row read on its
  own -- a search hit, a chunk handed to a language model -- no longer says which group it belongs to.
  `Repeat` writes the merged content into each position the merge covers, across rows and columns, as
  `pandas.read_html` reads a spanning cell. Available as `"repeat"` in the FFI options JSON and the
  Python binding, `TableFallback.Repeat` in the .NET binding, and `--table-mode repeat` on the command
  line. Tables without merged cells render as before.

### Fixed

- **A presentation with a link whose address contains "chart" failed to convert.** PowerPoint
  slides took every relationship whose target mentioned "chart" for a chart and tried to read the
  link's address as a part of the package (`MissingComponent`); Word documents did the same for a
  chart relationship pointing outside the package, and read a `chartEx` relationship's part with the
  chart reader. A chart is now the part an internal `chart` relationship names (ECMA-376 Part 1,
  21.2), resolved like any other relationship target.

- **PowerPoint speaker notes could be attached to the wrong slide.** The notes of a slide were taken
  from the notes part numbered like the slide, but notes parts are numbered in the order they were
  made: in a deck whose first slide has no notes, the second slide's notes are `notesSlide1.xml`, and
  they came out under the first slide. A slide's notes are now the part its `notesSlide`
  relationship names (ECMA-376 Part 1, 13.3.5). The slide number, date, header and footer of the
  notes page are no longer part of the notes text -- the same placeholders a slide already leaves
  out.
- **Nested lists in Markdown were indented two spaces per level, which nests only under a bullet.**
  Under `1. ` an item's content starts at the fourth column, so a sub-item indented two spaces ended
  the numbered list, opened a new one, and the numbering restarted (CommonMark 0.31, 5.2). A
  sub-item is now indented to its parent item's content column -- three spaces under `1. `, four
  under `10. `, two under `- ` -- and an item with no parent item in the document is written at the
  margin instead of indented into a code block.

## [0.30.0] - 2026-12-02

### Changed

- The command-line updater moves to `self_update` 1.3.4, which verifies release signatures with
  `ed25519-dalek` 3 and `curve25519-dalek` 5.1. The previous 4.1 release is in the range an advisory
  published on 2026-11-29 covers (RUSTSEC-2026-0620, an AVX-512 backend that a default build does not
  enable); the update path no longer links it.

### Removed

- **The `async` feature.** It turned on a Tokio dependency and nothing else: the crate has no
  asynchronous API. A manifest that names the feature has to drop it.

### Fixed

- **A small file could make opening a `.doc`, `.xls` or `.ppt` hold hundreds of times its size.** The
  header of a compound file lists the sectors of its allocation table, each once (MS-CFB 2.5); a file
  that repeated one thousands of times had that sector read once for every entry before it was
  refused -- 34 KB of input held 12 MB, and the ratio grows with the file. A file that claimed a table
  longer than itself was padded out to that length before being tried: 1 KB held 7 MB, and up to
  hundreds of megabytes with 4 KiB sectors. Both are now refused before anything is read or padded
  for them. Files whose table reaches past the end only in its last sector still open.

## [0.29.0] - 2026-11-26

### Added

- **Paragraphs a Word document styles as code come out as one fenced block.** A `.docx` paragraph whose
  style is (or is based on) `Source Code`, `HTML Preformatted` or `Code` was written as an ordinary
  paragraph: one blank-line-separated paragraph per line, leading spaces dropped, Markdown characters
  escaped. Consecutive code paragraphs are now one fenced block with their lines and whitespace as
  written; in a table cell each is a code span. The text decides too — a paragraph that sets any of its
  text in a proportional face stays prose (documents keep `HTML Preformatted` on text pasted from a web
  page), and `HTML Preformatted` and `Code` need a monospaced face to show. A monospaced face alone,
  without such a style, does not make a block. The model gains `Paragraph::code_block`; a struct literal
  that names every field of `Paragraph` has to set it.

### Changed

- **Cleanup leaves fenced code blocks as they are.** Its stages rewrote typographic quotes and dashes,
  collapsed runs of spaces and dropped lines that look like page numbers, inside a block as outside it.

### Fixed

- **Every package carries the notices of the crates it links.** The native libraries,
  command-line archives, Python wheel, NuGet package and npm package are built from Rust
  crates whose licences require their notices to travel with each copy; none carried them.
  `THIRD-PARTY-NOTICES` now lists every crate linked for the published targets with its
  licence text, after the notices of the data
  the library embeds, which it already carried.

- **A part that begins with more than one byte-order mark no longer panics or reads garbled.** Decoding
  removes one mark; when another was left at the front of a part whose namespace prefixes had to be
  normalised, the rewrite cut the text three bytes short of each tag — a panic when a cut fell inside
  a character, otherwise a part that failed to parse. Files with a single mark were not affected.
  Present since 0.27.2.

## [0.28.0] - 2026-11-15

### Added

- **An Excel 97-2003 workbook keeps its pictures.** The reader returned each sheet's cells only, so the
  logos, photographs and drawings of a `.xls` were dropped. The workbook's drawing group (its blip store:
  PNG, JPEG, GIF, EMF, WMF and bitmap pictures) is read, and each sheet's shapes that show a picture
  follow the sheet's table as image blocks in drawing order, with the shape's alternative text; a picture
  drawn on several sheets is one resource. Two layouts of the file are handled as Excel writes them: a
  large drawing group is spread over several consecutive records and their continuations, and a sheet's
  drawing carries on in the continuation records that follow an object record and a text box's own text
  and formatting, so a sheet with text boxes keeps the pictures that come after them. Not extracted:
  Macintosh PICT pictures. A GIF that Office keeps in a PNG-typed picture is named `.gif`, as its first
  bytes say, in `.xls`, `.doc` and `.ppt` alike. Of 409 readable public sample workbooks, 36 hold
  pictures (340 image blocks, 217 files); four more keep pictures in the picture store that no sheet
  shape shows (two of them fuzzer files). The number of pictures each file shows was recounted from the
  file's own records by an independent reader, with no difference except the Macintosh pictures; every
  extracted file has its format's signature and all but two decode (one fuzzer file, one whose own data
  is damaged).

- **A PowerPoint 97-2003 slide keeps its pictures.** The reader returned a slide's text only, so every
  picture on a `.ppt` slide was dropped without a trace. A picture shape is now an image block in drawing
  order -- between the texts drawn before and after it -- with the shape's alternative text, and its
  bytes are a resource: PNG, JPEG, BMP and TIFF as stored, EMF and WMF inflated, the way Apache POI's
  HSLF reads the presentation's `Pictures` stream through the drawing group's blip store. A picture
  shown on several slides is one resource. Not extracted: Macintosh PICT pictures, picture fills and
  slide backgrounds, and the pictures of the slide master (they are not drawn by the slide's own
  shapes). Of 120 readable public sample presentations, 48 now yield pictures (512 image blocks, 320
  files); every extracted file starts with its format's signature, and 154 of the 155 PNG and JPEG
  files decode (the remaining one's own data is not decodable).

- **A Word 97-2003 document keeps its floating pictures.** Only a picture set in the text line (an
  inline picture) was read; a picture placed on the page -- anchored to a paragraph, wrapped by the
  text around it -- was dropped, so a `.doc` whose images were all floating came out as text alone.
  A drawn-object character is now tied, through the table of shape anchors, to its shape in the
  main drawing, and the shape's picture is read from the blip store the way an inline one is: the
  paragraph that holds the anchor references it, with the shape's alternative text, and several
  shapes showing one picture share a resource. The pictures of the headers' drawing are not read.
  Of 158 public sample documents, 12 gain pictures (each independently re-counted from the files'
  own structures, with no difference); every extracted file has its format's signature.

- **A PowerPoint 97-2003 slide keeps its tables.** PowerPoint 97-2003 has no table object: a table
  is a group of shapes -- one rectangle per cell, lines for the borders -- and the reader returned
  each cell's text as a paragraph of its own, in the reverse of reading order, so a table came out as a
  run of unrelated lines. A group that states the table group properties is now read as a table, where
  it is drawn on the slide: the cells are laid out by position on the grid their edges make, a cell
  that covers several columns or rows is one cell with a `col_span` / `row_span`, and a table whose
  group sets the first-row flag has a header row. A group whose cells do not fill a grid exactly, or
  whose rows are not the number it states, is not read as a table and its texts are read as before.
  Of 147 public sample presentations, 16 hold tables -- 48 in all, each laid out as the independent
  survey of their shapes predicts -- and no text is lost or added in any of them.

- **A rendered slide draws its charts.** The slide rasterizer (feature `raster`) left every chart as a
  hole and counted it in `SlideRasterGaps::charts`. It now paints the data of a chart part as the plain
  chart it describes, inside the chart's frame: clustered, stacked and percent-stacked columns and
  bars, lines with markers, areas, scatter and radar plots, and pies and doughnuts, with the title, the legend, the gridlines,
  the value axis (on round numbers, or the bounds the chart fixes) and the category labels, in the
  series' own colors or the theme's accents, in the text sizes the chart declares for its axes, legend
  and title (kept within what the frame can hold). It is a stand-in, not PowerPoint's drawing -- layout,
  fonts, trend lines and effects are not reproduced -- so a chart painted this way is
  counted in the new `SlideRasterGaps::approximated_charts`, and `charts` now counts only the charts
  that are not drawn: a kind this does not paint (bubble, stock, surface) or one with no
  data. A series' data labels (value, percent and category name on a pie) are drawn, and the number
  format of the value axis and of the labels (`0%`, `0.0`, `#,##0`, quoted text) is applied. A chart
  that puts some of its series on a second value axis (columns and a line on two scales) draws them on
  that axis, with its labels on the right; a third pair of axes is not painted. Every bar,
  column, line and pie chart among the public sample presentations was drawn and compared by eye with
  its data. The count is in the C ABI's `out_info` JSON (`gaps.approximated_charts`),
  .NET's `RenderGaps.ApproximatedCharts` and Python's `gaps["approximated_charts"]`; `IsEmpty` is false
  for a slide with an approximated chart.

### Changed

- **`Document::resources` is a `BTreeMap`, so the same document gives the same output on every run.**
  The resources were a `HashMap`, whose iteration order changes from one process to the next: the JSON
  of a document with images listed them in a different order each time (59 of 1 298 public sample
  documents were not byte-identical between two runs; Markdown was identical in all of them), and the
  list of resource ids a binding reads, the order `ResourceExtracted` events stream in and the order
  the CLI writes extracted files in varied the same way. They are now ordered by id. A caller that
  names the map's type changes `HashMap<String, Resource>` to `BTreeMap<String, Resource>`; `get`,
  `insert`, `keys`, `values` and `iter` are unchanged.

- **A bulleted or numbered paragraph of a `.pptx` slide is a list item.** Only a picture bullet marked
  its paragraph as a list item (`list_info`); the ordinary bullet of a body placeholder -- the kind
  nearly every slide has -- and automatic numbering did not, so a bulleted slide came out as a run of
  plain paragraphs. A character bullet (`a:buChar`) is now a bullet item and automatic numbering
  (`a:buAutoNum`) a numbered one, with the paragraph's level giving the nesting; they come the way a
  picture bullet already did: from the master's text styles, the layout and master placeholders, the
  shape's list style and the paragraph's own properties, a level's `a:buNone` cancelling an inherited
  marker. Numbers continue down consecutive paragraphs of a level (honouring `startAt` and the
  numbering scheme) and start over after a shallower paragraph or one that is not numbered at that
  level. The Markdown shows what the slide shows -- `- item`, nested lists, `1. step` -- and the text of
  the deck is the same: of 83 public sample presentations, 27 change, 12 list items become 1 094, and
  every deck keeps exactly its characters. A shape that is not a placeholder inherits nothing.

- **A `.pptx` slide is read in the order its shapes are listed.** The text of all shapes came first,
  then every table, every chart and every picture, so a picture landed after all the text of its slide
  and a caption was cut off from it. Each kind is still read by its own reader, but each block now
  carries where it sits in the slide's XML, and the slide's blocks follow that: a picture between the
  title and the text drawn after it, a table between the paragraphs on either side of it, a chart
  where the slide draws it. Charts already followed the order they are drawn in among themselves. Of 95
  public sample presentations, 15 change and none gains or loses a character (checked as an equal
  multiset of the characters of each file's Markdown).

- **A table cell's list items keep their markers.** A table cell's paragraph was a list item only when
  its bullet was a picture: `a:buChar` and `a:buAutoNum` in a `.pptx` cell were ignored, and the
  Markdown of any table -- `.docx`, `.doc` and `.pptx` alike -- wrote a cell's list items as plain
  lines joined by `<br>`, so "1. step" and "- item" lost their markers. A cell paragraph of a `.pptx`
  now takes its own character bullet or automatic number (numbers continue down the paragraphs of one
  cell and start over in the next; `a:buNone` is no marker), and a cell's list item is written with its
  marker as its first characters (`1. One<br>2. Two`, `- Dot`), since a Markdown table cell cannot hold
  a list. A table cell inherits no bullet from the presentation's default text style.

### Fixed

- **The Linux (glibc) library and command-line binary no longer require glibc 2.43.** 0.27.3 was
  built on a runner image whose libm versions `acosf`, `atan2f` and `log10f` at GLIBC_2.43, so its Linux
  library did not load on Ubuntu 24.04 or on the default .NET container images (glibc 2.39); the
  releases before it asked for 2.35. The glibc builds now run on an image with glibc 2.35, and the release
  stops when a binary asks for more than that. The requirement -- glibc 2.35 or newer; the musl archive
  has none -- is stated in the README.
- **Three files that crashed the reader no longer do.** Reading each of them ended the process -- the
  kind of failure a caller cannot catch. A `.xlsx` whose one million-character shared string is used by
  twelve thousand cells made an output of billions of bytes and died allocating it; a shared string is
  now kept to the 32,767 characters Excel lets a cell hold, which a file written by Excel never
  exceeds. A `.docx` that nests five thousand tables inside table cells overflowed the stack, one
  level per table; tables are now read to a depth of 64 (the deepest of 130 public sample
  documents nests four) and a table nested deeper is not read. A `.doc` whose header and footer
  positions sum past the range of a 32-bit integer panicked in a debug build and read a wrong range in a
  release build; the positions are now added without overflow, and the reservation for a story's
  characters is bounded by the stream they come from, not by the length the file names (a four-billion
  character story asked for fifty gigabytes); an `.xls` hyperlink to a file no longer reserves the
  four-billion-byte path length its record may name. Of 1,298 public sample files the output of every
  other file is unchanged.

- **A Word, Excel or PowerPoint 97-2003 file whose allocation table lists more sectors than the file
  holds is read.** The `cfb` crate refuses such a file (`Malformed FAT (FAT has 128 entries, but file
  has only 52 sectors)`) when the unused entries are `ENDOFCHAIN` rather than free, though nothing
  points at them and Apache POI, `olefile` and Microsoft's own readers open it; the three Word
  documents of that kind among the public samples (POI bug 47950) were reported as an unreadable
  container. They are now opened with the missing sectors added, only when nothing in the file points
  past its end; a truncated file stays an error.

- **An Office Open XML package whose part names differ in case, or use backslashes for slashes, is read.**
  Part names compare without regard to ASCII case (ECMA-376 Part 2, 9.1.1.1), but a package that wrote
  `[content_types].xml` and `xl/sharedstrings.xml` was reported as missing `[Content_Types].xml`, and one
  that wrote `xl\workbook.xml` as missing its workbook. A part is now found by its exact name, and failing
  that by the one entry that differs only in the case of ASCII letters or in backslashes for slashes
  (Apache POI's bug 49609 package, a two-sheet workbook of 269 KB per sheet, is one of the public
  samples that read now). The names `list_files` reports have slashes.

- **A tie between font sizes no longer depends on the run.** The body font size of a document and the
  dominant font size of a paragraph -- which decide whether a paragraph is read as a heading -- were
  picked from a map by the largest count; when two sizes were equally frequent the one chosen was
  whichever the map handed out last, so the same file could be read with different headings on two runs.
  The smaller size is the body text, and a paragraph's dominant size is, of equal ones, the one it uses first.

- **The charts of a `.pptx` slide come in the order the slide draws them, the same on every run.** A
  slide with several charts gave their data tables in the order a map of the slide's relationships
  handed them out, which changes from one run to the next -- the same file converted twice could put
  its charts in a different order. They now follow the order in which the slide names them.

- **A Word 97-2003 table keeps its vertically merged cells.** A cell that Word merged with the cell
  above it was read as an empty cell of its own, so a label spanning several rows sat in the first
  row with blank cells under it. The cells a table definition marks as continuing a merged range are
  now joined to the cell that started it, which spans one row more for each (`row_span`), the way a
  `.docx` table reads. Cells are matched by the boundary of their column, not by their place in the
  row, because a row can state more cells than the one that started the range; a range ends at the
  first row that does not continue it, text a continuing cell holds is kept on the cell that started
  the range, and rows that state no column boundaries are left as they were. Of 158 public sample
  documents, 6 change; in each the number of cells removed equals the number of rows spanned and no
  text is lost.

- **A Word 97-2003 table whose rows have different numbers of cells keeps its columns.** Word marks no
  horizontal merge in a `.doc` table: each row states where its own cells end, so a row with fewer, wider
  cells has fewer boundaries. The reader took every row's cells as columns of their own, so a merged
  cell sat above the wrong columns and the row was padded at the end. The table's columns are now every
  boundary any row states, and a cell covers the columns between its two boundaries (`col_span`) --
  how Apache POI's HTML converter reads it. A row whose boundaries do not match its cells is left as
  it was; rows that state the same boundaries are unchanged. Of 150 public sample documents, 7 change.
- **Converting a presentation or workbook no longer reports files it did not write.** The CLI converts
  these section by section and discarded the result of every write -- the JSON preamble, each
  section, each extracted picture or media file -- and counted a picture as written all the same, so
  a folder that could not be created, or a full disk, ended in a success exit code and a summary
  naming files that did not exist. The first write that fails now stops the conversion and fails the
  command with the error.

- **A file that cannot be read says which file.** The error for an input that does not exist or cannot be opened
  named only the operating-system text ("No such file or directory"), so a caller handing in several paths could
  not tell which one failed. It now reads `I/O error: cannot read '<path>': <os text>`; the `io::ErrorKind` is kept,
  the original error stays reachable as its source, and the classification is still `ErrorKind::Io`.

- **The CLI names the file or folder it could not create or write.** An output folder that cannot be created, or a
  file that cannot be written, was reported with the operating-system text alone; it now says `cannot create output
  directory '<path>'` / `cannot write output file '<path>'`, so a command with both an input file and an output
  folder shows which one is at fault. Exit codes and successful output are unchanged.

## [0.27.3] - 2026-11-04

### Fixed

- **A page break written inside a paragraph is a thematic break, not three escaped hyphens.**
  With `emit_page_breaks` on, a page break in the middle of a paragraph wrote `---` between two
  blocks, and the escaping of the paragraph's text then read that line as text and wrote `\---`.
  The paragraph is now escaped piece by piece, each piece a block of its own, so the text after a
  page break is escaped as the start of a block (`1\. Next`) and the thematic break is left as
  it is. In a table cell, whose text is one line, a page break is a space.
- **A line break keeps the words on either side of it apart in Markdown.** A Word line break
  (`<w:br/>`, Shift+Enter), a page break and PowerPoint's `<a:br/>` end a line, but with
  `preserve_line_breaks` off, the default, the Markdown writer wrote nothing for them, so
  `Zero<w:br/>Charlie` came out as `ZeroCharlie` (the plain-text writer kept a newline) and an
  address, a verse or a form label on two lines of one paragraph came out as one word. The break
  is now the space a reflowed paragraph has there -- written once, none at the end of a paragraph
  or beside a space that is already there. Emphasis closes before it (`**Zero.** Charlie`; the
  full stop used to be pushed out of the bold). With `preserve_line_breaks` on the output is as
  before, a hard break. A heading is one line, so its breaks are spaces whatever the options say
  (a hard break had cut a heading after its first line). The same writer serves the legacy
  `.doc` and `.ppt` readers: of 246 Word, PowerPoint, 97-2003 and generated documents, one output
  changes, a price list whose headings and column titles had two words fused
  (`Наименование****продукции`).

## [0.27.2] - 2026-11-03

### Fixed

- **A workbook whose spreadsheet XML uses a namespace prefix is no longer read as empty.**
  Writers that serialise typed elements (the Open XML SDK, Python's `ElementTree` without a
  registered namespace) emit `<x:worksheet xmlns:x="…/spreadsheetml/2006/main">`, `<x:row>`,
  `<x:c>`. The XLSX reader compared the written qualified name with `row`, `c`, `sheet`, so such
  a file produced no sheet, no rows and no cells, with no error. Elements of the workbook,
  worksheet, shared-strings and styles parts are now matched by local name, the sheet's and
  hyperlinks' relationship id is read under whatever prefix the relationships namespace is
  bound to, and the package and part relationship files accept a prefixed
  `Relationships`/`Relationship` as well. Matching by namespace rather than the written prefix
  is how ECMA-376 identifies an element.
- **A Word document whose elements use another namespace prefix is no longer read as empty.**
  The DOCX reader matched the written names (`w:p`, `w:t`, `r:id`, `a:blip`), so a valid
  document written with `ns0:` (Python's `ElementTree` without a registered namespace) or with
  the main namespace as the default produced no paragraphs, runs or tables and no error. Parts
  that bind a known WordprocessingML, DrawingML or relationships namespace to anything but its
  conventional prefix are now respelled with the conventional one before they are read;
  parts that already use it are not touched or parsed again.

## [0.27.1] - 2026-10-24

### Fixed

- **The packages carry a third-party notice for the Symbol-font map.** Word 97-2003 text set in
  the Symbol font is read with the Unicode Consortium's Adobe Symbol mapping, whose terms ask
  that its notice stay attached. `THIRD-PARTY-NOTICES` now holds it and ships in the PyPI,
  NuGet and npm packages and in the CLI and C-library archives of a GitHub release, which
  carried no license text either.
- **A table nested in a cell is no longer lost when its holder is not written as pipes.** The
  Markdown renderer wrote a nested table after the table that holds it, but only on the path
  that writes the holder as a pipe table: a holder with a merged cell under
  `TableFallback::Html`, and a one-cell emphasized table written as a callout quote
  (`callout_blockquote`), returned before the nested tables were reached and dropped them.
  A nested table now follows its holder however the holder is written, after a blank line so
  an HTML holder's block has ended.

## [0.27.0] - 2026-10-15

### Added

- **`undoc-wasm` builds with a subset of the formats.** Its cargo features `docx`, `xlsx`,
  `pptx`, `doc`, `xls` and `ppt` (all on by default) select the parsers in the bundle;
  `--no-default-features --features docx,xlsx,pptx` makes the release `.wasm` 12.8% smaller,
  `docx` alone 25.7%. `supportedFormats()` lists only the formats the build contains, so a
  consumer that asks it keeps working with a reduced build. The published package is unchanged.
- **`FormatType::is_enabled`** says whether this build parses a format. Each format's parser is
  behind the cargo feature of the same name, and a format left out is still recognised and
  rejected as `UnsupportedFormat`; `FormatType::ALL` lists every format the library knows.

### Fixed

- **A worksheet cell whose `r` is not a cell reference no longer overflows or fills a huge
  row.** The column of a reference was computed from all its letters, so a long attribute
  value overflowed it -- a panic with overflow checks, such as a Rust consumer's debug build --
  and a column far past the sheet made the row fill every column up to it. A reference is now
  read as ECMA-376 writes it (column letters `A`..`XFD`, then a row 1..1 048 576); anything
  else is a cell in the next column, as a cell without a reference already was. Found by the
  fuzzer.
- **An empty worksheet cell far to the right no longer widens its row.** A row was filled
  with empty cells up to the column of every cell it wrote, including cells with no value
  (a styled cell at `XFD` cost 16 384 cells, in every row that had one), and the trailing
  empty columns were only trimmed after that allocation. A cell with no content that owns
  no merge now leaves its column to the next cell with content. Rendered output is
  unchanged; in the table model, a row no longer ends in empty cells past its last value.

### Changed

- Requires `unparser-shared` 0.12: a cell span past HTML's bounds (1000 columns, 65 534
  rows) is read as the bound when a table is laid out.

## [0.26.0] - 2026-10-15

### Changed

- Requires `unparser-shared` 0.11.

### Fixed

- **A decompression bomb is an error, not an allocation.** A part of an OOXML package was read
  to its end however far it expanded, so a few kilobytes that inflate to gigabytes exhausted
  memory and ended the process. A part that expands more than a hundredfold past its first
  100 KiB (or past 4 GiB) is now a damaged archive (`ErrorKind::ZipArchive`), as Apache POI
  reads it.

## [0.25.0] - 2026-10-14

### Added

- **Word 6.0 and Word 95 `.doc` files are read.** They were rejected as `UnsupportedFormat`.
  Their text — paragraphs, line and page breaks, a field's result without its instruction — is
  now read, fast-saved files included, in the code page the document's fonts name
  (Windows-1252 when none does), with the structure their paragraph properties give it: a
  paragraph in a heading style is a heading, a table is a table, and bold, italic,
  underline, strikethrough, superscript, subscript and hidden text are kept as in a Word 97
  file. Their notes, headers and pictures are not read yet.

### Fixed

- **Text that a Markdown reader would take for HTML stays text.** With `escape_special_chars`
  on (the default), a `<` that can open a tag or an autolink (`Vec<String>`, `<b>`) and a `&`
  that starts a character reference (`AT&amp;T`) are escaped, in paragraphs and table cells
  alike; written bare, `Vec<String>` showed as `Vec` and `<b>` turned the rest of the line bold.
- **A paragraph whose text starts like a list item, a heading or a quote stays a paragraph.**
  With `escape_special_chars` on (the default), a paragraph Word does not number or style that
  begins `* `, `- `, `1. `, `# ` or `> ` was written as is and rendered as a list item, a
  heading or a block quote. The marker is now escaped (`\*`, `1\.`, `\#`, …) at the start of
  each of the paragraph's lines, as it is for a list item's text after its own marker; a
  heading's text is left as it is.
- **A `.pptx` table cell keeps its underline and strikethrough.** A cell's runs were read with
  bold and italic only; one reader of a run's properties now serves table cells, text boxes and
  notes alike.
- **A `.pptx` paragraph's line breaks and fields are read.** A line break inside a paragraph
  (`a:br`) was dropped, so the words either side of it ran together; a field — a slide number,
  a date, kept up to date by the application — lost its text altogether. A break now ends its
  line (`TextRun::line_break`, as in `.docx`) and a field is read as a run of the value it last
  showed, with its formatting. This holds for text boxes, table cells, notes and the text a
  slide's placeholders take from its layout and master — all four now read a paragraph's runs
  through one reader, and that text keeps its bold, italic, underline and strikethrough.
- **A slide layout or master that cannot be parsed is an error.** Reading the text a slide's
  placeholders take from them ignored a malformed part and used what had been read so far; it
  is now reported, as for every other part that is present and unreadable.

### Changed

- **A link to a place in the same document is written as text in every format.** A `.doc`
  link to a bookmark (a table of contents entry, `HYPERLINK \l`) was written as
  `[Heading](#_Toc1)`, and a slide's link to another slide of the deck as `[text](slide3.xml)` —
  links to anchors the output does not have. They are now text, as a `.docx` bookmark link
  already was; their text is still not underlined.

## [0.24.0] - 2026-10-13

### Removed

- **Breaking: `RenderOptions::image_dir` and `RenderOptions::with_image_dir`.** Documented as the
  directory extracted images are saved to, the setting was accepted and never acted on:
  rendering writes no files, so a caller following the crate's own example got Markdown whose
  image links pointed at nothing. Extracted images are `Document::resources`, for the caller to
  write where it wants.

### Changed

- **The CLI checks for a newer release at most once a day, and can be told not to.** Every
  command used to ask GitHub and wait up to half a second for the answer, and nothing turned it
  off. The answer is now cached for a day, so the other runs make no request and wait for
  nothing, and no check is made with `--no-update-check`, with `UNDOC_NO_UPDATE_CHECK=1`
  or `UNPARSER_NO_UPDATE_CHECK=1` set, in CI (`CI` set), or when stderr is not a terminal.
  The README states what the CLI sends over the network.

### Fixed

- **A hyperlink's text is no longer wrapped in `<u>…</u>`.** Since character styles came to be
  applied (0.20.0), Word's `Hyperlink` style — which draws every link underlined — put its
  underline on the link's text, so links came out as `[<u>text</u>](url)` and the entries of a
  table of contents as `<u>Heading</u>`. A link is underlined because it is a link: text inside
  a hyperlink (to an address or to a bookmark, in `.docx`, `.pptx` and `.doc`) is not recorded as
  underlined, whether the underline came from a style or was written on the run. Text
  underlined outside a link keeps it.
- **A `HYPERLINK` field in a `.docx` is a link.** A link written as a field (`fldChar` or
  `fldSimple`) rather than a `w:hyperlink` element came out as plain text; its result is now a
  link to the field's address, as it already was in `.doc`.
- **Table cells are read like the body's paragraphs.** A cell's paragraphs had a reader of their
  own that kept bold, italic, underline and strikethrough but dropped the rest: a link in a cell
  came out as plain text, and tracked changes, tabs, line breaks, footnote references,
  superscript and subscript, code styles and the paragraph's alignment were lost. Cells now go
  through the same paragraph reader as the body. A heading style in a cell still makes no
  heading.
- **Attribute values with character references are read resolved** — a `HYPERLINK` field's
  `w:instr`, a VML picture's title (`&amp;` read as `&`).

## [0.23.0] - 2026-10-12

### Added

- **Every rendering setting through the C ABI.** `undoc_to_markdown_with_options(doc,
  options_json)` renders with a JSON object of options: `image_path_prefix`, `include_images`,
  `table_fallback` (`"markdown"`, `"html"`), `max_heading_level`, `include_frontmatter`,
  `preserve_line_breaks`, `include_empty_paragraphs`, `list_marker`, `paragraph_spacing`,
  `escape_special_chars`, `cleanup_preset` (`"none"`, `"minimal"`, `"standard"`,
  `"aggressive"`), `refine`, `revision_handling` (`"accept_all"`, `"reject_all"`,
  `"show_markup"`), `strip_redundant_emphasis_in_headings`, `emit_page_breaks`,
  `include_headers_footers`, `callout_blockquote` and `section_markers` (`"none"`,
  `"comment"`). Every field is optional and an absent one keeps its default; NULL is the
  defaults. Malformed JSON, a field the library does not know, or a value it cannot honour
  fails with `UNDOC_ERROR_INVALID_ARGUMENT` instead of being ignored. The flag bitmask of
  `undoc_to_markdown` reaches four settings and keeps working unchanged.
- The bindings render through it. Python `Undoc.to_markdown` gains keyword arguments for every
  setting (`image_path_prefix`, `include_images`, `table_fallback`, `max_heading_level`,
  `preserve_line_breaks`, `include_empty_paragraphs`, `list_marker`, `cleanup`,
  `revision_handling`, `strip_redundant_emphasis_in_headings`, `emit_page_breaks`,
  `include_headers_footers`, `callout_blockquote`, `section_markers`). .NET `MarkdownOptions`
  gains the matching properties, with the enums `TableFallback`, `CleanupPreset`,
  `RevisionHandling` and `SectionMarkerStyle`. A value the library cannot honour raises
  `UndocError` / throws `UndocException` with the invalid-argument kind.

### Changed

- **Breaking: a flag bit the library does not define is an error.** `undoc_to_markdown`
  ignored bits outside `UNDOC_FLAG_*`; it now fails with `UNDOC_ERROR_INVALID_ARGUMENT`. So
  does `UNDOC_FLAG_REFINE` in a build without the `refine` feature, which skipped the pass.
  Published builds include the feature.

### Fixed

- **`paragraph_spacing=False` (Python) and `ParagraphSpacing = false` (.NET) turn the blank
  line between paragraphs off.** The library spaces paragraphs by default and the flag could
  only turn it on, so `False` was ignored. Both now default to `True`, the library's default,
  and `False` reaches the renderer.

### Removed

- **Breaking:** `RenderOptions::use_atx_headers`. Nothing read it: headings are always written
  in ATX form (`#`), whatever it was set to.

## [0.22.0] - 2026-10-10

### Added

- **Tables as CSV from the bindings and the C ABI.** `undoc_tables(doc, tsv)` returns every
  table as CSV (RFC 4180), or tab-separated, with the section it is in (a sheet, a slide, a
  document section) and its place there, as a JSON array of `{"section", "index", "text"}`; a
  table nested in a cell is a table of its own, right after the one that holds it. Python
  `Undoc.get_tables()` and .NET `UndocDocument.GetTables()` wrap it. For library users,
  `Document::tables()` lists the tables with their place — what `undoc tables` writes.

### Changed

- `Table::cell_columns()` and `Table::column_count()` place cells with the walk the family's
  other parsers share (`unparser-shared` 0.8); their results are unchanged.

## [0.21.0] - 2026-10-10

### Added

- **Tables as CSV.** `undoc tables <file>` writes every table as CSV (RFC 4180) — to standard
  output, a blank line between two, or one file per table with `-o DIR`, named for the section
  it is in (a sheet, a slide, a document section) and its place there (`s2-t1.csv`, …);
  tab-separated with `--tsv`. A merged cell's text is in its top-left position and the
  positions it covers are empty, so every record has the same number of fields; a table nested
  in a cell is a table of its own, right after the one that holds it. For library users,
  `Table::to_csv()` and `Table::to_delimited(delimiter)`.

## [0.20.0] - 2026-10-09

### Changed

- **Escaping can be turned off from C, C# and Python.** Escaping special Markdown characters
  is the default, and `UNDOC_FLAG_ESCAPE_SPECIAL` only ever asked for what was already on —
  so C#'s `EscapeSpecialChars = false` (its default) changed nothing. A new
  `UNDOC_FLAG_NO_ESCAPE` (16) turns escaping off; no flags means the library's defaults.
  `UNDOC_FLAG_ESCAPE_SPECIAL` is accepted and has no effect, and its bit is not reused.
  C#'s `EscapeSpecialChars` now defaults to `true`, as does Python's `to_markdown(escape_special=...)`; setting it to `false` sends the new flag.

- **Footnotes and endnotes are structure in the model.** A reference is a `TextRun` with its
  note's label in the new `note` field (and no text), and the note is a new `Block::Note`
  (`label`, `content`) where the section closes; both used to be plain text spelling out
  `[^1]` and `[^1]: …`. Markdown still writes GFM footnotes (`[^1]`, `[^e1]` for endnotes, with
  each later paragraph of a note indented under it), and plain text still writes `[^1]`.
  JSON consumers read the reference from `note` and the note from a `Note` block.

- Requires `unparser-shared` 0.6.

### Fixed

- **Character styles format their runs.** A run's `w:rStyle` was ignored, so text made bold or
  italic through a character style (Word's Strong and Emphasis, or any custom one) came out
  plain. The style's run properties — through its `basedOn` chain — now apply under the run's
  own, which still win. A code character style (pandoc's `VerbatimChar`, Word's `HTML Code`,
  `HTML Keyboard`, `HTML Sample`, `HTML Typewriter`, or a style based on one) marks the run as
  code, written as a code span.
- **Paragraph styles format their runs.** The run properties of a paragraph's `w:pStyle` were
  ignored, so a Quote style in italic, or any paragraph style that sets bold, italic,
  underline, strikethrough, font, size or color, left its text plain. They now apply under the
  run's character style and its own properties — the order Word resolves them in — in body
  text and in table cells. A heading's uniform bold is still dropped from the heading text.
- **Brackets in the text stay text.** `[` and `]` are escaped like the other Markdown
  characters (with `escape_special_chars`, on by default): text reading `[x](y)` became a link
  and lost `(y)`, and a paragraph opening `[x]: y` became a link reference definition, which is
  not printed at all. Footnotes are no longer carried as bracketed text, so escaping does not
  touch them.
- **Merging adjacent runs keeps tracked changes and note references.** Runs were joined when
  their style and link matched, so inserted or deleted text next to plain text lost its
  revision mark, and a note reference disappeared into its neighbour.
- **Code is written raw inside its code span.** A run styled as code was escaped like body
  text and then had its backticks backslash-escaped, but nothing is escaped inside a code span:
  `C:\dir` read back as `C:\\dir`, and a backtick in the code ended the span. The span is now
  fenced with enough backticks instead (`markdown::code_span` from `unparser-shared` 0.6), and a
  code run that is only punctuation, such as `()`, keeps its code formatting.

## [0.19.0] - 2026-10-09

### Added

- **Slide gradients are drawn.** A linear gradient follows its angle (`a:lin`, with `scaled`
  stretching the angle with the shape, so 45° runs corner to corner); a circular path gradient
  spreads from its focus rectangle (`a:fillToRect`) to the farthest corner. Rectangular and
  shape-following paths are drawn as circular ones and counted as approximated. Gradients and
  pictures fill the slide background too (`p:bgPr`), and a gradient line is drawn in its first
  color, counted as approximated.
- **Slide tables are drawn.** A table (`a:tbl` in a graphic frame) is laid out on its grid —
  column widths and row heights, cells spanning columns (`gridSpan`) and rows (`rowSpan`), the
  cells they cover left to them — with each cell's fill, borders (`lnL`, `lnR`, `lnT`, `lnB` and
  the diagonals) and text, inset by the cell margins and anchored top, middle or bottom. It no
  longer counts in `graphic_frames`. The table's style (`tableStyleId`, defined in
  `ppt/tableStyles.xml`) is applied part by part — whole table, column and row bands, first and
  last column and row, corner cells, as `tblPr` turns them on — with each part's fill, borders
  (outer edges on its region's edge, `insideH`/`insideV` within it, `lnRef` through the theme) and
  text color and weight; a cell's own properties win. A style the file does not define counts as
  an approximated fill.
- **SmartArt is drawn.** A diagram is drawn from the shapes PowerPoint drew for it
  (`ppt/diagrams/drawingN.xml`, found through the data part's `dsp:dataModelExt`), placed at its
  graphic frame, with each shape's own text rectangle (`dsp:txXfrm`) and pictures found through
  the drawing's relationships. A diagram with no such part still counts in `graphic_frames`.
- **Theme fill styles are drawn.** A shape's `a:fillRef` and a background's `p:bgRef` paint the
  theme style they name (`fillStyleLst`, and `bgFillStyleLst` from 1001), with `phClr` taken from
  the reference's own color; the color alone stood in for the style before.

### Fixed

- **A slide run's fill colors its text.** Only a solid fill was read: text filled with a
  gradient or pattern was drawn in the color it inherited, and text with no fill — not seen in
  PowerPoint — was drawn anyway. A gradient now draws the text in its first color and a pattern
  in its foreground color, each counted as approximated, and text with no fill is not drawn.

## [0.18.0] - 2026-10-09

### Added

- **Slide rasterization, first stage (feature `raster`, off by default).**
  `PptxParser::render_slide(index, &SlideRasterOptions { dpi })` paints a slide to a
  `RasteredSlide` (RGBA, `to_png()`): the background, the master's and layout's own shapes and
  the slide's shape tree, with every DrawingML preset shape drawn from the ECMA-376 definitions,
  groups, rotation and flips, solid fills and lines through the theme and color map (with
  `lumMod`/`lumOff`/`tint`/`shade`/`alpha`), and style references. What is not painted yet —
  text, pictures, charts, tables and other graphic frames, custom geometry — is counted in
  `SlideRasterGaps`; a gradient or pattern fill is painted in one of its colors and counted as
  approximated.
- **Slide text is drawn.** Each shape's paragraphs are laid out in its text rectangle (insets,
  top/middle/bottom anchoring, left/center/right alignment, margins and first-line indent, line
  spacing, `normAutofit` font scale) with sizes, weight, slant, color and typefaces resolved through
  the run, the shape's list style, the layout's and master's placeholders and the master's text
  styles, theme fonts (`+mn-lt`, `+mj-ea`, per-script faces) included. Lines break at spaces and
  between CJK characters. A placeholder with no position, geometry, fill or line of its own takes
  them from its layout, then its master. Faces come from `SlideRasterOptions::fonts`, then
  `font_dirs`, then the system's font directories (`system_fonts`); no face is bundled. A run drawn
  in a stand-in face counts in `RasteredSlide::substituted_text_runs`; a run no face covers, in a
  script that needs shaping, or in vertical text counts in `SlideRasterGaps::text_runs`.
  Bullets (`buChar`, `buAutoNum`, `buBlip`, with `buFont`, `buClr`, `buSzPct`) hang in the first
  line's indent. A character bullet the named symbol face cannot draw is drawn as `•`. A numbered
  bullet counts through its list — continuing at the same level, starting again after an
  unnumbered paragraph or another scheme, its nested lists ended by an outer paragraph — in the
  Latin, Roman, Arabic (with `.`, `)`, `()` or nothing), circled, full-width and CJK schemes; a
  scheme not drawn yet is written as `1.`, `2.`, …. A picture bullet draws its PNG or JPEG; one that cannot
  be shown keeps its place and counts in `SlideRasterGaps::images`.
- **Slide pictures are drawn.** A picture (`p:pic`) or a shape filled with a picture fills its
  outline with the image — PNG or JPEG — cropped by `srcRect` and stretched over the shape. A
  picture in another format (EMF, WMF, TIFF, …) or one with no place on the slide counts in
  `SlideRasterGaps::images`. A picture a placeholder takes from its layout or master is found
  through that part's relationships.
- **Line ends are drawn.** A line's `headEnd` (at its first point) and `tailEnd` (at its last) —
  triangle, stealth, diamond, oval or open arrow, small, medium or large — are drawn in the line's
  color, sized to its width (2, 3 or 5 times it, from a 2 pt minimum). The line stops at a
  filled head's base, so its end does not show through the tip.
- **Slides render through the C ABI.** `undoc_render_section(doc, index, options_json, out_len,
  out_info)` paints a slide of a parsed `.pptx` to PNG (free with `undoc_free_bytes`), with
  `{"dpi", "font_dirs", "system_fonts"}` options and an `out_info` JSON of the size, the gaps by
  kind and `substituted_text_runs`. A handle parsed from a presentation keeps its parser, so a
  slide is rendered without reading the file again. The `ffi` feature now enables `raster`.
- **Slides render from .NET and Python.** `UndocDocument.RenderSection(index,
  RenderSectionOptions)` returns a `RenderedSection` — the PNG, its size, `Gaps` by kind
  (`IsEmpty` when nothing was left out) and `SubstitutedTextRuns`; options are `Dpi`,
  `FontDirectories` and `SystemFonts`. Python's `Undoc.render_section(index, dpi=150,
  font_dirs=(), system_fonts=True)` returns a `RenderedSection` dataclass with the same fields.
  The same shape as unpdf's `RenderPage` and `render_page`.
- **`ErrorKind::SectionOutOfRange` (300)**, from undoc's own band: an index the document does
  not have. `PptxParser::render_slide` returns it (`Error::SectionOutOfRange { index, count }`)
  where it returned `InvalidData`; a document that is not a presentation is
  `UnsupportedFormat` at the C ABI. Exposed as `UndocErrorKind.SectionOutOfRange` in C# and
  `ErrorKind.SECTION_OUT_OF_RANGE` in Python. A resolution that is not a positive number is now
  refused (`Render`) instead of drawing a 1 × 1 image, and a slide too large to allocate is
  `Render` rather than `InvalidData` — as unpdf's page renderer classifies both.

### Fixed

- **Link and image destinations read back as written.** A target with a parenthesis that does
  not balance (`notes).txt`), a trailing backslash, a character reference (`&amp;`) or a line
  break was written in a form CommonMark reads differently — the link ended early or pointed
  elsewhere. Such targets are now written in the `<...>` form or escaped, and a `|` in a target
  inside a table cell no longer ends the cell. Image alt text additionally escapes `<` and a
  character reference. The writers now come from `unparser-shared` 0.4, shared with the other
  parsers of the family.
- **A `]` in a hyperlink's text no longer ends the link.** Link text was written with the display
  escaping only, which leaves brackets alone — so `see [3]` linked `see [3` and printed the rest —
  and with `escape_special_chars` off nothing was escaped at all. Brackets in link text, a line
  break, and a trailing backslash are now written so the link stays whole whatever that option
  says (`unparser-shared` 0.5).

### Changed

- Updated `zip` to 9. Its archives report each entry name as a result, since a name is
  decoded (as UTF-8, otherwise as CP437); CP437 maps every byte, so no name fails to decode and
  reading is unchanged.

## [0.17.0] - 2026-10-09

### Added

- **Picture bullets name their image.** A PowerPoint paragraph whose bullet is a picture
  (`a:buBlip`, set on the paragraph or in its shape's list style) is now a bullet list item,
  and its `list_info` carries `marker_image`, the id of the image resource that marks it. The
  image is the list's marker glyph, not a picture on the slide, so there is no image block per
  item and Markdown and text stay a plain `- item` list; the resource is traceable through the
  items that show it. `ListInfo` gains `marker_image` (omitted from the JSON when unset).
- **Shapes filled with a picture are images of the slide, sheet or page they sit on.** A PowerPoint
  shape whose fill is a picture (`a:blipFill` in the shape's `spPr`) becomes an image block
  next to the slide's other pictures, with the shape's description as alt text and its size;
  the shape's own text stays text. The same holds for an Excel drawing shape (`xdr:sp`) and a
  Word VML shape filled with a picture (`v:fill` with `r:id`); Word's DrawingML shapes were
  already read. Before this, the image was listed among the resources but nothing in the
  content referenced it.
- **Background and cell pictures are referenced from where they are drawn.** A picture that fills
  a PowerPoint slide background (`p:bg`), a Word page background (`w:background` with a VML
  fill) or an Excel sheet background (`<picture>`) is now named by the section's new
  `background_image` (the id of the image resource; omitted from the JSON when unset). A picture
  that fills a PowerPoint table cell (`a:tcPr` `a:blipFill`) is named by the cell's new
  `background_image`. A background is not content in reading order, so there is no image block
  and Markdown and text are unchanged; a cell's text stays its text. A background a slide takes
  from its layout or master is template decoration like the rest of the layout's media and is
  not referenced. A picture bullet in a PowerPoint table cell paragraph now sets `list_info.marker_image`
  like one in a shape.
- **PowerPoint picture bullets are inherited.** A placeholder paragraph takes its bullet from
  the slide shape's list style, the layout placeholder, the master placeholder and the master's
  text styles (`titleStyle`, `bodyStyle`, `otherStyle`), level by level; `a:buNone`, `a:buChar`
  or `a:buAutoNum` at a nearer level replaces an inherited picture. The image a slide
  inherits this way is listed with the slide's media; an image that no slide paragraph ends up
  with is still not listed.
- **Excel 5.0/95 and Excel 2.x–4.0 workbooks are read.** `.xls` files from every binary Excel
  version now parse into the same sheet tables as Excel 97-2003 ones: Excel 5.0/95 (BIFF5/BIFF7,
  a `Book` stream in a compound file) and the bare record streams of Excel 2.x, 3.0 and 4.0
  (BIFF2–BIFF4), including the Excel 4.0 multi-sheet workbook. Cells, numbers, dates, formula
  results and comments are read as in BIFF8; these versions have no merged cells or hyperlinks.
  Text before BIFF8 is in a code page: the one the workbook's `CODEPAGE` record names, else the
  character set of its fonts (so an Excel 95 workbook written in Korean without a `CODEPAGE`
  record is still read as Korean), else Windows-1252. A byte the code page cannot decode — or any
  non-ASCII byte in a code page left out by building without the `codepages` feature — reads as
  U+FFFD instead of being dropped. Format detection recognises a compound file with a `Book`
  stream and a bare BIFF2–BIFF4 stream as `FormatType::Xls`; both used to be refused
  (`UnsupportedFormat` and `UnknownFormat`).

### Fixed

- **An `.xls` sheet with an embedded chart lost everything written after the chart** — its merged
  cells and comments among them: the chart's own end-of-substream record was taken for the
  sheet's. Embedded substreams are now passed over.
- **Rich-text cells in `.xls` workbooks (`RSTRING`) were left out.** Their text is now read.

- A picture inherited the description of an earlier shape that held no picture (a described
  text box before a picture with no description of its own), and a picture bullet took the
  description of the shape around it. A resource's alt text now comes only from the shape or
  picture that shows it.
- **Picture descriptions can no longer break the image Markdown.** A picture's description was
  written verbatim into `![alt](...)`, so a description with a blank line ended the paragraph
  and left the image as literal text plus a stray body paragraph, and an unbalanced `]` closed
  the alt text early. The alt text is now flattened to one line (runs of whitespace become a
  single space) and `\`, `[`, `]` and `` ` `` are escaped; `|` is escaped as well inside a table
  cell. Applies to DOCX, PPTX, XLSX and the legacy formats alike. The JSON output and the document
  model keep the description unchanged.

## [0.16.1] - 2026-10-08

### Documentation

- **Benchmark results.** `docs/BENCHMARKS.md` reports the scores of the published package on a
  DOCX edition of opendataloader-bench — its real-document ground truth typeset as Word
  documents and scored with that benchmark's own evaluator — with the commands to reproduce
  them. `benchmarks/build_odl_docx.py` builds that corpus. No library changes.

## [0.16.0] - 2026-10-07

### Added

- **Word 97-2003 documents (.doc).** A `.doc` file is read like a `.docx`: paragraphs in
  order, headings from the heading styles and outline levels, tables with their rows and
  cells, hyperlinks, line and page breaks — through every surface (Rust, the CLI, the C ABI,
  .NET, Python and WebAssembly). Field codes leave only their displayed result. An encrypted
  `.doc` reports `Encrypted`; a Word 6.0 or Word 95 file reports `UnsupportedFormat` naming
  it. `FormatType::Doc` is new, and `supportedFormats()` lists it. Before this, every `.doc`
  was `UnsupportedFormat`.
- **Inline pictures in .doc files** become image resources the paragraph references, with
  their alternative text: JPEG, PNG, BMP and TIFF as stored, EMF and WMF inflated from their
  compressed form. Floating pictures are not read yet.
- **Excel 97-2003 workbooks (.xls).** Each worksheet becomes a section with its cells as a
  table, laid out by the same rules as `.xlsx` — merged ranges, empty positions, trimmed
  edges — with text, numbers, dates (1900 and 1904 date systems, built-in and custom date
  formats), booleans, errors and formula results, external hyperlinks, and cell comments.
  Chart sheets are skipped. An encrypted workbook reports `Encrypted`; an Excel 5.0/95
  (BIFF5) workbook reports `UnsupportedFormat` naming it. `FormatType::Xls` is new.
- **PowerPoint 97-2003 presentations (.ppt).** Each slide becomes a section, in presentation
  order, with its text in drawing order — placeholders and text boxes — titles as headings,
  hyperlinks, and the slide's notes as the section's notes, as for `.pptx`. An encrypted
  presentation reports `Encrypted`. `FormatType::Ppt` is new. With `.doc` and `.xls`, every
  Office 97-2003 format is now read.
- **Document properties of the 97-2003 formats.** Title, subject, author, keywords,
  comments, last author, created and modified times, page and word counts and the
  application are read from the summary property set into `Metadata`, as for the Office Open
  XML formats. Strings in a multi-byte or non-Western code page (Shift-JIS, EUC-KR, Windows-1251,
  ...) are decoded with the new default feature `codepages`; without it they are left empty
  rather than shown as the wrong characters.
- **A musl-linked Linux CLI on every release** (`undoc-linux-x86_64-musl-v<version>.tar.gz`),
  for systems without glibc.
- **Prebuilt C-ABI libraries on every release.** Each GitHub Release now carries
  `libundoc-<platform>-v<version>` archives for Windows x64, Linux x64 (glibc and musl) and
  macOS (x64 and arm64), each holding the library and `undoc.h`. Until now the library came
  only inside the .NET and Python packages, or from a source build.

### Fixed

- **A paragraph indented with a tab is not a code block.** Markdown reads a first line that
  opens with a tab or four spaces as indented code, so a `.docx` paragraph starting at a tab
  stop came out as a code block. The indentation is dropped; a paragraph of nothing but
  spaces is kept as the document's own spacing.
- **A musl-linked CLI updates itself to the musl build.** `update` chose its archive by OS
  and architecture alone, so a CLI built for musl (the one that runs on Alpine and other
  systems without glibc) replaced itself with the glibc build, which does not start there.
  It now asks for the `-musl` archive, and finds nothing rather than the glibc one when a
  release lacks it.
- **The C header declares the whole C ABI.** `undoc_get_resource_ids`,
  `undoc_get_resource_info`, `undoc_get_resource_data`, `undoc_free_bytes` and
  `UNDOC_FLAG_REFINE` were exported but missing from `include/undoc.h`.

- **Python: `UNDOC_LIB_PATH` naming no file is an error.** The binding fell back to its packaged
  library without a word when the variable pointed at a path that does not exist, so a
  mistyped path ran other code than the one asked for. Importing now raises `OSError` naming
  the path.

## [0.15.0] - 2026-10-07

### Fixed

- **Markdown and text output no longer add spaces between runs.** A space was inserted
  wherever two runs with different formatting met, so a word whose letters change style came
  apart: `H₂O` written with a subscript run became `H <sub>2</sub> O`, and `Hel` + bold `lo`
  became `Hel **lo**`. The plain-text renderer did the same between any two runs. Runs carry
  their own whitespace (`xml:space="preserve"`), so they are now written side by side, in
  paragraphs and table cells alike.
- **Emphasis next to punctuation is emphasis.** A styled run that began or ended in
  punctuation touching a letter or digit was written with its delimiters against the
  punctuation (`32*, s*`), which CommonMark does not read as emphasis. Such punctuation is now
  written outside the delimiters (`32, *s*`).
- **Emphasis inside a superscript, subscript or underline is emphasis.** Bold or italic was
  wrapped around the HTML tag (`x**<sup>2</sup>**`), where the delimiter touches a letter on
  one side and `<` on the other and is not read as emphasis. It now goes inside the tag
  (`x<sup>**2**</sup>`).

### Changed

- Requires `unparser-shared` 0.3.

## [0.14.0] - 2026-10-06

### Changed

- **A merged cell is recorded once, on the cell that owns it, in every format.** The positions
  a merge covers — the tail of a horizontal span, and the columns a vertical span occupies in
  the rows below — have no cell of their own in the document model and the JSON output. DOCX
  already worked this way; XLSX did not. A worksheet may write a `<c>` for a covered position
  (Excel does when the range is styled), and those became cells of their own. **JSON consumers
  of XLSX tables:** a row under a vertical merge now has fewer cells than the grid has columns;
  use `Table::cell_columns()` (or walk `col_span`/`row_span`) to place cells on the grid.
- `Table::column_count()` counts grid columns, including columns a vertical span from an
  earlier row pushes a row's cells into. It used to sum each row's own spans.

- PowerPoint resources are the media the slides reference, the way Word resources are the
  document's image relationships. Media used only by a slide layout or master, or by nothing,
  is no longer listed.
- A PowerPoint image's alt text is the picture's description (`descr`), as in Word. It used to
  be the shape's name ("Picture 3").

### Added

- Each resource says what it is to the document: `role` is `primary` for an image the document
  shows (or media it plays), `alternate` for another encoding of one — a picture's SVG
  original, written by Office beside its raster rendering — and `layer` for a layer composited
  onto one — an HD Photo (`.wdp`) layer carrying a picture's artistic effects. `companion_of`
  names the primary. Both appear in the JSON output and in the resource info of the C ABI,
  .NET and Python bindings. To take the images a document shows, keep the primaries.
- Resources carry `alt_text` from the picture that shows them (`descr`), and `width`/`height`
  in pixels for PNG, JPEG, GIF and BMP images, read from the image header.
- JPEG XR (`.wdp`, `.hdp`, `.jxr`) is an image type with MIME type `image/vnd.ms-photo`. All
  three formats now share one extension table, so they agree on every file's type and MIME type.
- `Table::cell_columns()` — the grid column each cell starts in.
- PowerPoint tables keep their merges: `gridSpan`/`rowSpan` set `col_span`/`row_span`, and the
  positions marked `hMerge`/`vMerge` are not cells. They used to be read as unmerged empty cells,
  so the HTML table output had no `colspan`/`rowspan`.

### Fixed

- In Word, a picture whose image carries an extension list — an SVG picture, or one with
  artistic effects — was missing from Markdown, text and JSON output: only pictures written as
  an empty `<a:blip/>` were read. A drawing description written with children (a hyperlink)
  was lost the same way.
- In XLSX, Markdown and text output padded a vertically merged cell twice — once for the
  covered cell the worksheet wrote, once for the merge — so every row under a merge gained a
  column and its values moved out from under their headings (an 8-column sheet rendered as 11).
  A horizontally merged range whose covered cells were written gained columns the same way.
- In XLSX, an empty merged range the worksheet does not write at all now keeps its spans, and a
  merge over rows the worksheet omits spans only the rows that are there.
- In XLSX, trimming empty trailing columns measured a cell's index in its row instead of its
  grid column, which cut content from rows under a vertical merge.

## [0.13.4] - 2026-10-06

### Fixed

- A paragraph in a `Heading` style longer than 80 characters is a heading. The default
  renderer demoted it to a plain paragraph by length, while the heading analyzer trusted the
  same style — one input, two outcomes. Both now apply one rule to an explicit heading style:
  it is kept unless the paragraph reads as something else, a list item (it opens with a
  bullet marker) or body text (more than one sentence). Abbreviations (`vs.`, `et al.`) and
  numbered or labelled prefixes (`3. Overview`, `Fig. 2`) do not count as sentence ends.
  The two paths also shared no list of bullet markers; they use one now.

## [0.13.3] - 2026-10-04

### Fixed

- **.NET:** `GetResourceIds` threw `InvalidOperationException` in apps that disable
  reflection-based `System.Text.Json` serialization — trimmed and Native AOT apps, and
  file-based apps (`dotnet run app.cs`). The binding now uses source-generated serialization
  and is marked `IsAotCompatible`, so the trim, AOT and single-file analyzers keep it that way.

## [0.13.2] - 2026-10-03

### Fixed

- The NuGet package, the PyPI package and the `undoc-cli` crate now carry the license text
  (`LICENSE`) next to the `MIT` license expression. Only the npm package had it.

## [0.13.1] - 2026-10-02

### Fixed

- The README still listed `ascii` as a `--table-mode` value and an ASCII table fallback,
  both removed in 0.12.0.

## [0.13.0] - 2026-09-28

### Changed

- **Breaking — the CLI's default output directory now carries the input's extension and
  sits next to the input:** `document.docx` converts into `document_docx_output/` instead of `document_output/`.
  With the stem alone, two inputs differing only in extension (`report.docx` and `report.pptx`) shared one
  directory and the second conversion silently overwrote the first one's `extract.md`
  and images. The extension is lowercased, since `report.DOCX` and `report.docx` are
  the same file where case is ignored. Pass `-o` to choose the directory explicitly, as
  before.

## [0.12.0] - 2026-09-22

### Removed

- **`TableFallback::Ascii`**, and the CLI's `--table-mode ascii` with it. Nothing compared
  against the variant, so selecting it rendered ordinary pipe tables — the documented "ASCII
  art tables" never existed. The option is removed rather than implemented: no consumer asked
  for it, and a name that describes an output nobody produces is worse than no name.
  `Markdown` (the default) and `Html` (which keeps `colspan`/`rowspan` on merged cells) are
  unaffected.

### Added

- `RenderOptions::include_images` (builder: `with_images`) decides whether `![alt](path)`
  references are rendered at all. It defaults to on, so nothing changes unless a caller
  asks for it off -- which is what a caller who is not writing the image files should ask
  for: a reference to a file nobody wrote looks complete and only fails where it is read.

### Fixed

- The `convert` command renders image links that carry the subdirectory it writes the
  images into (`images/image1.png`). The command extracts the files into `images/` and
  rendered the links without that segment, so every converted document with an image
  pointed at a name that exists nowhere -- and nothing failed while doing it. The
  subdirectory is now named once and used for both halves.
- `convert --no-images` no longer renders image references. It skipped writing the files
  but still emitted links to them, which is the same broken document by another route.

- A PPTX slide layout or master whose parts are present but unreadable is now reported as an
  error. Their relationships and XML were read as "absent" whenever reading failed, so the
  placeholders a slide inherits from them disappeared without any failure — unlike every other
  optional part, which is skipped only when it is actually missing.
- In the streaming API, a DOCX whose document cannot be parsed in lenient mode now stops as soon
  as the callback returns `ControlFlow::Break`. That path delivered all three of its events
  regardless, while every other event in the DOCX, XLSX and PPTX streams honoured the break.

### Changed

- The OLE/CFB reader behind legacy-container detection moved to cfb 0.15 (was 0.14). Its
  permissive parser now tolerates a FAT entry that points past the end of the file, so such
  a container is opened and named as the legacy binary format it is, instead of being
  reported as one whose directory could not be read. Detection still never reports these as
  supported -- only the wording of the error changes.

### Documentation

- The README states that there is no error mode: a part that cannot be read is always an
  error, and a successful result is the whole document. The reasoning is now written down
  rather than inferred from the absence of an option, and the section notes that the sibling
  parsers do have a mode.

## [0.11.0] - 2026-09-11

### Changed

- **Breaking:** the shared plumbing — error-kind numbering, the C-ABI helpers and (feature
  `refine`) the markdown shape-refinement pass — now comes from one crate, `unparser-shared`,
  instead of two (`uncore` and `unrefine`). `refine` and `RefineOptions` are still re-exported
  from this crate at the same paths, so code that names them through `undoc` is unaffected. Code
  that named `unrefine::RefineOptions` directly has to switch, because `RenderOptions::refine`
  now holds `unparser_shared::refine::RefineOptions`. The refine pass itself now runs on
  `pulldown-cmark` 0.13 / `pulldown-cmark-to-cmark` 22 rather than 0.12 / 18. Error kinds, the
  C ABI and the bindings are unchanged.

## [0.10.0] - 2026-09-09

### Added

- `supportedFormats()` on the WebAssembly package, returning the formats the library parses as
  `[{"extension":"docx","name":"Word Document"}, ...]`. A consumer deciding which files to hand
  to this package previously had to keep its own copy of the extension list, and that copy went
  quietly stale whenever the library learned a new format. `FormatType::ALL` is the same list on
  the Rust side, and a compile-time exhaustive match keeps a newly added format from being
  omitted from it.

### Fixed

- The npm package now ships its README. The file existed in the repository but the publish
  workflow only copied `LICENSE` into the package directory, so the npm page and the installed
  package carried no usage documentation at all — the sibling packages both had theirs.
- The WebAssembly usage examples no longer open with `import init` and `await init()`. The npm
  package is built for bundlers, where the module initialises itself and no `init` export exists,
  so anyone following the first example stopped on its first line.
- The WebAssembly package description said "Office document extraction" where the crate parses
  OOXML specifically. It now names the formats, matching the library crate's own description.

### Changed

- Refreshed the declared minimum for `colored` (2 → 3), `indicatif` (0.17 → 0.18) and
  `criterion` (0.5 → 0.8). The `indicatif` bump is the one that matters: 0.17 pulled in
  `number_prefix`, which is unmaintained (RUSTSEC-2025-0119), and 0.18 does not depend on it —
  `cargo audit` is now clean without an exemption. `criterion` 0.8 deprecates its `black_box`
  re-export in favour of `std::hint::black_box`, which the benchmark now uses.

- Updated `quick-xml` to 0.42, which replaces its byte-oriented event API with a string-oriented
  one (`QName`, `LocalName` and `Attribute::value` now carry `str`/`Cow<str>` instead of bytes).
  Parsing behaviour is unchanged: the reader is constructed from a `&str` that the container layer
  has already decoded, so the UTF-8 validation the new API performs sits on input that is valid by
  construction. The `from_utf8_lossy` calls the old API required around each element name and
  attribute value could therefore never have substituted a replacement character, and have been
  removed rather than translated — they suggested a tolerance for malformed bytes that the parser
  has never had. Invalid UTF-8 is still rejected where it is actually read, as
  `ErrorKind::Encoding`.

- The declared minimum supported Rust version is now 1.88. It had said 1.87, which the crate
  has not actually built on for some time — a dependency in the tree raised its own floor —
  so anyone taking the manifest at its word got a compile error rather than a clear refusal.
  CI now builds the workspace on exactly the declared version, so the two cannot drift apart
  again.
  The CLI crate, published alongside the library, now declares it as well — it named no
  minimum at all, which reads as "any version" to anyone checking.

## [0.9.0] - 2026-08-20

### Added

- **Markdown shape-refinement pass** (`RenderOptions.refine`, CLI `--refine`, C-ABI
  `UNDOC_FLAG_REFINE`, C# `MarkdownOptions.Refine`, Python `to_markdown(refine=...)`) — a
  lossless, idempotent post-processing pass ([`unrefine`](https://crates.io/crates/unrefine))
  that normalizes table shape, ordered-list numbering, link/image path separators,
  frontmatter formatting, and assigns a GitHub-compatible slug to every heading. Never
  deletes visible text. Off by default — existing output is unaffected.
- Gated behind a new `refine` cargo feature (on by default). `undoc-wasm` excludes it:
  `unrefine` needs a fresh `pulldown-cmark`/`pulldown-cmark-to-cmark` that undoc otherwise
  has no use for, measured at +21.5% wasm bundle size — with the feature off, the delta
  is negligible (+8 bytes).
- The streaming `convert` path now also applies `cleanup` (previously it silently ignored
  `RenderOptions.cleanup` entirely — ⚠️ **cleanup now actually runs on streamed output**, a
  behavior fix bundled with the refine wiring since both post-process the completed file
  the same way) and `refine`, applied together as a single pass after the last section is
  written.

## [0.8.1] - 2026-08-20

### Fixed

- A hyperlink or image destination containing a space is now wrapped in `<...>` —
  previously a raw space produced Markdown that is not valid CommonMark outside
  `<...>` at all, so a downstream consumer read the literal brackets and
  parentheses as text instead of a link. A destination containing a literal `<`
  or `>` is now backslash-escaped rather than percent-encoded, so the escaped
  target still resolves to the original path.

## [0.8.0] - 2026-08-06

### Upgrade notes

- **Tables containing merged cells render differently** — that is the fix, see **Fixed**
  below. Tables without merges are byte-for-byte unchanged, and `TableFallback::Html` is
  unaffected.
- **Some malformed input now reports `ErrorKind::Encoding` (9) where it reported
  `ErrorKind::Io` (2)**: invalid bytes after a UTF-8 BOM, and malformed UTF-16. Callers
  that branch on `kind` should check those branches. No discriminant value changed — only
  which error maps to which existing kind.

### Fixed

- **Tables with merged cells kept their columns aligned.** A merged cell is now anchored
  at the column it starts in, and the columns it covers render as empty cells — in both
  the Markdown and the plain-text renderer.

  Previously a row of merged group labels was narrower than the table (Markdown has no
  colspan), and the renderer made up the difference by padding the *left* of the header
  row while padding the *right* of data rows. Labels ended up under the wrong columns.
  Vertical merges were not tracked at all, so rows below one started a column too far
  left. Neither failure raised anything: the output was a well-formed table that said
  something the document did not.

- **The plain-text renderer no longer drops cells past its column count.** A row wider
  than the table's computed width had its trailing cells discarded outright — silent
  data loss, and only in `--format text`. The column count is now derived from what the
  rows actually need, so there is nothing to drop.

- **Table column alignments follow the column, not the cell index.** The separator row
  read alignments by counting cells, which disagrees with the rendered columns whenever
  a vertical merge shifts a row rightward — every alignment after the merge landed a
  column early. Columns covered by a merge now take the covering cell's alignment
  instead of falling back to left.

- **No `#` is invented in a table's first column.** A short header row used to have a
  literal `#` inserted as a stand-in row-number heading. It came from no cell in the
  input, and it appeared in both renderers.

  **Output change.** Documents whose tables contain merged cells render differently — that
  is the fix. Tables without merges are unchanged. `TableFallback::Html` is unaffected and
  still available for callers that want merges expressed rather than flattened.

- **A UTF-16 package holding only ASCII no longer parses to an empty document.** UTF-16
  without a byte-order mark was detected only after decoding as UTF-8 had failed — but
  UTF-16 of ASCII text *is* valid UTF-8 (every second byte is NUL, which UTF-8 accepts),
  so the decode succeeded and produced element names interleaved with NUL. Nothing
  matched, nothing failed, and the result was a document with no content. Encoding is now
  determined before the UTF-8 attempt, which cannot misfire on real UTF-8 XML because
  XML 1.0 forbids U+0000 in content.

- **Encoding failures report `ErrorKind::Encoding` instead of `ErrorKind::Io`.** Invalid
  bytes after a UTF-8 BOM, and malformed UTF-16 such as an unpaired surrogate, were
  classified as I/O errors, telling callers the storage layer had failed when the content
  was at fault. Odd-length UTF-16 already reported `Encoding`, so the same function
  returned two different discriminants for the same class of problem. No discriminant
  values changed.

- **A decoded XML part declares the encoding it actually has.** After a UTF-16 part is
  decoded the string is UTF-8, and the declaration is now restated to match regardless of
  how the original encoding was spelled — `UTF-16LE` and `utf-16be` were previously left
  in place by a fixed list of literals.

## [0.7.0] - 2026-07-31

### Upgrade notes

`RenderOptions` with no cleanup configured no longer collapses blank lines — see **Changed**
below. Output produced with a cleanup preset is unaffected. Rust callers that set
`CleanupOptions::detect_mojibake` must drop the field; it never did anything.

### Removed

- **`CleanupOptions::detect_mojibake`.** No stage ever read it, so a preset that set it
  promised a behaviour that never ran. The `detect_mojibake()` function stays: it reports
  what it finds and changes nothing, which is a diagnostic a caller invokes deliberately
  rather than a pipeline option. Callers that set the field should drop it.

### Changed
- **`cleanup: None` now means no post-processing at all.** Blank-line collapsing used to run
  regardless of the cleanup options, justified as lossless under CommonMark — true of the
  rendered result, but not of the Markdown itself, which a consumer may diff, cite by line
  number, or chunk for retrieval. Collapsing is part of whitespace normalization now and is
  governed by `CleanupOptions::final_normalize`, which already covers whitespace. Every
  shipped preset enables that option, so **preset-configured output is unchanged**. Two other
  cases do change: `cleanup: None` no longer collapses anything, and `CleanupOptions` built by
  hand with `final_normalize: false` no longer collapses either — previously it did, since the
  pass ran outside the options entirely. This also makes Markdown and text output follow the
  same policy, which they previously did not.

### Fixed
- **Whitespace at a run boundary was rendered inside the markup wrapping the run.** A
  document stores the space around a word in the runs themselves, so a trailing space
  belongs *between* runs: inside the delimiters it becomes `[label ](url)`, where the space
  sits within the link, or `**bold **`, which is not emphasis at all because CommonMark
  refuses a closing delimiter preceded by whitespace. The markup now wraps the trimmed text
  and the whitespace is emitted outside it. A run consisting only of whitespace is treated
  as the separator it is, rather than being wrapped in delimiters around nothing.
- **A thematic break could emit three consecutive newlines.** It prepended its own blank
  line to a paragraph that already ended with one, and the unconditional collapsing pass
  hid the result. The separator is now emitted to fit what precedes it.
- **Nested lists were flattened by whitespace normalization.** The final cleanup stage
  collapsed every run of whitespace, including the indentation at the start of a line —
  and in Markdown that indentation is the only expression of list nesting, so sub-items
  came back out at the top level. The renderer emits two spaces per level for exactly this
  purpose, so cleanup was undoing it. Leading whitespace is now preserved; only trailing
  whitespace and runs inside a line are normalized.
- **Cleanup deleted list items whose text was a number.** A leading dash was treated as
  page-number decoration, so `- 5` and `- 2026` were removed as page furniture — while
  `- 5 -`, which really is page decoration, survived. The two are now told apart by
  symmetry: a dash on both sides is decoration, a dash on the left alone is a Markdown
  list marker. Labelled (`Page 5`), trailing-decorated (`5 -`) and bare short numbers are
  still removed.
- **`preserve_frontmatter` now holds for the whole cleanup pipeline, not just one stage
  of it.** It was passed only to the line filter, so the later stages still saw the
  frontmatter: whitespace normalisation collapsed runs of spaces, which re-nests a YAML
  block, and structure filtering could drop a single-character line. The block is now
  detached before any stage runs and reattached afterwards, so no stage has to know
  about it. An opening fence with no closing fence is not a block and is left in the body.
- **The CLI update notification went to stdout, corrupting piped output.** `md`, `json`
  and `text` emit document data on stdout, so the notification line landed in the middle
  of it — `undoc json … | jq .` failed to parse. It now goes to stderr, where it still
  appears in an interactive terminal.
- **WebAssembly: every thrown error now carries its `kind`, not just the one from
  `parse`.** 0.6.0 documented the property as part of the error contract, but the five
  `OfficeDocument` methods (`fromBytes`, `toMarkdown`, `toText`, `toJson`, `metadata`)
  still threw bare strings — so a caller who followed the documentation and branched on
  `err.kind` got `undefined` from all but one entry point. All of them now throw a real
  `Error` with the same numeric reason the C ABI reports. A failure to serialise metadata
  is reported as `Render`, since producing output is rendering.

## [0.6.0] - 2026-07-30

### Added
- **Structured error classification.** Failures now carry a machine-readable reason
  alongside their message, so consumers can branch on *why* a call failed instead of
  matching on message text.
  - Rust: `ErrorKind` (`#[repr(i32)]`) and `Error::kind()`.
  - C ABI: `undoc_last_error_kind()` and the `UndocErrorKind` enum in `include/undoc.h`.
    Written and cleared in lockstep with `undoc_last_error()`, so a message is never
    paired with a stale reason.
  - C#: `UndocException.Kind` and `UndocErrorKind`.
  - Python: `UndocError.kind` and `ErrorKind`.
  - WebAssembly: the thrown `Error` carries a numeric `kind` property.
  - The numbers are a stable ABI contract: a new reason takes the next free number and
    existing ones are never reused or renumbered, so an unrecognised value can safely be
    treated as a generic failure. Unknown values pass through unchanged in every binding
    rather than being collapsed or rejected. `ErrorKind` is `#[non_exhaustive]`, so Rust
    callers should match it with a `_ =>` arm for the same reason.

### Changed
- Container and XML failures are no longer flattened into a single reason. A damaged
  archive, an unsupported one, a password-protected one, an absent part, an I/O failure
  and an encoding failure are now distinguishable — reported through the existing error
  variants, with no new kind numbers.
- OLE/CFB containers no longer surface as a damaged ZIP archive or an unrecognised file,
  and the two kinds that share that header are now told apart. An OOXML document
  protected with ECMA-376 encryption is a CFB wrapping the encrypted package, so its
  directory is walked for the `EncryptedPackage` stream:
  - Found → reported as **encrypted**, which tells the caller to supply a password.
  - Not found → reported as an **unsupported format**, naming the legacy binary format
    when its well-known stream identifies it (`Word 97-2003 (.doc)`,
    `Excel 97-2003 (.xls)`, `PowerPoint 97-2003 (.ppt)`).
  - A CFB whose directory cannot be read stays unsupported and says so, rather than
    guessing which kind it was.

  Previously both were reported as unsupported, which sent a caller holding a
  password-protected document looking for a file-format converter. Detection happens for
  both the path- and byte-based entry points, and no new kind numbers were needed.
- A password-protected entry inside a container is now reported as encrypted.
- Dependency: added `cfb` 0.10 (with `byteorder`, `fnv`, `uuid`) for the CFB directory
  walk above. Used by format detection only. Pure Rust, so the wasm32 build is unaffected.
- Internal: the FFI last-error/panic-guard plumbing now runs on the shared `uncore`
  crate (thread-local slot, panic guard, boundary-reason helpers) instead of a
  hand-rolled implementation duplicated across the `un*` extraction family. No
  observable change — every `ErrorKind` discriminant, every exported C symbol's name
  and signature, and every failure message stay exactly as they were.

### Fixed
- JSON serialization failures were reported as XML parse errors, pointing callers at the
  input document for a problem in output rendering. They are now render failures.
- `read_xml_optional` silently degraded a part that exists but cannot be read into
  "part absent", contrary to its documented behaviour: every failure to open an entry
  was treated as a missing component. Only a genuinely absent entry is now treated as
  absent.
- `undoc_get_title` / `undoc_get_author` returned NULL with no recorded reason when the
  value existed but held an interior NUL byte, indistinguishable from "not set". The two
  cases are now distinguishable.
- `undoc_section_count` / `undoc_resource_count` did not clear a previous failure, so a
  successful call could leave a stale error recorded.
- The README's C# examples documented an API that does not exist in the published
  package (wrong namespace, wrong method names, wrong return types) and pointed at a
  legacy wrapper file that was not part of any build. The examples now match the shipped
  package, and the unused file has been removed.
- The Python package reported a stale version from `undoc.__version__`. CI now verifies
  it alongside the other version-bearing files.

## [0.5.5] - 2026-07-15

### Fixed
- DOCX header/footer and text-box content could be lost during extraction, including
  table text inside those parts.
- Dependency: crossbeam-epoch 0.9.18 → 0.9.20 (RUSTSEC-2026-0204).

## [0.5.4] - 2026-07-08

### Added
- DOCX headers and footers are now extracted, including first-page and even-page
  variants and content inside text boxes.

## [0.5.3] - 2026-07-05

### Fixed
- Dependency: quick-xml → 0.41 (RUSTSEC-2026-0194, RUSTSEC-2026-0195). quick-xml 0.40+
  emits entity references as separate events, which silently dropped every entity
  (`&amp;`, `&#13;`, …) across text accumulation sites. Entity references are now
  resolved and preserved, with graceful degradation on a stray `&`.

## [0.5.2] - 2026-06-12

### Added
- **FEAT (#8)** — DOCX legacy VML images (`w:pict`/`w:object` > `v:imagedata`), typical of .doc → .docx conversions, are now extracted as inline images. VML inside `mc:Fallback` is still skipped to avoid duplicating the paired DrawingML `mc:Choice` image.
- **FEAT (#8)** — XLSX "Place in Cell" rich-value images (cells with `t="e" vm="N"` and a `#VALUE!` placeholder) are now resolved through the `xl/metadata.xml` → `xl/richData/*` chain and rendered as inline images in their table cell, replacing the placeholder. Files with a missing or foreign rich-data chain degrade gracefully.

### Fixed
- Image-only paragraphs are no longer considered empty, so they survive empty-paragraph filtering (previously dropped VML images inside DOCX table cells).
- CI: npm publish of `@iyulab/undoc` failed with `ENEEDAUTH` — the workflow now configures registry auth via `actions/setup-node`.

## [0.5.1] - 2026-06-12

### Fixed
- **BUG (#7)** — Bare carriage returns (`\r`, stored by Excel/openpyxl as `&#13;` character references) no longer leak into Markdown output, where they split pipe-table rows across physical lines. CR and CRLF are normalized to LF at the shared XML decode layer (covers DOCX, XLSX, and PPTX, including literal CR/CRLF per XML §2.11), and the Markdown/text table renderers additionally treat any remaining CR as a line break when flattening cell text.

## [0.5.0] - 2026-06-01

### Added
- **FEAT-1** — PPTX slide layout / slide master text inheritance. Placeholder shapes that are empty in a slide now inherit text from the slideLayout XML, falling back to the slideMaster XML. This recovers titles and subtitles defined only at the layout or master level.
- **FEAT-2** — DOCX streaming support via `parse_file_streaming`. The entire document is parsed and its sections are delivered as `SectionParsed` events, consistent with PPTX and XLSX streaming APIs. The previous `UnsupportedFormat` error is removed.

## [0.4.1] - 2026-06-01

### Fixed
- **BUG-1** — DOCX paragraphs with both a heading style (`<w:pStyle>`) and list numbering (`<w:numPr>`) no longer render as `# - item`. List items always take precedence over heading formatting.
- **BUG-2** — DOCX tables with vertically merged cells (`<w:vMerge>`) now correctly compute `rowspan` on the originating cell in the HTML table fallback. The `vMerge` origin is tracked at parse-time using a column-cursor + origin-map; continuation cells remain excluded from the cell list as before.

### Added
- **FEAT-3** — Markdown frontmatter now includes a `format: docx|xlsx|pptx` field, making the source document type explicit for LLM pipelines.

## [0.4.0] - 2026-05-31

### Added
- **WASM support**: `undoc-wasm` crate — parse DOCX/XLSX/PPTX in browser/Node.js via wasm-bindgen
- **GitHub Pages playground**: drag-drop live demo at https://iyulab.github.io/undoc/
- `@iyulab/undoc` npm package published on release via `wasm-pack`
- `parse()` module-level function and `OfficeDocument` class with `fromBytes`, `toMarkdown`, `toText`, `toJson`, `format`, `metadata` methods

### Changed
- Filesystem-dependent APIs (`parse_file`, `extract_text`, `to_markdown`, `to_text`, `to_json`, `parse_file_streaming`, parser `open()` methods) now cfg-gated on `not(target_arch = "wasm32")` — no behavior change on native targets
- `zip` dependency: disabled `lzma`/`bzip2`/`xz`/`zstd` compression features (OOXML uses Deflate only; removes C-compiler dependency for WASM builds)

## [0.3.0] - 2026-05-12

### Added

#### Streaming API
- `parse_file_streaming()` — processes PPTX slides and XLSX sheets with bounded memory
- `ParseEvent` enum: `DocumentStart` (with `image_map`), `SectionParsed`, `SectionFailed`, `DocumentEnd`, `ResourceExtracted`
- `SectionStreamOptions` — configure lenient mode and resource extraction for streaming
- `render_section_to_string()` — render a single section to Markdown (streaming renderer)

#### CLI Improvements (parity with unhwp v0.3.0)
- `convert` default output is now **Markdown only** (`extract.md` + `images/`); use `--all` or `--formats` for additional formats
- `--formats <md,txt,json>` — select output formats (comma-separated)
- `--all` — shorthand for `--formats md,txt,json`
- `--no-images` — skip binary resource extraction
- `--quiet` / `-q` — suppress progress output
- `--cleanup none` — explicit no-cleanup option added to `CleanupMode`

#### Architecture
- `cli/src/writer.rs` — `MultiFormatWriter` and `StreamingWriter` separated from CLI logic
- `cmd_convert` rewired to streaming pipeline for PPTX/XLSX; DOCX uses full-parse batch path

### Fixed
- CLI path sanitization in resource extraction (prevent path traversal attacks)
- `cli/Cargo.toml` dep version now exact (`"0.3.0"`) so CI version-check catches drift
- CI `version-check` job now also verifies `cli -> undoc dep` version alignment

## [0.1.0] - 2025-01-20

### Added

- **Core Library**
  - DOCX (Word) document parsing with full structure extraction
  - XLSX (Excel) spreadsheet parsing with shared strings and cell formatting
  - PPTX (PowerPoint) presentation parsing with slide content and notes
  - Common OOXML container handling for all Office formats
  - Automatic format detection from file extension and magic bytes

- **Document Model**
  - Unified document model for all Office formats
  - Metadata extraction (title, author, created, modified dates)
  - Section-based content organization
  - Paragraph model with text runs and styling
  - Table model with cell spans and alignment
  - Resource/media extraction support

- **Rendering**
  - Markdown output with configurable options
  - Plain text extraction
  - JSON serialization (pretty and compact)
  - YAML frontmatter generation
  - Table rendering modes: Markdown, HTML, ASCII
  - Text cleanup presets: Minimal, Standard, Aggressive
  - Configurable maximum heading depth

- **CLI Tool**
  - `markdown` / `md` command for Markdown conversion
  - `text` command for plain text extraction
  - `json` command for JSON output
  - `info` command for document metadata display
  - `extract` command for resource extraction
  - `update` command for self-updating from GitHub releases
  - `version` command for version information
  - Cross-platform support (Windows, Linux, macOS)

- **FFI (Foreign Function Interface)**
  - C-ABI compatible library for native bindings
  - Thread-safe error handling
  - Functions for file and byte array parsing
  - Markdown, text, and JSON rendering
  - C header file for integration
  - C# wrapper class for .NET applications

- **CI/CD**
  - GitHub Actions CI workflow with multi-platform testing
  - Automated release workflow triggered by version changes
  - Multi-platform binary builds (Windows, Linux, macOS Intel/ARM)
  - Automatic GitHub releases with library and CLI artifacts
  - crates.io publishing support

### Technical Details

- Built with Rust for performance and safety
- Parallel processing with Rayon for multi-section documents
- Efficient XML parsing with quick-xml
- ZIP container handling with zip crate
- Self-update mechanism using self_update crate

## [0.1.1] - 2025-12-20

### Added

- **PPTX Table Parsing**
  - Full table extraction from PowerPoint slides (`a:tbl` elements)
  - Header row auto-detection for proper Markdown table rendering
  - Table content ordering (text before tables on each slide)

- **Smart Text Spacing**
  - CJK (Korean, Chinese, Japanese) character detection
  - Automatic spacing between CJK and ASCII characters
  - Intelligent run merging with `merge_adjacent_runs()`

### Fixed

- **Markdown Over-escaping**
  - Context-aware escaping for `*` and `_` characters
  - Fixed `(\* note)` patterns being incorrectly escaped
  - Fixed `*SYNC:` at line start being over-escaped
  - Properly handle emphasis markers near punctuation

### Changed

- **Code Refactoring**
  - Extracted `parse_core_metadata()` to shared container module
  - Removed ~90 lines of duplicate code across DOCX/PPTX/XLSX parsers
  - Improved code maintainability and single source of truth

## [0.1.2] - 2025-12-21

### Fixed

- **FFI Release Build**
  - Fixed GitHub Actions workflow where CLI build would overwrite the FFI-enabled library
  - FFI library artifacts are now preserved before CLI build to prevent filename collision
  - Added FFI export verification step to ensure `undoc_version` and other functions are properly exported
  - Release DLL now correctly contains all C-ABI functions (~1.5MB instead of 0.5MB)

### Changed

- **CI/CD Improvements**
  - Separated FFI library preservation step in release workflow
  - Added automated verification of FFI exports for all platforms
  - Improved error messages for missing exports

## [0.1.3] - 2025-12-21

### Fixed

- **Korean Text Quality**
  - Fixed word-level spacing in Korean DOCX conversion
  - Improved table cell text formatting

## [0.1.4] - 2025-12-21

### Added

- **Korean Word Spacing**
  - Smart word boundary detection for Korean text
  - Automatic spacing between CJK characters and ASCII

### Fixed

- **Table Rendering**
  - Fixed table cell content alignment issues
  - Improved nested table detection

## [0.1.5] - 2025-12-21

### Added

- **Image Extraction (Document Body)**
  - Extract images from `w:drawing` elements in document body
  - Support for alt text extraction from `wp:docPr`

### Fixed

- **Korean Word Spacing**
  - Source fidelity maintained (not a bug - follows original document)

## [0.1.6] - 2025-12-21

### Fixed

- **Image Parsing in Table Cells**
  - Added `w:drawing` element handling to `parse_table()` function
  - Images in table cells now correctly parsed to `para.images` vector
  - Support for `wp:docPr` alt text and `a:blip` resource references

## [0.1.7] - 2025-12-21

### Fixed

- **Image Rendering in Table Cells**
  - Fixed `render_cell_content()` to iterate over `para.images` vector
  - Images now correctly rendered as `![alt](path)` in markdown output
  - Root cause: Two-stage pipeline (parse → render) was incomplete

## [0.1.8] - 2025-12-21

### Added

- **FFI Resource Access API**
  - `undoc_get_resource_ids()`: Get all resource IDs as JSON array
  - `undoc_get_resource_info()`: Get resource metadata as JSON
  - `undoc_get_resource_data()`: Get binary data with length
  - `undoc_free_bytes()`: Free binary data allocated by `undoc_get_resource_data`
  - ID-based access pattern (vs index-based) for natural OOXML alignment
  - Enables C# object-oriented wrapper: `result.Images`, `result.Markdown`

## [0.2.0] - 2026-04-19

### Breaking

- **Strict root-part integrity (XLSX/PPTX)**
  - XLSX files missing `xl/workbook.xml` now return `Error::MissingComponent("xl/workbook.xml")`; previously returned an empty `Document`.
  - PPTX files missing `ppt/presentation.xml` now return `Error::MissingComponent("ppt/presentation.xml")`; previously returned an empty `Document`.
  - Consistent with 0.1.21 behavior for *malformed* root parts (already surfaces `Error::Encoding`). Missing root parts are the same integrity category and no longer fall through silently.
  - Migration: if prior code relied on empty-`Document` behavior for structurally-corrupt inputs, match on `Error::MissingComponent(path)` at the call site and construct an empty `Document` explicitly.

### Fixed

- **Mixed-entity round-trip across all OOXML parsers**
  - Text nodes containing both legitimate entities (e.g. `&amp;`) and malformed entities (e.g. `&bogus;`) in the same span now decode legitimate entities and preserve malformed tokens verbatim.
  - Previously the `quick_xml::escape::unescape` all-or-nothing failure caused the whole span to fall back to raw bytes, leaving legitimate entities over-escaped.
  - Affects DOCX body/textbox/nested tables, PPTX slide text, XLSX shared strings and inline `str` cells, chart labels, and OOXML metadata.

### Added

- **`src/decode.rs` module** — new crate-private module owning lenient XML entity decoding.
  - `lenient_unescape(&str) -> Cow<'_, str>` — fast path via `quick_xml::escape::unescape`; slow path scans `&...;` tokens within a 16-byte window and decodes each independently.
  - `decode_text_lossy(&BytesText) -> String` — content-text wrapper with `String::from_utf8_lossy` substitution.
  - `decode_text_strict(&BytesText, location) -> Result<String>` — metadata wrapper requiring valid UTF-8, surfacing `Error::xml_parse_with_context` on failure.

### Changed

- **Eliminated decoder duplication** — five duplicate `decode_*_lossless` helpers across `src/docx/parser.rs`, `src/pptx/parser.rs`, `src/xlsx/parser.rs`, `src/xlsx/shared_strings.rs`, `src/charts.rs` removed. 15 call sites now route through `crate::decode::decode_text_lossy`.
- **`container::metadata_text_or_raw`** delegates to `crate::decode::decode_text_strict`, gaining mixed-entity decoding while preserving strict-UTF-8 semantics.

## [0.2.1] - 2026-04-27

### Changed (behavior — review before upgrading)

- **`Block::PageBreak` no longer emits `\n\n---\n\n` by default.** Markdown has
  no page concept, and the rule fragments reading flow. Consumers that need
  the old behavior can opt back in via
  `RenderOptions::default().with_emit_page_breaks(true)` or the new
  `RenderOptions::lossless()` preset (which restores both page breaks and
  headers/footers in one shot).
- **DOCX section headers/footers are no longer included by default.** Their
  page-chrome content was contaminating LLM training data. Set
  `with_include_headers_footers(true)` (or use `lossless()`) to restore.
- **Heading paragraphs no longer emit redundant `**…**` wrappers** when the
  whole heading text is uniformly bold (a Word styling artifact). Partial
  bold runs inside headings are still preserved as authored emphasis. The
  same rule applies to header cells in tables. Toggle via
  `with_strip_redundant_emphasis_in_headings(false)` to revert.
- **`undoc md` (Markdown subcommand) now uses the heading analyzer by
  default**, matching the default `Convert` command. Documents that style
  headings via font size + bold (no explicit `Heading` paragraph style) are
  now detected as headings on this code path too.
- **`undoc text` (Text subcommand) now also enables the heading analyzer
  config** for parity with `md` and `convert`. The plain-text renderer
  currently ignores heading levels, so this is a no-op for output today; it
  unifies the three commands' option-building so future heading-aware text
  rendering can light up uniformly.

### Added

- `RenderOptions::lossless()` constructor — opt back into the previous
  rendering behavior in one call (page breaks + headers/footers).
- `RenderOptions::with_emit_page_breaks`,
  `with_include_headers_footers`, `with_callout_blockquote`,
  `with_strip_redundant_emphasis_in_headings` builder methods.
- `RenderOptions::callout_blockquote` (default `false`) — when enabled,
  single-row, single-column tables whose entire content is bold render as
  `> **…**` blockquotes instead of 1×1 markdown tables. Off by default; turn
  on only when the corpus is known to use 1×1 tables exclusively for
  callouts.
- **CLI: `--emit-page-breaks`, `--include-headers-footers`, `--lossless`
  flags on `undoc md` and `undoc convert`** — surface the new
  `RenderOptions` toggles at the CLI so users can opt back into the pre-0.2.1
  page-break / header-footer rendering without writing Rust. `--lossless` is
  a shortcut equivalent to setting both individual toggles. Without these
  flags the CLI follows the new 0.2.1 defaults (page breaks and
  headers/footers off).

### Fixed

- **Markdown escape policy** is now context-aware:
  - `|` is no longer escaped in regular paragraphs — only inside table
    cells where it is the column delimiter. (`v1.0 | 2026-04-27` was
    previously emitted as `v1.0 \| 2026-04-27`.)
  - Intra-word `_` is no longer escaped, per the CommonMark flanking rule
    that intra-word `_` cannot open or close emphasis. Identifiers like
    `YESUNG_OMS_backup`, `snake_case`, `in_house` now pass through
    verbatim instead of `YESUNG\_OMS\_backup`.
- **Tight lists** — consecutive list paragraphs are now joined by a single
  newline so they render as tight markdown lists. Previously every list
  item was separated by a blank line, forcing renderers into "loose list"
  mode with oversized vertical spacing.
- **Cell alignment fallback** — when a table cell has no explicit
  `<w:tcPr>/<w:jc>` (the common case), the renderer now falls back to the
  alignment of the cell's first paragraph (`<w:pPr>/<w:jc>`), recovering
  the visual intent that authors typically express via paragraph
  properties.
