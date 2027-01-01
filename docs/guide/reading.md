# Reading files

## Opening

`litchi::open(path)` reads a file and `litchi::open_bytes(bytes)` reads an
in-memory input. Both detect the format from the content in one pass. Each
returns a `File`: an enum with one
variant per enabled format (`File::Docx`, `File::Xls`, `File::Numbers`, ...),
plus `File::Locked` for an encrypted input and `File::Signed` for a signed
one (see [Security model](security.md)).

### What the file name changes

The content decides the format; a misleading extension never makes Litchi
read a file as another format. The name given to `open` has only these
effects:

- **OOXML extensions** (`.docx`, `.docm`, `.dotx`, `.dotm`, `.xlsx`, `.xlsm`,
  `.xltx`, `.xltm`, `.xlsb`, `.pptx`, `.pptm`, `.ppsx`, `.ppsm`, `.potx`,
  `.potm`):
  - the input must be a ZIP package or a compound file holding an encrypted
    OOXML package. Anything else is first held to the OOXML input-size limit
    (`OpenOptions::ooxml_limits`) and then fails with `corrupt_file`. An RTF
    file renamed `notes.docx` fails with `open`, while `open_bytes` of the
    same bytes opens it as RTF;
  - a compound file that does not hold an encrypted OOXML package fails with
    `corrupt_file` too;
  - an encrypted OOXML package cannot be identified before it is decrypted,
    so `Locked::format()` reports the format the extension names. From
    `open_bytes`, or under another name, it is `None` until the file is
    unlocked;
  - with the default `SourceMode::Auto`, an OpenDocument text package under
    such a name is held to the OOXML input-size limit, and a ZIP whose OOXML
    probe fails (for example on a missing or malformed `[Content_Types].xml`)
    fails with that error, where under another name Litchi would go on to try
    the other ZIP-based formats, such as OpenDocument. With
    `SourceMode::Eager` these two effects do not apply.
- **`.doc`, `.dot` and `.wbk`**: with the default `SourceMode::Auto`, a
  compound file under such a name is read into memory at once instead of on
  demand. The result is the same.

`litchi::open_with` and `litchi::open_bytes_with` take `OpenOptions` for
limits and policy; the common case needs none (see
[Errors and limits](errors-and-limits.md)).

```rust
fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/docx/table-alignment.docx")?;
    let same = litchi::open_bytes(std::fs::read("../../test-data/ooxml/docx/table-alignment.docx")?)?;
    assert_eq!(file.format(), same.format());
    Ok(())
}
```

## Reads every format shares

| Method | Returns |
|---|---|
| `format()` | The detected `FileFormat`. |
| `family()` | `Family::Document`, `Family::Presentation` or `Family::Workbook`. |
| `text()` | The plain text of the whole file. |
| `metadata()` | Title, author, dates and other document properties, or `None` for a format that stores none. |
| `tolerance_report()` | What the reader repaired while opening a damaged file. |
| `capabilities()` | What this handle supports (see below). |

```rust
fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/docx/table-alignment.docx")?;
    println!("{}", file.text()?);
    if let Some(metadata) = file.metadata()? {
        println!("{:?} by {:?}", metadata.title, metadata.author);
    }
    if !file.tolerance_report()?.is_clean() {
        println!("repaired: {:?}", file.tolerance_report()?.repairs());
    }
    Ok(())
}
```

### Document properties by name

`get("/metadata")` returns a node whose `format` uses the property names
accepted by `set`. Use `/metadata/title` to select just the title. A missing
property gives no match in `find` or `query`. A file without any properties
still has a metadata node.

When a workbook has a sheet called `metadata`, `/metadata` selects the sheet.
Use `query("metadata")` to read the document properties or `/metadata/title`
to select one. Sheet assignments such as `name` affect the sheet and
document properties such as `title` still affect the workbook.

```rust
fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/docx/documentProperties.docx")?;
    let title = file.get("/metadata/title")?;
    assert_eq!(title.get(litchi::keys::metadata::TITLE)?.as_deref(), Some("Hello World"));
    assert!(file.query("metadata[title]")?.first()?.is_some());
    Ok(())
}
```

DOC, XLS, PPT and their Office XML counterparts, including XLSB, also
expose custom text, Boolean and numeric values under `custom.<name>`.
For example, `/metadata/custom.Reviewed` selects the value named
`Reviewed`. Quote a path segment containing a slash, as in
`/metadata/"custom.Q1/Q2"`. The JSON view includes custom fields in
`format`. In Rust, the `Metadata` node's `custom_properties()` returns these
file-defined keys separately from the static keys in `view().format()`.
Numbers and Keynote expose their document properties for reading only.

A replayable dump can contain **personal data**. Depending on the format,
it includes title, subject, author, keywords, category, description, company,
manager, language, status (`contentStatus`) and supported custom values.

Existing root settings can also include the last editor (`lastModifiedBy`
in DOC, XLS, RTF and ODT), revision number (DOC, XLS and RTF), creation
and modification dates (DOC and RTF), application name (DOC and XLSX),
editing time (XLSX) and a template name (DOC), which may be a local path.
Dates keep the format's precision and time zone conventions. RTF stores
times without a zone and Word reads them to the minute.

Before sharing a dump, remove the `set` commands for `/metadata` to omit
those properties. Also check every `set` on `/`. Remove the unwanted keys
from `props`, including any `extended.company`, `extended.manager`,
`extended.template`, `extended.application` and `extended.totalTime`.
Delete any `set` left with no properties. A blank document used for replay
may supply its own defaults for omitted fields.
A dump warns when properties cannot be restored within the replay limits.

## Family views

Family reads go through the view of the file's family: `document()`,
`presentation()` or `workbook()`. The document view reads DOC, DOCX, RTF, ODT
and Pages; the presentation view reads PPT, PPTX, ODP and Keynote; the
workbook view reads XLS, XLSX, XLSB, ODS and Numbers. Other OpenDocument
objects use paths, queries and object views instead. A view refuses a file of
another family with the `unsupported_format` code, and `Error::detected` names
the format it found.

```rust
fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/docx/table-alignment.docx")?;
    let document = file.document()?;
    println!("{} paragraphs", document.paragraph_count()?);
    for element in document.elements()? {
        if let Some(paragraph) = element.as_paragraph() {
            println!("{}", paragraph.text()?);
        } else if let Some(table) = element.as_table() {
            println!("table with {} rows", table.row_count()?);
        }
    }

    let error = file.workbook().unwrap_err();
    assert_eq!(error.code(), litchi::Code::UnsupportedFormat);
    assert_eq!(error.detected(), Some(litchi::FileFormat::Docx));
    Ok(())
}
```

Family views also expose fallible lazy iterators. A paragraph, slide or
worksheet is decoded when its iterator item is requested, and `text_to` uses
the same bounded sink contract for the whole family.

```rust
use std::io::Cursor;

fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/docx/table-alignment.docx")?;
    let document = file.document()?;
    if let Some(paragraph) = document.paragraphs_iter()?.next() {
        println!("{}", paragraph?.text()?);
    }

    let mut output = Cursor::new(Vec::new());
    file.text_to(
        &mut output,
        litchi::common::TextOutputOptions::new("\n", "\n", 1_048_576, 10_000),
    )
    .map_err(|error| litchi::Error::new(litchi::Code::IoError, error.to_string()))?;
    Ok(())
}
```

Worksheet text follows the `SheetTextLayout` of the text options
(`TextOutputOptions::with_sheet_layout`). `Dense` writes each worksheet from
`A1` to its last used cell, one line per row and a tab between cells.
`Sparse` writes one line per non-empty cell: its sheet-qualified reference,
a tab and its text, such as `'Sheet1'!C7` followed by a tab and `42`. The
default, `Automatic`, is dense while the used ranges fit the cell budget
(`TextOutputOptions::max_cells`) and sparse otherwise, so a workbook whose
used range is huge but nearly empty still reads as text; `File::text` uses
it. In the sparse layout a backslash, tab, line feed or carriage return in a
sheet name or a cell text is written `\\`, `\t`, `\n` or `\r`, so every cell is
one line. The layout applies to XLS, XLSX and XLSB text and to the streamed
text of the other workbook views; the `File::text` of an ODS spreadsheet stays
dense, and Numbers tables keep their own table text.

[Spreadsheets](spreadsheets.md), [Presentations](presentations.md) and
[Word-processing documents](word-documents.md) cover each view.

## Paths and queries

Every element of a file has a path, such as `/body/p[3]`, `/Sheet1/B2` or
`/slide[2]/shape[1]`. Positions in paths are one-based. `get` resolves a
path and fails with `path_not_found` when nothing is there; `find` returns
`None` instead. `query` takes a CSS-like selector and yields every match in
document order.

```rust
fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/docx/table-alignment.docx")?;

    let paragraph = file.get("/body/p[1]")?;
    assert_eq!(paragraph.kind(), litchi::ElementKind::Paragraph);
    println!("{:?}", paragraph.view().text()?);

    assert!(file.find("/body/p[9999]")?.is_none());

    for heading in file.query("p[style=Heading1]")?.limit(10) {
        let heading = heading?;
        println!("{}: {:?}", heading.path(), heading.view().text()?);
    }
    Ok(())
}
```

Paths and selectors use the same grammar as OfficeCLI, so OfficeCLI scripts
and their paths carry over.

In a PPTX file, `query("tc")` returns table cells. Each cell's text keeps
leading and trailing spaces and uses a line feed for each paragraph boundary
and explicit line break. To read just the first paragraph, append
`/paragraph[1]` to the cell path, as in `/slide[3]/table[1]/tr[4]/tc[3]/paragraph[1]`.

## Saving pictures and embedded files

`File::extract` writes a `picture`, `ole` or `chart` node to a file or an existing
directory. A selector writes each match to a directory, creating it if
needed. An empty selection returns `zero_matches` without creating a directory.
The report lists saved and skipped nodes in document order. A write or size
error after earlier results appears in `stopped`. A single-node error or
an output failure before the first result returns an error directly.

```rust,no_run
use litchi::Overwrite;
use std::path::Path;

let doc = litchi::open("report.docx")?;
let images = doc.extract("picture", Path::new("images"), Overwrite::Refuse)?;
for saved in &images.saved {
    println!("{} {}", saved.node, saved.path.display());
}
for issue in images.skipped.iter().chain(&images.stopped) {
    eprintln!("{} {}", issue.node, issue.reason);
}
# Ok::<(), litchi::Error>(())
```

- A DOCX paragraph chart or PPTX slide chart yields the original chart
  XML part. Its embedded workbook and fallback picture remain separate.
- Pictures are available in DOCX, PPTX, XLSX, XLSB, DOC, PPT, XLS, RTF,
  ODT, ODS and ODP, including inline pictures in flat OpenDocument files.
  Office XML pictures with SVG content yield the original SVG. Packed
  bitmaps receive a BMP file header.
- DOCX, PPTX, XLSX, PPT, RTF and ODP can expose embedded files as `ole` nodes. Office
  files keep their bytes. Windows Package objects yield the enclosed file.
  Other compound files use `.cfb` when their type is unknown. Links and
  ODP objects stored as directories have no single file to save.
- ODT exposes [packaged charts and objects](word-documents.md#embedded-objects-in-odt)
  as `chart` and `ole`. Saving a subdocument includes its package members.

Use a private directory. Litchi strips folders from stored names and
generates a name from the node path and detected type when needed.
Repeated names get a numeric prefix. With `Overwrite::Replace`, files
already in the directory can be replaced. Each file is saved separately,
so earlier files remain if a later one fails. By default the sum of all
saved files may reach 512 MiB, including repeated copies. Use
`File::extract_with_limit` with a final byte count to change that limit.

## Views

`view(mode)` renders the whole file as text in one of these modes;
`view_json(mode)` returns the same view as a serializable value.

| `Mode` | Output |
|---|---|
| `Text` | The text. |
| `Annotated` | The text with each element's path and kind. |
| `Outline` | The structure: sections, headings, sheets or slides. |
| `Stats` | Counts of elements. |
| `Issues` | The findings of `validate()`: a summary line, then one line per finding. |

`Issues` works for every format with a structural validator (OOXML, the legacy
binary formats, RTF and OpenDocument) and fails with `unsupported_capability`
for iWork. `Forms` lists the legacy form fields of DOC, DOCX and RTF files, and the
content controls of DOCX files, with their paths, names and values. Other
formats refuse it. Litchi does not render documents: the `Html`, `Svg`,
`Screenshot` and `Pdf` modes exist so that requests for them fail with
`unsupported_capability`.

```rust
use litchi::view::Mode;

fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/docx/table-alignment.docx")?;
    println!("{}", file.view(Mode::Outline)?);
    println!("{}", file.view(Mode::Issues)?);
    Ok(())
}
```

`view_with`, `view_json_with` and `view_to_with` take `view::Options` that
bound a text or annotated view: a page of lines (`start`, `end`), at most
number of lines (`max_lines`) and, for a workbook, some columns or one
rectangle of one sheet. `Options::builder()` validates them. A bound that a
view cannot honour is refused instead of ignored: the outline and stats views take
none, a document refuses columns and ranges, and a range naming a missing
sheet is `not_found`.

```rust
use litchi::view::{Column, Mode, Options, SheetRange};

fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/docx/table-alignment.docx")?;
    let page = Options::builder().start(2).end(4).build()?;
    println!("{}", file.view_with(Mode::Text, &page)?);

    let book = litchi::open("../../test-data/ooxml/xlsx/ExcelTables.xlsx")?;
    let first = book.workbook()?.worksheet_names()?.remove(0);
    // A quoted sheet name doubles its quotes, as in a spreadsheet formula.
    let range = format!("'{}'!A1:C10", first.replace('\'', "''"));
    let cells = Options::builder()
        .columns([Column::from_letters("A")?, Column::from_letters("C")?])
        .range(SheetRange::parse(&range)?)
        .build()?;
    println!("{}", book.view_with(Mode::Text, &cells)?);
    Ok(())
}
```

## Capabilities

Coverage differs by format. `capabilities()` reports which verbs, elements
and properties this handle supports, and the typed gaps it refuses. Anything
it does not list fails with `unsupported_capability` instead of doing part of
the work.

```rust
use litchi::FileFormat;
use litchi::capabilities::{Capabilities, Verb};

fn main() -> litchi::Result<()> {
    let caps = Capabilities::of(FileFormat::Docx);
    assert!(caps.verb(Verb::Set).is_supported());
    if let Some(paragraph) = caps.element(litchi::ElementKind::Paragraph) {
        for property in paragraph.properties() {
            println!("{} (set: {})", property.name(), property.set());
        }
    }
    Ok(())
}
```

Which formats support the operations beyond reading and the basic write
verbs (`set`, `add`, `remove`, `move_to`, `swap`, transactions, batches,
`save` and `create`, which every format supports):

| Operation | Formats |
|---|---|
| Find and replace | DOC, DOCX, RTF, ODT, OTH, ODM, PPT, PPTX, ODP, XLS, XLSX, XLSB, ODS, Pages, Numbers, Keynote |
| Template merge | DOC, DOCX, RTF, ODT, OTH, ODM, PPT, PPTX, ODP, XLS, XLSX, XLSB, ODS |
| Refresh | DOC, DOCX, ODT, OTH, ODM, PPTX, ODP, XLS, XLSX, XLSB |
| CSV/TSV import | XLS, XLSX, XLSB, ODS |
| Formula evaluation | XLS, XLSX, XLSB |
| Dump as a batch | DOC, DOCX, RTF, ODT, PPT, PPTX, XLS, XLSX, XLSB, ODS |
| Raw part reads | DOCX, PPTX, XLSX, XLSB, packaged OpenDocument |
| Raw part writes (`raw_set`, `add_part`) | DOCX, PPTX, XLSX, XLSB |
| Package validation | every format except Pages, Keynote and Numbers |

`Capabilities::of(format)` describes a format; `file.capabilities()` also
reflects the open handle's state, such as a locked or signed file.

## Format-specific handles

Each `File` variant carries the handle of its format, with reads that only
that format has:

```rust
use litchi::File;

fn main() -> litchi::Result<()> {
    match litchi::open("../../test-data/ooxml/pptx/SmartArt.pptx")? {
        File::Pptx(pptx) => println!("slide size: {:?} EMU", pptx.slide_size()?),
        other => println!("{:?}", other.format()),
    }
    Ok(())
}
```

The per-format modules (`litchi::docx`, `litchi::xlsx`, `litchi::ppt`, ...)
are the format crates themselves, for work the unified API does not cover.
They report their own error types.

## Markdown

With the `markdown` feature, documents, presentations and Excel, ODS and
Numbers workbooks convert to Markdown.

```rust
use litchi::markdown::{LineBreakStyle, MarkdownOptions, ToMarkdown};

fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/docx/table-alignment.docx")?;
    let options = MarkdownOptions {
        line_break_style: LineBreakStyle::Soft,
        ..Default::default()
    };
    println!("{}", file.to_markdown_with_options(&options)?);
    let hard = options.with_line_break_style(LineBreakStyle::Hard);
    println!("{}", file.to_markdown_with_options(&hard)?);
    Ok(())
}
```

To collect embedded images as files, call `File::export_markdown`. Write each
asset under its returned relative path beside the Markdown document. The
library keeps LaTeX delimiters and inline image data by default.

```rust
use litchi::markdown::{MarkdownExport, MarkdownOptions};

fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ole/doc/PngPicture.doc")?;
    let mut export = MarkdownExport::new();
    export.external_images = true;
    export.omit_empty = true;
    let result = file.export_markdown(&MarkdownOptions::new(), &export)?;
    let (path, bytes) = &result.assets[0];
    assert!(result.text.contains(path));
    assert!(bytes.starts_with(b"\x89PNG"));
    Ok(())
}
```

The default, `LineBreakStyle::Soft`, emits a single line feed for a manual
line break in a word-processing paragraph. A Markdown reader may display it
as a space. `LineBreakStyle::Hard` emits a backslash immediately followed by
a line feed. Both styles separate paragraphs with a blank line and use
`<br>` for line breaks inside table cells, including multiline spreadsheet
values. In every format, a vertical tab, U+2028 or a carriage return
without a following line feed in a table cell also becomes `<br>`.
DOCX cell paragraphs are separated by `<br>` in both table styles.
Separate DOC and RTF cell paragraphs use a space in a pipe table
and `<br>` in an HTML table. Fenced code blocks keep literal newlines. ATX
headings keep one source line. Inside a heading, Soft uses a space and Hard uses `<br>`.
Only breaks between a block’s contents produce line-break markup.

Consecutive DOCX paragraphs with the same code style (`Code`, `CodeBlock`,
`Preformatted` or `WBCode`, case insensitive) share one fenced block.
An empty paragraph in that style keeps a blank line. A numbered or
bulleted code paragraph keeps its list marker and uses inline code, with
`<br>` between lines. In both forms the
export keeps the visible text of links and omits their destinations and
inline formatting. An image, note reference or inline equation that cannot
be shown as code returns `unsupported_element`.

In prose, spaces at the edges of bold, italic and strikethrough text go
outside the Markdown delimiters. A bold label followed by a space and
plain text becomes `**ObjectPathId:** The identifier`.
When leading spaces or tabs could start an indented code block or change
list indentation, the first one is written as `&#32;` or `&#9;`.

In binary Word text extraction, a manual line break becomes LF. A page,
section or column break becomes CR in whole-file and streaming text. Paragraphs,
runs, nodes and document views use LF for all three break characters.
In Markdown those page and column boundaries start new paragraphs. Within
a table cell all three break characters start a new line.

In an RTF hyperlink label, `\line` follows the selected style. Other cached
field results retain their paragraph separation in Soft. Hard distinguishes
`\line` from `\par`.

In PowerPoint XML slides, runs in the same paragraph
stay together across changes in font, language and style. Soft uses a line
feed between paragraphs and at an explicit `a:br` within a paragraph. Hard
marks explicit DrawingML breaks, including repeated breaks between the same
two runs.

Whole-file and presentation Markdown place PPTX tables between the surrounding
text blocks. The first row supplies the column headings. Merged cells use HTML
and line breaks within cells use `<br>`. If a table comes first, the slide
heading is just `# Slide N`. Detached slides retain the flattened text.

Binary PowerPoint manual breaks become LF in body text and a space in slide
headings. Hard writes a backslash followed by LF in the body and `<br>`
in headings. A binary PowerPoint
paragraph mark (CR) becomes a blank line in the body and a space in the title
in either style. For ODP, a whole-file
export reads each stored paragraph. A detached ODP slide supplies flattened
title, body and shape text, so hard mode treats embedded line feeds within
each of those strings as line breaks.

DOC, DOCX, RTF and ODT Markdown exports omit review comments, including their
authors and reference marks. Text selected by a comment stays in the output.

Inline content converts in place. DOC and DOCX hyperlinks become Markdown
links, footnotes and endnotes become `[^fn-N]` and `[^en-N]` references with
their definitions after the body, and pictures become images whose bytes are
a `data:` URI; a picture whose bytes cannot be read, or that would take
the export past 64 MiB of image data, becomes its alternative text as
`![alt]`. RTF hyperlinks, footnotes and endnotes convert the same way, and
other RTF fields show their results as plain text, in body paragraphs,
table cells and notes alike; a result that spans lines, such as a table of
contents, continues as new paragraphs. A field with a cached
result shows that result, not its instruction. A field without one shows
nothing, except a `MACROBUTTON` or `GOTOBUTTON` field, which shows its
button text, and a `SYMBOL` field, which shows its character; an `EQ` field
without a result, which Word draws from its instruction, returns
`unsupported_element`. An RTF `QUOTE` field also needs a cached result.
Markdown shows the saved text and returns `unsupported_element` if it is
missing. A DOCX tracked
insertion shows and a tracked deletion does not; a page or column break
starts a new paragraph. What Markdown cannot place, such as a DOCX text box,
an RTF note in a table cell or an RTF hyperlink whose text spans paragraphs,
returns `unsupported_element`; ODT
hyperlinks, notes and images still do.

DOCX Markdown renders Heading 7 through Heading 9 as level-six headings.
A numbering format of `none` keeps the paragraph style and suppresses the
number. Any remaining label text, such as `Note:`, appears as literal text
before the paragraph or above a fenced code block. If both the list and
its override omit a referenced level, Markdown and labeled text use a
decimal counter followed by a period. It starts at one unless overridden.
This fallback leaves the stored numbering definition unchanged.

DOCX lists that share a numbering definition continue the same counters.
A start override restarts its level on first use. When the next number
breaks the sequence, the marker switches between `.` and `)` so CommonMark
starts a new list at the right number. Nested items align with
the text of the nearest enclosing item, even when the source skips levels.
Markdown omits empty bullets. Their children nest under the previous
visible item at that level, if one exists. Empty ordered items keep
their numbers so that following items retain theirs.

Binary Word documents export list labels in body paragraphs and table cells.
A missing list override leaves the paragraph's existing numbering in effect.
A formatting override can define a level by itself. If neither the list nor
its override defines the level, it uses a decimal number and period. Reserved
levels 9 through 11 display as unnumbered body text. A directly numbered
Word 6.0/95 paragraph with no descriptor uses the first descriptor in its run,
or the same decimal default. `File::tolerance_report()` identifies repairs.
A label with an unsupported number format or language returns
`unsupported_element`.

XLS, XLSX, XLSB and ODS export each tab under its own heading. Hidden tabs
carry a `(hidden)` marker. A worksheet uses its first non-empty row as the
table header. Hidden rows and columns are included. Empty outer rows
and columns are trimmed. Empty cells inside the table retain their positions.
Merged cells use HTML with row and column spans. When merged ranges overlap,
the first in row and column order is kept and the cells of a later
overlapping range appear unmerged. Chart sheets, embedded charts and images
appear as placeholders. [Numbers](iwork.md) uses the worksheet name for
each table heading. Pages places tables and text boxes at their body
anchors. Keynote includes slide tables and text boxes. All three use saved
formula results when available and otherwise show the expression.

Excel displays numeric cells in en-US using their number formats and the
workbook’s date system. Formula cells show their stored result, an absent
cache is empty, and errors keep their spreadsheet spelling. ODS uses the
producer’s stored display text. When an XLSB worksheet offers only its cached
values, its table includes a marker for unavailable formats and merges. The Markdown export returns `limit_exceeded`
past four million table cells on one sheet or 64 MiB of UTF-8 output.
