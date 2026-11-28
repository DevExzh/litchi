# Reading files

## Opening

`litchi::open(path)` reads a file and `litchi::open_bytes(bytes)` reads an
in-memory input. Both detect the format from the content in one pass; the
file name and extension play no part. Each returns a `File`: an enum with one
variant per enabled format (`File::Docx`, `File::Xls`, `File::Numbers`, ...),
plus `File::Locked` for an encrypted input and `File::Signed` for a signed
one (see [Security model](security.md)).

`litchi::open_with` and `litchi::open_bytes_with` take `OpenOptions` for
limits and policy; the common case needs none (see
[Errors and limits](errors-and-limits.md)).

```rust no_run
fn main() -> litchi::Result<()> {
    let file = litchi::open("report.docx")?;
    let same = litchi::open_bytes(std::fs::read("report.docx")?)?;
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

```rust no_run
fn main() -> litchi::Result<()> {
    let file = litchi::open("report.docx")?;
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

## Family views

Family reads go through the view of the file's family: `document()`,
`presentation()` or `workbook()`. A view refuses a file of another family
with the `unsupported_format` code, and `Error::detected` names the format it
found.

```rust no_run
fn main() -> litchi::Result<()> {
    let file = litchi::open("report.docx")?;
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

[Spreadsheets](spreadsheets.md), [Presentations](presentations.md) and
[Word-processing documents](word-documents.md) cover each view.

## Paths and queries

Every element of a file has a path, such as `/body/p[3]`, `/Sheet1/B2` or
`/slide[2]/shape[1]`. Positions in paths are one-based. `get` resolves a
path and fails with `path_not_found` when nothing is there; `find` returns
`None` instead. `query` takes a CSS-like selector and yields every match in
document order.

```rust no_run
fn main() -> litchi::Result<()> {
    let file = litchi::open("report.docx")?;

    let paragraph = file.get("/body/p[1]")?;
    assert_eq!(paragraph.kind(), "paragraph");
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

## Views

`view(mode)` renders the whole file as text in one of these modes;
`view_json(mode)` returns the same view as a serializable value.

| `Mode` | Output |
|---|---|
| `Text` | The text. |
| `Annotated` | The text with each element's path and kind. |
| `Outline` | The structure: sections, headings, sheets or slides. |
| `Stats` | Counts of elements. |

Litchi does not render documents. The `Html`, `Svg`, `Screenshot` and `Pdf`
modes exist so that requests for them fail with `unsupported_capability`.

```rust no_run
use litchi::view::Mode;

fn main() -> litchi::Result<()> {
    let file = litchi::open("report.docx")?;
    println!("{}", file.view(Mode::Outline)?);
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
    if let Some(paragraph) = caps.element("paragraph") {
        for property in paragraph.properties() {
            println!("{} (set: {})", property.name(), property.set());
        }
    }
    Ok(())
}
```

`Capabilities::of(format)` describes a format; `file.capabilities()` also
reflects the open handle's state, such as a locked or signed file.

## Format-specific handles

Each `File` variant carries the handle of its format, with reads that only
that format has:

```rust no_run
use litchi::File;

fn main() -> litchi::Result<()> {
    match litchi::open("deck.pptx")? {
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

With the `markdown` feature, documents and presentations convert to Markdown:

```rust no_run
use litchi::markdown::ToMarkdown;

fn main() -> litchi::Result<()> {
    let file = litchi::open("report.docx")?;
    println!("{}", file.to_markdown()?);
    Ok(())
}
```

A workbook refuses Markdown output with `unsupported_capability`.
