# Word-processing documents

DOC, DOCX, RTF, ODT, OTH and ODM files read through the document view. Pages
files are covered in [Apple iWork](iwork.md).

DOC covers Word 97 and later, and Word for Windows 2.0, Word for Macintosh
4/5, Word 6.0, Word 95 and Word for DOS read-only: their edits return
`unsupported_capability`, a save writes the original bytes unchanged, and
`File::export` converts them to DOCX.

## The document view

`document()` returns paragraphs, tables, or both in body order through
`elements()`; Pages documents read through it too (see
[Apple iWork](iwork.md)). Runs carry their direct formatting.

```rust
fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/ooxml/docx/table-alignment.docx")?;
    let document = file.document()?;

    for paragraph in document.paragraphs()? {
        for run in paragraph.runs()? {
            println!("{:?} bold={:?} italic={:?}", run.text()?, run.bold()?, run.italic()?);
        }
    }

    for table in document.tables()? {
        for row in table.rows()? {
            let cells: Vec<String> = row.cells()?.iter().map(|cell| cell.text()).collect::<Result<_, _>>()?;
            println!("{}", cells.join("\t"));
        }
    }
    Ok(())
}
```

## Paragraphs and runs by path

A paragraph is `/body/p[N]` and a run in it is `/body/p[N]/r[M]`, both
one-based. Tables are `/body/tbl[N]`.

```rust
use litchi::value::Length;
use litchi::{FileFormat, NewNode, props};

fn main() -> litchi::Result<()> {
    let file = litchi::create(FileFormat::Docx)?
        .add("/body", NewNode::new(litchi::ElementKind::Paragraph).prop(litchi::keys::TEXT, "Quarterly results"))?
        .file;
    let file = file.set("/body/p[1]/r[1]", props! { litchi::keys::run::BOLD => true, litchi::keys::run::SIZE => Length::from_points(14) })?;
    let run = file.get("/body/p[1]/r[1]")?;
    assert_eq!(run.kind(), litchi::ElementKind::Run);
    Ok(())
}
```

`capabilities()` lists the properties of paragraphs, runs, tables, cells,
sections, styles, comments, hyperlinks and the other elements each format
supports.

DOCX `shape` and `ole` queries enumerate the main body. To inspect a header
or footer, address its paragraph directly, for example
`/header[1]/p[1]/shape[1]` or `/footer[1]/p[1]/ole[1]`. A DOCX revision
exposes its integer `id`, `type`, `author` and `date` when present.

Set `action` to `accept` or `reject` on `/revision[N]` to review one
DOCX change, or on `/revision` to review the main story atomically.
Removing a paragraph mark joins adjacent paragraphs in the same story. The
join keeps the first paragraph's formatting if it retains any content. If the
first paragraph is fully removed, the following paragraph keeps its own formatting.
Accepting the deletion of a paragraph mark that carries a section break removes
that section. The joined text uses the following section's layout.
Review also handles row and cell insertions and deletions, vertical cell
merges, list revisions and saved formatting. Selecting either side of a
complete named inline move reviews the pair. A paragraph-mark move or an
ambiguous historical list definition returns `unsupported_capability` and
preserves the document. Review works while
Word's Track Changes setting is on. Ordinary untracked content writes are
refused while tracking is on. Document and write protection still apply to
review.

In DOC and DOCX, `/comments/comment[N]` exposes a read-only `anchoredTo`
path. A ranged comment points to the paragraph containing the range start.
A point comment points to the paragraph containing its reference. In DOC, a
position between body paragraphs or in a later story resolves to the nearest
preceding body paragraph, including a paragraph in a table cell. DOC-to-DOCX
conversion writes a repaired reference at the end of that paragraph and
reports an approximated comment attachment. A range that crosses out of the
main story becomes a point comment.

The DOC comment count includes every stored reference. A comment whose
annotation marker or final paragraph mark fails validation has no readable
node. Listing the children of `/comments` returns `corrupt_file` at the
first such error and yields no partial list. An indexed read of
`/comments/comment[N]` checks only that comment, so the other stored indices
remain usable.

Word 97 and later DOC readers discard an unreadable section table and record
`AuxiliaryTableDefect::Sections` under every leniency setting, including the
default `Strict`. Earlier Word formats retain the readable sections when an
individual section's properties are damaged.

## Formatting a binary Word document

On Word 97–2003 DOC files, `File::set` accepts a main-body run or an ordinary body paragraph. A paragraph assignment applies character formatting to the text of the whole paragraph.

```rust
fn main() -> litchi::Result<()> {
    use litchi::{Key, props};

    let file = litchi::open("../../test-data/ole/doc/HeaderFooterUnicode.doc")?;
    let edited = file.set("/body/p[1]/r[1]", props! {
        Key::wire("highlight") => "yellow",
        Key::wire("charSpacing") => "1.5pt",
        Key::wire("lang.latin") => "fr-FR",
    })?;
    assert_ne!(file.to_bytes()?, edited.to_bytes()?);
    Ok(())
}
```

Binary DOC section edits accept `pageStart` from 0 through 32766, or `off` to continue numbering.

DOCX-to-DOC conversion uses decimal page numbers when `w:pgNumType` omits `w:fmt`. Explicit formats or starts that cannot be represented produce a section finding. Strict conversion refuses these values before publishing the DOC.

LibreOffice can display the same stored page-number format differently when importing DOC and DOCX. For example, Litchi preserves `decimalZero` as DOC format code 22, but LibreOffice can display page seven as `07` in DOCX and `7` in DOC. Check the printed page numbers in the application that will render the document.

Character formatting on a regenerable field result or a mail-merge field instruction returns `unsupported_capability`. Ordinary hyperlink labels support direct formatting.

Character spacing accepts signed lengths in whole twips. A `font` assignment uses an exact font name from the document's font table. Proofing languages accept Windows locale names such as `fr-FR`. Use `lang.ea` for East Asian text and `lang.cs` for complex scripts. An ordinary paragraph's `outlineLvl` accepts 0 through 8 for the nine outline levels and 9 for body text. Built-in Heading 1 through Heading 9 styles determine their own levels.

A body table accepts `border.top`, `border.left`, `border.bottom`, `border.right`, `border.horizontal` and `border.vertical`. Set `border.all` to apply the same default to every side. An individual side takes precedence in the same assignment. For example, `double;12;356FAC;2` specifies a double line, a width of 12 eighths of a point, RGB colour 356FAC and spacing of 2 points. Use `nil` to clear a side. Individual cell borders can override these row defaults. Reading a side on the table returns its common value when all rows agree.

## Equations

With the `equation` feature, `litchi::equation` converts MathType, Equation
Editor and Office Math (OMML) equations to LaTeX:

```rust
fn main() -> Result<(), Box<dyn std::error::Error + Send + Sync>> {
    let latex = litchi::equation::omml_to_latex(
        "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>",
        &litchi::equation::Limits::DEFAULT,
    )?;
    println!("{latex}");
    Ok(())
}
```

## DOCX specifics

The `litchi::docx` module is the Word format crate, with its own builder and
error type:

```rust no_run
use litchi::docx::Builder;

fn main() -> Result<(), Box<dyn std::error::Error + Send + Sync>> {
    let mut builder = Builder::new()?;
    let document = builder.document()?;
    document.add_heading("My Document", 1)?;
    document.add_paragraph_with_text("Hello, World!");
    builder.build()?.save("output.docx")?;
    Ok(())
}
```
