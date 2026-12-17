# Apple iWork

With the `pages`, `keynote` and `numbers` features (or `iwork` for all
three), Pages, Keynote and Numbers files open through `litchi::open` as
`File::Pages`, `File::Keynote` and `File::Numbers`. Building these features
needs the `protoc` compiler; see [Cargo features](../features.md#system-requirements).

Both forms of an iWork file open the same way: the single-file package and
the package directory that the apps write. A package opened from a directory
is held in its single-file form, and `save()` writes it back as a directory.

```rust
use litchi::props;
use litchi::view::Mode;

fn main() -> litchi::Result<()> {
    let file = litchi::open("../../test-data/iwork/numbers/basic.numbers")?;
    println!("{}", file.view(Mode::Outline)?);

    let file = file.set("/sheet[1]/table[1]/B2", props! { litchi::keys::cell::VALUE => 42 })?;
    file.save_as(std::env::temp_dir().join("budget.numbers"))?;
    Ok(())
}
```

iWork files support `text()`, `metadata()`, paths, queries, views and the
write verbs like every other format; `capabilities()` lists the elements and
properties each of the three formats can edit.

## Family views

A Pages document reads through `document()`, a Keynote presentation through
`presentation()` and a Numbers workbook through `workbook()`.

- A Pages document's paragraphs come from its sections' body text.
  `/body/p[N]` addresses the same paragraphs. Each is one unstyled run.
  `elements()` lists the paragraphs, then the body tables. Use `File::text()`
  or Markdown to read the tables in place.
- A Keynote slide reports its title, name, text, speaker notes
  (`Slide::notes`) and whether it is skipped (`Slide::hidden`).
  Use `PresentationView::slide_texts()` for one string per slide, including
  tables in body order and speaker notes at the end of the slide.
- A Numbers sheet can hold several tables, and a worksheet is one table's
  grid. A sheet with one table is one worksheet named after the sheet; a
  sheet with several tables is one worksheet per table, named
  `"{sheet}: {table}"`; a sheet with no table is one empty worksheet. A name
  an earlier worksheet already took gets the first free ` (2)`, ` (3)`, ...
  suffix, so every name looks up one worksheet.

```rust
use litchi::sheet::{WorkbookTrait, Worksheet as _};

fn main() -> Result<(), Box<dyn std::error::Error + Send + Sync>> {
    let pages = litchi::open("../../test-data/iwork/pages/body-table-catalog-native.pages")?;
    let document = pages.document()?;
    println!("{} paragraphs, {} tables", document.paragraph_count()?, document.tables()?.len());

    let keynote = litchi::open("../../test-data/iwork/keynote/slide-table-read-native.key")?;
    let texts = keynote.presentation()?.slide_texts()?;
    assert!(texts[0].contains("Café 北京\t12.5\ttrue\t13.5"));
    for slide in keynote.presentation()?.slides()? {
        println!("{:?}: notes {:?}", slide.title()?, slide.notes());
    }

    let numbers = litchi::open("../../test-data/iwork/numbers/basic.numbers")?;
    let workbook = numbers.workbook()?;
    for name in workbook.worksheet_names()? {
        let sheet = WorkbookTrait::worksheet_by_name(&workbook, &name)?;
        println!("{name}: {} rows", sheet.row_count());
    }
    Ok(())
}
```

The unified API exposes no native object identifiers or Protocol Buffer
values. `OpenOptions::pages_options`, `keynote_options` and `numbers_options`
pass each format's source and semantic limits.

The `litchi::pages`, `litchi::keynote` and `litchi::numbers` modules are the
format crates, for format-specific reading and writing.

## Paragraph boundaries

Pages body text and Keynote text objects follow the paragraph starts in
iWork text storage. Each carriage return, line feed, vertical tab, form
feed or paragraph separator (U+2029) ends one paragraph. The line
separator (U+2028) stays inside the paragraph. For example, `A\r\nB`
has an empty second paragraph, even if an app's scripting interface
reports just two paragraphs.

Editing one paragraph preserves the surrounding separators. Supply a
single paragraph as its replacement. To enter multiple paragraphs in one
edit, set the enclosing text instead.

## Table text and formulas

Pages page-layout documents can keep a disabled text body in the file.
The unified API omits those sections, paragraphs and tables and refuses
edits to them. To inspect the stored sections directly, check
`litchi::pages::Package::body_is_enabled()` before interpreting
`Package::sections()` as flowing text.

`File::text()` and `File::text_to()` include populated cells from Pages body
tables and Keynote slide tables. Plain text separates values with tabs and
rows with line feeds. Use the table or worksheet view when the positions of
empty cells matter. In Pages, text boxes and shapes with their own text
appear at their body anchors. For edits, the native section text still
contains the original object markers.

Whole-file text and Markdown show a formula's saved result when available,
including a saved empty string. Otherwise they show the expression. You can
read a Pages or Keynote cell's expression separately with the read-only
`formula` property. Check that property before editing a Pages cell.
Setting `text` can replace a formula with literal text even when the new
text matches the displayed result.

An error marker can have no accompanying message. In that case, the text
identifies the failing expression, for example `ERROR: =(1/0)`. In a
Numbers worksheet the formula has a cached `CellValue::Error`. A formula
with no saved result has no cached value.

In Numbers, an unrelated division-by-zero error can remain in place when
you edit a scalar cell. The writer checks that the error still belongs to
the same formula and that the edit leaves it untouched. If an input changes
and the writer cannot refresh a dependent formula's saved result, the edit
is refused. A formula with no saved result can remain unevaluated when no
other affected formula needs its value.

Dates use `YYYY-MM-DD` with the time if the cell stores a nonzero time of
day. Durations use hours, minutes and seconds. These projections preserve
the time even when a custom date format hides it. The Numbers cell's
`value` property still gives seconds since 2001-01-01 for a date and elapsed
seconds for a duration.

Numbers cell selectors use the stored text. For a formula, `text` and
`formula` give the expression. For a date or duration, `text` gives the
seconds. This keeps edits targeted at the same cells when the display
changes. Use `cell[cachedValue=6]` to find formulas with a saved numeric
result of 6.

For Pages, Keynote and Numbers cells, an integer assigned to `value` must
survive conversion to binary64 and back to the decimal stored in the file.
The same rule applies to a Numbers `cachedValue`. A value that would round,
such as `9007199254740993`, returns `invalid_value`. Use a text cell for
long identifiers.

Litchi converts a Numbers decimal cell to the nearest binary64 value in
one rounding step. When setting `formula` through `File::set`, use a
decimal value that matches the stored number's shortest spelling
or its exact decimal expansion. For example, `=1.15`
and `=123456789012345.125` are accepted. The edit rejects
`=9007199254740993` because it would reopen as `=9007199254740992`.

```rust
use litchi::markdown::ToMarkdown;

fn main() -> litchi::Result<()> {
    let pages = litchi::open("../../test-data/iwork/pages/body-table-cells-native.pages")?;
    let total = pages.get("/body/tbl[1]/tr[4]/tc[2]")?;
    assert_eq!(total.view().text()?.as_deref(), Some("5.5"));
    assert_eq!(total.get(litchi::keys::FORMULA)?.as_deref(), Some("=SUM(B2:B3)"));
    assert!(pages.to_markdown()?.contains("| Total | 5.5 |"));

    let workbook = litchi::open("../../test-data/iwork/numbers/formula-events-native.numbers")?;
    let mut matches = workbook.query("cell[cachedValue=6]")?;
    assert_eq!(matches.next().unwrap()?.path().to_string(), "/sheet[1]/table[1]/C2");
    Ok(())
}
```

With the `markdown` feature, Pages tables appear between the surrounding
text. Pages footnotes and endnotes keep their references in the body, with
definitions at the end of the document. The labels are `[^fn-1]` for the
first footnote and `[^en-1]` for the first endnote. A custom mark appears
at the start of its definition.

Numbers uses one section per worksheet. Keynote includes on-slide
text boxes and tables in source order. Pages and Keynote tables keep
their outer rows and columns, including a completely blank grid.
Speaker notes remain available
through `Slide::notes` and in whole-file plain text. Merged cells use HTML
row and column spans.
