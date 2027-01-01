# Apple iWork

With the `pages`, `keynote` and `numbers` features (or `iwork` for all
three), Pages, Keynote and Numbers files open through `litchi::open` as
`File::Pages`, `File::Keynote` and `File::Numbers`. Building these features
from the repository needs the `protoc` compiler; the packages on crates.io do
not. See [Cargo features](../features.md#system-requirements).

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
    assert!(texts[0].contains("Café 北京\t12.5\tTRUE\t13.5"));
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

## Adding a Keynote table

Add a `table` to a slide with `rows` and `cols` or with `data`. The first
table uses a table style from the presentation theme. This also works
after you remove the last table. If the deck already contains a table,
new tables copy its styles and header settings.

## Moving and sizing Keynote objects

Use `set` on a slide's `table`, `chart`, `group`, `connector` (straight
line) or `video`. For example, setting `x=72pt`, `width=480pt` and
`rotation=15` on `/slide[1]/table[1]` moves its left edge, scales the
columns proportionally and rotates the table by 15 degrees. Setting
`height` scales the rows. The position (`x`, `y`) and size describe
the frame before rotation.

A group that contains objects can be moved and rotated. Resize it in
Keynote, because each object in it has its own size. A straight line
has no height: set `width` for its length and `rotation` for its direction.

Use `x` and `y` to move an `audio` control. It has no visible movie
frame to resize or rotate. Move an attached connection line by moving
its endpoints in Keynote. Unlock a locked object in Keynote first.

## Removing Keynote objects

Use `remove` with a slide path such as `/slide[1]/table[1]`,
`/slide[1]/shape[2]` or `/slide[1]/picture[1]`. Text boxes count as
shapes. Removing an object also removes its animation builds and their
steps. If another object still needs the target, remove that dependency
in Keynote first. Charts and groups cannot be removed through these paths.

Removing a title or body placeholder hides it on the slide. Use
`hidden=false` to show it again. Animations on other objects stay in
place. If a build targets the placeholder itself or the slide style
overrides visibility, change that setting in Keynote first.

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

In Pages, `Package::edit_section_text_style()` takes spans relative
to the selected section in UTF-16 code units. In `L🪴R` the plant
occupies `1..3`. Either endpoint at 2 splits the character and produces
`InvalidSpan`. Where several styles overlap, the last edit to each
property wins. Setting a new color keeps an earlier bold setting.

## Table text and formulas

Pages page-layout documents can keep a disabled text body in the file.
The unified API omits those sections, paragraphs and tables and refuses
edits to them. To inspect the stored sections directly, check
`litchi::pages::Package::body_is_enabled()` before interpreting
`Package::sections()` as flowing text.

Page-positioned text boxes, shapes with text and tables remain visible in
plain text and Markdown even when the body is disabled. They follow the
body in page order. A floating table has no `/body/tbl[N]` path. Use
`Package::page_drawables()` for the zero-based page number and contents
of each object, or `Package::page_text_blocks()` for text alone.

The Pages text view and `query("drawing")` include these objects in page
order. The path `/drawing[N]` counts them from one across all pages. The
read-only properties `page`, `type` and `text` give the one-based page,
the kind (`textbox`, `shape` or `table`) and the visible text. A table also
has `name`, `rows` and `columns`. An inline object stays with its body
anchor and has no page drawing path.

```rust
fn main() -> Result<(), Box<dyn std::error::Error + Send + Sync>> {
    let file = litchi::open("../../test-data/iwork/pages/floating-table.pages")?;
    let table = file.get("/drawing[2]")?;
    assert_eq!(
        table.view().text()?.as_deref(),
        Some("TINY_A1\tTINY_B1\nTINY_A2\tTINY_B2")
    );
    assert_eq!(file.query("drawing[type=table]")?.count(), 1);
    Ok(())
}
```

```rust
use litchi::pages::{Package, drawable::PageDrawable};

fn main() -> Result<(), Box<dyn std::error::Error + Send + Sync>> {
    let pages = Package::open("../../test-data/iwork/pages/floating-table.pages")?;
    let (page, object) = &pages.page_drawables()?[1];
    assert_eq!(page.get(), 0);
    let PageDrawable::Table { cells, .. } = object else {
        panic!("Expected a table");
    };
    assert_eq!(cells.table().name(), "TinyFloatingTable");
    assert_eq!(cells.table().cell_count(), 4);
    Ok(())
}
```

`File::text()` and `File::text_to()` include populated cells from Pages body
tables and Keynote slide tables. Plain text separates values with tabs and
rows with line feeds. Use the table or worksheet view when the positions of
empty cells matter. In Pages, text boxes and shapes with their own text
appear at their body anchors. For edits, the native section text still
contains the original object markers.

Add a Numbers table under `/sheet[1]` with `rowCount` and `columnCount`.
It copies the layout of the workbook's first table. If you remove every
table, the next one uses the first table style preset in the workbook
theme. The preset must identify the same styles in each saved version.

In Numbers, set `height` on `/sheet[1]/table[1]/row[2]` or `width` on
`/sheet[1]/table[1]/col[2]` to resize a row or column. Both take a positive
length. A bare number means points. For example, `width=144` and
`width=2in` set the same width. Set the property to JSON `null` to restore
the table default. `get` and `query` report only explicit overrides.

Within one Numbers table, use `move` to reposition a row or column and
`swap` to exchange two rows or two columns. For example,
`litchi move book.numbers '/sheet[1]/table[1]/row[2]' --index 3`
puts the second row fourth. The path counts from one and the destination
index counts from zero. Values, formats, sizes and comments follow the
moved cells. Formulas follow their references and keep their saved
results. Only a formula that reads the moved cells in another order, or
depends on one that does, loses its result until recalculation. A merged range must stay rectangular with
its original top-left cell, and a formula range must stay contiguous.
Tables with active filters, categories, pivots, dependent charts or
unsupported calculation dependencies can block a move or swap.

Pages body tables and Keynote slide tables can be omitted from text
and Markdown when their cell lists share segments with another table
or have more than eight segment references in total. A missing table
in extracted text alone does not establish that the original is empty.

Whole-file text and Markdown show a formula's saved result when available,
including a saved empty string. Otherwise they show the expression. You can
read a Pages or Keynote cell's expression separately with the read-only
`formula` property. Setting `text` to the displayed result leaves the
formula and its saved result intact. To replace the formula explicitly,
set `value` with the intended scalar type. For example, a JSON string
`"5.5"` writes literal text and a JSON number `5.5` writes a number.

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

For example, changing the checkbox in `B2` can refresh the saved text of
`=IF(B2,"ready","wait")` without rewriting the formula. This works for
a condition referring to one cell in the same table and two literal
branches of the same kind (text, number or Boolean). The writer checks
the previous result before replacing it. Supply a Boolean for a checkbox.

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

Use `litchi::numbers::Package::table_cell_data_format()` to read the
display format or control of a stored cell. `DataFormat::Automatic`
means Numbers selects the display from the value. The cell can still
have one or more stored format keys.
For example, a formula returning text can keep an explicit Number key.
The reader treats the active text result as automatic. An explicitly
formatted date result reports its date format. Reading a calculated
result does not make it editable as a literal.

When a number replaces plain text, Numbers can keep an explicit
Text format for later use. In a table with a separate, unsegmented
modern format list and standard Text and Number entries, Litchi
selects the numeric key
and retains an explicit Text key. It creates the default Number entry
if needed. Clearing that decimal or replacing it with plain text
restores the retained Text setting. For shared, segmented or
nonstandard formats, a value edit alone leaves the format keys in place.

Use `litchi::numbers::Package::table_cell_control_format()` to read a
Numbers control and `Package::table_cell_pop_up_menu_format()` for its
menu. A menu can coexist with a saved decimal. Replacing or clearing
that control is refused to preserve the value. For a sparse table,
`CellNotFound` means the selected position has no stored cell. An existing
cell with no control returns `Ok(None)`.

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
