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

- A Pages document's paragraphs are the lines of its sections' body text,
  the same paragraphs `/body/p[N]` addresses; each is one unstyled run. Its
  tables are the body tables. `elements()` lists the paragraphs, then the
  tables, since the text does not place the tables.
- A Keynote slide reports its title, name, text, speaker notes
  (`Slide::notes`) and whether it is skipped (`Slide::hidden`).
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
