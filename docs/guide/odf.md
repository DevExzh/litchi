# OpenDocument

Each OpenDocument format has its own cargo feature (see
[Cargo features](../features.md#formats)); `odf` enables them all.

| Format | Opens as | Reads through |
|---|---|---|
| Text (`.odt`) | `File::Odt` | the document view |
| HTML template (`.oth`) | `File::Oth` | the document view |
| Master document (`.odm`) | `File::Odm` | the document view |
| Spreadsheet (`.ods`) | `File::Ods` | the workbook view |
| Presentation (`.odp`) | `File::Odp` | the presentation view |
| Drawing (`.odg`) | `File::Odg` | paths, queries and views |
| Chart (`.odc`) | `File::Odc` | paths, queries and views |
| Image (`.odi`) | `File::Odi` | paths, queries and views |
| Database (`.odb`) | `File::Odb` | paths, queries and views |
| Formula (`.odf`) | `File::Odf` | paths, queries and views |

Every OpenDocument format supports `text()`, `metadata()`, paths, queries,
views and the write verbs; `capabilities()` lists what each can edit. The flat
single-XML text and drawing forms (`.fodt`, `.fodg`) open as well and are
saved back in their flat form.

```rust no_run
use litchi::view::Mode;

fn main() -> litchi::Result<()> {
    let drawing = litchi::open("diagram.odg")?;
    println!("{}", drawing.view(Mode::Outline)?);
    for page in drawing.query("page")? {
        println!("{}", page?.path());
    }
    Ok(())
}
```

Packaged OpenDocument files also expose their members through the raw read
layer: `parts()` and `raw("/content")` (see [Raw package parts](raw-parts.md)).

The `litchi::odt`, `litchi::ods` and `litchi::odp` modules are the format
crates for text, spreadsheet and presentation documents.
