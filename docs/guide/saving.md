# Saving and creating files

## Saving

A snapshot is published in its own format:

| Method | Destination |
|---|---|
| `save()` | The path the file was opened from. |
| `save_as(path)` | Another path; the file's origin is unchanged. |
| `save_with(to, &options)` | Either, with explicit options. |
| `to_bytes()` | A `Vec<u8>` in memory. |
| `write_to(writer)` | Any `std::io::Write`. |

Saving to a path writes a temporary file next to the destination and renames
it over the destination, so a reader never sees a half-written file and a
failed save leaves the destination as it was. Saving never converts between
formats: `save_as` refuses a destination whose extension names another
format. An Apple iWork package opened from a directory is written back as a
directory.

```rust no_run
use std::path::Path;

use litchi::common::Durability;
use litchi::{Overwrite, SaveOptions, SaveTo, props};

fn main() -> litchi::Result<()> {
    let file = litchi::open("report.docx")?;
    let file = file.set("/body/p[1]", props! { "text" => "Revised" })?;

    file.save()?; // back to report.docx
    file.save_as("report-copy.docx")?;

    // Refuse to replace an existing file, and skip the directory sync.
    let options = SaveOptions::new()
        .overwrite(Overwrite::Refuse)
        .durability(Durability::FileOnly);
    file.save_with(SaveTo::Path(Path::new("report-new.docx")), &options)?;

    let bytes = file.to_bytes()?;
    assert!(!bytes.is_empty());
    Ok(())
}
```

`save()` on a file that was opened from bytes, or created in memory, fails
with `file_required`; use `save_as` or `to_bytes` instead. A source-backed
file that changed on disk after it was opened fails with `io_error` rather
than mixing old and new content.

## Creating

`litchi::create(format)` starts a new, empty file. DOC, DOCX, PPT, PPTX, XLS,
XLSX, XLSB, RTF, ODT, ODS and ODP can be created; other formats refuse with
`unsupported_capability`. `litchi::create_with` takes `CreateOptions`: a
template `Flavor`, the OOXML `Conformance` class, and initial metadata. A
format that cannot honor an option refuses it rather than ignoring it.

```rust
use litchi::{FileFormat, props};

fn main() -> litchi::Result<()> {
    let book = litchi::create(FileFormat::Xlsx)?;
    let book = book.set("/Sheet1/A1", props! { "value" => 42 })?;
    let bytes = book.to_bytes()?;

    let reopened = litchi::open_bytes(bytes)?;
    assert_eq!(reopened.format(), Some(FileFormat::Xlsx));
    Ok(())
}
```

## Encrypted and signed files

Encryption is never dropped silently. Saving an unlocked, encrypted OOXML
package with ordinary options fails with `document_protected`; supply a
password with `SaveOptions::reencrypt` (the `encryption` feature) to publish
it encrypted again. Editing a signed file requires removing its signature
first; see [Security model](security.md).
