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
format. Use [`File::export`](converting.md) for a family conversion. An Apple
iWork package opened from a directory is written back as a directory.

```rust
use std::path::Path;

use litchi::common::Durability;
use litchi::{Overwrite, SaveOptions, SaveTo, props};

fn main() -> litchi::Result<()> {
    let directory = std::env::temp_dir().join(format!("litchi-guide-{}", std::process::id()));
    std::fs::create_dir_all(&directory)?;
    let copy = directory.join("report.docx");

    let file = litchi::open("../../test-data/ooxml/docx/documentProperties.docx")?;
    file.save_as(&copy)?; // the origin stays the fixture

    let file = litchi::open(&copy)?;
    let file = file.set("/body/p[1]", props! { litchi::keys::TEXT => "Revised" })?;
    file.save()?; // back to the copy it was opened from

    // Refuse to replace an existing file, and skip the directory sync.
    let options = SaveOptions::new()
        .overwrite(Overwrite::Refuse)
        .durability(Durability::FileOnly);
    let refused = file.save_with(SaveTo::Path(Path::new(&copy)), &options).unwrap_err();
    assert_eq!(refused.code(), litchi::Code::FileExists);

    let bytes = file.to_bytes()?;
    assert!(!bytes.is_empty());
    std::fs::remove_dir_all(&directory)?;
    Ok(())
}
```

`save()` on a file that was opened from bytes, or created in memory, fails
with `file_required`; use `save_as` or `to_bytes` instead. A source-backed
file that changed on disk after it was opened fails with `io_error` rather
than mixing old and new content.

For an edited XLSX snapshot that needs more than the default per-part XML
attribute audit ceiling, use `SaveOptions::xlsx_xml_attribute_limit` with a trusted, ordinary
workbook. The default is unchanged; the option only affects authored XLSX
publication and is not used to bypass signed or encrypted publication rules.
An XLSX save or `to_bytes` past the default fails with `limit_exceeded` and a
suggestion that names the option.

## Creating

`litchi::create(format)` starts a new, empty file in any of the 21 formats,
when that format's cargo feature is enabled (otherwise it fails with
`unsupported_format` and names the feature). `litchi::create_with` takes `CreateOptions`: a
template `Flavor`, the OOXML `Conformance` class, and initial metadata. A
format that cannot honor an option refuses it rather than ignoring it.

```rust
use litchi::{FileFormat, props};

fn main() -> litchi::Result<()> {
    let book = litchi::create(FileFormat::Xlsx)?;
    let book = book.set("/Sheet1/A1", props! { litchi::keys::cell::VALUE => 42 })?;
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
