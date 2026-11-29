# Raw package parts

The raw layer is an escape hatch for work the element paths do not cover. It
addresses package parts by part name (`/word/document.xml`) or by an alias
(`/document`, `/styles`, `/slide[2]`, `/Sheet1`, `/Sheet1/chart[1]`, ...;
for OpenDocument `/content`, `/styles`, `/meta`, `/settings`, `/manifest`).

| Method | Formats | Does |
|---|---|---|
| `parts()` | DOCX, XLSX, PPTX, XLSB, packaged OpenDocument | Lists the parts. |
| `raw(selector)` | DOCX, XLSX, PPTX, XLSB, packaged OpenDocument | Reads one part's bytes through a typed `PartSelector`. |
| `add_part(selector, part)` | DOCX, XLSX, PPTX, XLSB | Adds a part under a typed `PartSelector` with its content type and relationship. |
| `raw_set(part, xpath, action, xml)` | DOCX, XLSX, PPTX, XLSB | Edits the XML of one part at every element an XPath matches. |
| `validate()` | every format except iWork | Checks the package structure, read-only. |

Rust callers use `PartSelector::parse` for a part name or alias. `raw_wire` is
the explicit boundary for a caller that already has an external wire name.
Raw reads see what a save would write, edits included. Raw writes return a
new `File` like every other write. Every XML payload a write introduces must
be well-formed, must not contain a DTD, and must stay within the package's
size limits; bytes outside the edited elements are kept as they were.

```rust
use litchi::FileFormat;
use litchi::raw::{Action, NewPart, PartSelector, PartType};

fn main() -> litchi::Result<()> {
    let file = litchi::create(FileFormat::Docx)?;
    assert!(file.parts()?.iter().any(|part| part.name() == "/word/document.xml"));
    let document = PartSelector::parse("/document")?;
    assert!(file.raw(&document)?.text()?.contains("<w:body"));

    let edited = file.raw_set(
        "/document",
        "//w:body",
        Action::Prepend,
        Some("<w:p><w:r><w:t>Hello</w:t></w:r></w:p>"),
    )?;
    assert_eq!(edited.matched, 1);
    assert!(edited.file.validate()?.is_valid());

    let added = edited.file.add_part(&document, NewPart::of_type(PartType::Header))?;
    assert_eq!(added.part, "/word/header1.xml");
    Ok(())
}
```

`raw_set` takes a location path: `/` and `//` steps of prefixed names or `*`,
each with optional `[n]`, `[last()]` and `[@attr='value']` predicates. The
actions are `Append`, `Prepend`, `InsertBefore`, `InsertAfter`, `Replace`,
`Remove` and `SetAttr` (with `name=value` as the fragment).

`NewPart::of_type` creates OfficeCLI's typed parts: `chart` (DOCX, XLSX,
PPTX), and `header` or `footer` (DOCX). `NewPart::new` adds any part from its
content type, relationship type and payload; give it a name with
`NewPart::named`.
