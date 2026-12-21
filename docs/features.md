# Cargo features and requirements

The `litchi` crate enables no formats by default. Its two default features,
`odf-encryption` and `odf-sign`, apply only when you select OpenDocument
support. Use `default-features = false` to omit both and enable either
independently as needed.

```toml
[dependencies]
litchi = { version = "0", features = ["docx", "xlsx", "markdown"] }
```

## Formats

Each format feature makes `litchi::open` and `litchi::create` handle that
format. Format-specific modules are available for the leaves that expose a
public typed surface: `litchi::doc`, `litchi::docx`, `litchi::ppt`,
`litchi::pptx`, `litchi::xls`, `litchi::xlsx`, `litchi::xlsb`, `litchi::rtf`,
`litchi::odt`, `litchi::ods`, `litchi::odp`, `litchi::odg`, `litchi::odc`,
`litchi::odi`, `litchi::odb`, `litchi::odm`, `litchi::oth`, `litchi::pages`,
`litchi::keynote` and `litchi::numbers`. The `odf-formula` feature contributes
to the unified API and shared OpenDocument support; open it through
`litchi::open`.

| Feature | Format |
|---|---|
| `doc` | Word 97-2003 (`.doc`) |
| `docx` | Word 2007+ (`.docx`) |
| `ppt` | PowerPoint 97-2003 (`.ppt`) |
| `pptx` | PowerPoint 2007+ (`.pptx`) |
| `xls` | Excel 97-2003 (`.xls`) |
| `xlsx` | Excel 2007+ (`.xlsx`) |
| `xlsb` | Excel binary workbook (`.xlsb`) |
| `rtf` | Rich Text Format (`.rtf`) |
| `odt` | OpenDocument text (`.odt`) |
| `ods` | OpenDocument spreadsheet (`.ods`) |
| `odp` | OpenDocument presentation (`.odp`) |
| `oth` | OpenDocument HTML template (`.oth`); enables `odt` |
| `odm` | OpenDocument master document (`.odm`); enables `odt` |
| `odg` | OpenDocument drawing (`.odg`) |
| `odc` | OpenDocument chart (`.odc`) |
| `odi` | OpenDocument image (`.odi`) |
| `odb` | OpenDocument database (`.odb`) |
| `odf-formula` | OpenDocument formula (`.odf`) |
| `pages` | Apple Pages (`.pages`) |
| `keynote` | Apple Keynote (`.key`) |
| `numbers` | Apple Numbers (`.numbers`) |

## Capabilities

| Feature | What it adds |
|---|---|
| `conversion` | DOC/DOCX/ODT/RTF, XLS/XLSX/XLSB and PPT/PPTX conversion through typed family APIs. Add `ods` for Excel to ODS export. |
| `odf-sign` | OpenDocument signing and verification. Signature descriptors remain readable without this feature. |
| `odf-encryption` | Reading and writing password-encrypted OpenDocument packages. |
| `sign` | Digital signature support, including `odf-sign`. |
| `encryption` | Opening password-encrypted files (`Locked::unlock`), re-encrypting OOXML packages on save, and `odf-encryption`. |
| `vba-inspection` | Read-only inspection of VBA projects in DOCX, PPT, PPTX, XLSX and XLSB files. Macros are never run. |
| `equation` | MathType, Equation Editor and Office Math equations as LaTeX (`litchi::equation`). |
| `fonts` | Font embedding (`litchi::fonts`). |
| `font-subset` | Font subsetting; enables `fonts`. |
| `font-discovery` | System font lookup; enables `fonts`. Needs fontconfig (see below). |
| `automatic-fonts` | Discovery and subsetting together; enables `font-subset` and `font-discovery`. |
| `images` | EMF, WMF and PICT conversion to PNG, JPEG, WebP and SVG (`litchi::images`). |
| `eval` | Spreadsheet formula evaluation (`litchi::eval`, `File::evaluate`, `File::recalculate`). |
| `web-functions` | The `ENCODEURL`, `WEBSERVICE` and `FILTERXML` formula functions; enables `eval`. `WEBSERVICE` fetches only through a transport the caller supplies. |
| `markdown` | Markdown output for documents, presentations, and Excel, ODS and Numbers workbooks (`litchi::markdown::ToMarkdown`). |
| `yaml` | YAML output of document metadata (`litchi::MetadataYaml`). |
| `sheet-text` | Delimited (CSV, TSV, PRN), SYLK, DIF and fixed-width text workbooks; enables `sheet`. |

The OpenDocument crates, including `litchi-odf-common`, call their default
features `encryption` and `sign`. Without the matching feature, opening an
encrypted package, configuring encryption, signing or verifying returns
an `UnsupportedOperation` refusal. Standalone manifest inspection remains
available.

## Image codecs

`litchi-imgconv` enables BMP, GIF, JPEG, PNG, TIFF and WebP by default.
For other bitmap encoders such as AVIF, enable the `extra-formats` feature
on `litchi-imgconv`. This also applies to its re-export
`litchi::images::convert`. Metafile output formats stay the same.

## Shared building blocks

These are enabled by the formats that need them. Enable one directly only to
use its module on its own.

| Feature | Module |
|---|---|
| `cfb` | `litchi::cfb`: compound file (OLE2) containers |
| `ole` | `litchi::ole`: shared OLE vocabulary |
| `opc` | `litchi::opc`: OOXML package graph |
| `ooxml-common` | `litchi::ooxml_common`: shared OOXML vocabulary |
| `drawingml` | `litchi::drawing`: DrawingML shapes, charts and diagrams |
| `odf-common` | `litchi::odf_common`: shared OpenDocument vocabulary |
| `sheet` | `litchi::sheet`: spreadsheet traits and formula plumbing |

## Aggregates

| Feature | Enables |
|---|---|
| `legacy` | `doc`, `ppt`, `xls` |
| `ooxml` | `docx`, `pptx`, `xlsx`, `xlsb` |
| `odf` | `odt`, `ods`, `odp`, `oth`, `odm`, `odg`, `odc`, `odi`, `odb`, `odf-formula` |
| `iwork` | `pages`, `keynote`, `numbers` |
| `word` | `doc`, `docx`, `rtf`, `odt`, `pages` |
| `slides` | `ppt`, `pptx`, `odp`, `keynote` |
| `spreadsheets` | `xls`, `xlsx`, `xlsb`, `ods`, `numbers` |
| `office` | `legacy`, `ooxml`, `odf`, `rtf`, `iwork` |
| `all-formats` | `office` |
| `all` | every format and every capability above |

## System requirements

- **iWork formats** (`pages`, `keynote`, `numbers`, `iwork`) compile Protocol
  Buffer schemas at build time and need the `protoc` compiler:
  - Debian/Ubuntu: `protobuf-compiler`
  - macOS: `protobuf` (for example from Homebrew)
  - Windows: `protobuf` (for example from Winget)
- **Font discovery** (`font-discovery`, `automatic-fonts`) needs fontconfig.
  On Debian/Ubuntu install `pkg-config libfreetype6-dev libfontconfig1-dev`.
  The `fonts` and `font-subset` features alone do not.

## Toolchain

Litchi uses the Rust 2024 edition. The minimum supported Rust version is
1.95, and the repository pins its toolchain to Rust 1.95.0 in
`rust-toolchain.toml`.
