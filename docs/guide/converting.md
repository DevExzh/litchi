# Converting within Office families

The `conversion` feature adds typed DOC/DOCX, XLS/XLSX/XLSB and PPT/PPTX
conversion. Conversion is a family operation, so the source and target must
belong to the same family.

```rust
#[cfg(feature = "conversion")]
fn main() -> litchi::Result<()> {
    let source = litchi::open("../../test-data/ooxml/docx/documentProperties.docx")?;
    let directory = tempfile::tempdir()?;
    let destination = directory.path().join("document.doc");
    let exported = source.export(&destination)?;
    assert_eq!(exported.target, litchi::FileFormat::Doc);
    Ok(())
}

#[cfg(not(feature = "conversion"))]
fn main() {}
```

`File::convert_to` returns converted document bytes and a fidelity report.
`File::export` publishes those bytes atomically to a destination whose extension
selects the target format and returns the fidelity report. `File::convert_to_with`
and `File::export_with` accept
`litchi::ConversionOptions`, including `ConversionOnLoss::Fail` and caller-selected input,
output, reopen and equation limits.

The default policy records constructs the target cannot preserve exactly.
Use `ConversionOnLoss::Fail` when a conversion must stop at the first degradation.
Unsupported family pairs, disabled conversion features, protected inputs and
resource-limit failures return typed errors before publication.

The CLI exposes the same operation with `litchi convert INPUT OUTPUT` and
`--fail-on-loss`.

## Fidelity findings

Conversion reports distinguish a retained value from a value that had to be
normalized for the target format. For XLSX → XLS, a note with an empty author
keeps its text and cell coordinates. BIFF requires a non-empty author, so the
writer uses one neutral space and records a degraded finding with
`litchi_convert::Reason::CommentAuthorNormalized`. Python exposes the same
finding through `ConversionReason.kind == ReasonKind.CommentAuthorNormalized`.
`ConversionOnLoss::Fail` (or Python's `OnLoss.Fail`) refuses this conversion;
the default policy records the finding and continues.

## XLSB worksheet print settings

Rust XLSB authoring accepts typed settings with
`litchi_xlsb::builder::Worksheet::set_page_setup`, using
`litchi_xlsb::PageSetup` and `litchi_xlsb::Margins`. The facade re-exports
these as `litchi::xlsb::{PageSetup, Margins}`. The typed settings cover paper
size, scale, portrait or landscape orientation, page margins, horizontal and
vertical centering, gridlines, headings, and fit-to-page width and height.
`fit_to_page` distinguishes disabled output from one-page or multi-page fit
counts. Worksheet headers, footers and manual page breaks remain outside this
typed surface.

DOC floating pictures now use the delayed OfficeArt BLIP placement expected by
native readers; inline pictures continue to use their existing embedded path.
Other drawing constructs remain subject to the conversion report and its
selected loss policy.
