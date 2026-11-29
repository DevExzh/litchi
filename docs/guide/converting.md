# Converting between Office families

The `conversion` feature adds typed DOC/DOCX, XLS/XLSX/XLSB and PPT/PPTX
conversion. Conversion is a family operation, so the source and target must
belong to the same family.

```rust
#[cfg(feature = "conversion")]
fn main() -> litchi::Result<()> {
    let source = litchi::open("../../test-data/ooxml/docx/documentProperties.docx")?;
    let directory = std::env::temp_dir().join(format!("litchi-convert-{}", std::process::id()));
    std::fs::create_dir_all(&directory)?;
    let destination = directory.join("document.doc");
    let exported = source.export(&destination)?;
    assert_eq!(exported.target, litchi::FileFormat::Doc);
    std::fs::remove_dir_all(directory)?;
    Ok(())
}

#[cfg(not(feature = "conversion"))]
fn main() {}
```

`File::convert_to` returns converted bytes and a fidelity report. `File::export`
publishes the same report atomically to a destination whose extension selects
the target format. `File::convert_to_with` and `File::export_with` accept
`litchi::ConversionOptions`, including `ConversionOnLoss::Fail` and caller-selected input,
output, reopen and equation limits.

The default policy records constructs the target cannot preserve exactly.
Use `ConversionOnLoss::Fail` when a conversion must stop at the first degradation.
Unsupported family pairs, disabled conversion features, protected inputs and
resource-limit failures return typed errors before publication.

The CLI exposes the same operation with `litchi convert INPUT OUTPUT` and
`--fail-on-loss`.
