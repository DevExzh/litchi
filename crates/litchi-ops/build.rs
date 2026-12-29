//! Emits `cfg(odf_objects)` when an ODF object format feature is enabled,
//! and `cfg(iwork_adapter)` when an iWork format feature is enabled.
//!
//! `odf-objects` is the internal umbrella of the shared object-tree adapter
//! (`format::odf_tree`); every ODF object format turns it on. The adapter's
//! code needs at least one object format, so it is gated on this cfg rather
//! than on the umbrella feature, and `--features odf-objects` alone builds
//! the umbrella's dependencies only.
//!
//! `iwork-adapter` is the internal umbrella of the iWork adapter
//! (`format::iwork`) in the same way: its code is gated on
//! `cfg(iwork_adapter)`. The umbrella alone selects no format and therefore
//! exposes no iWork APIs until `pages`, `keynote` or `numbers` is enabled.
//!
//! `cfg(document_view)`, `cfg(presentation_view)` and `cfg(workbook_view)`
//! are set when a format of that family is enabled: they gate
//! `File::document`, `File::presentation` and `File::workbook` and the view
//! types they return, so every format `Family::of` places in a family is
//! served by that family's view.

const OBJECT_FORMATS: [&str; 5] = ["ODG", "ODC", "ODI", "ODB", "ODF_FORMULA"];
const IWORK_FORMATS: [&str; 3] = ["PAGES", "KEYNOTE", "NUMBERS"];
const DOCUMENT_FORMATS: [&str; 5] = ["DOC", "DOCX", "RTF", "ODT", "PAGES"];
const PRESENTATION_FORMATS: [&str; 4] = ["PPT", "PPTX", "ODP", "KEYNOTE"];
const WORKBOOK_FORMATS: [&str; 5] = ["XLS", "XLSX", "XLSB", "ODS", "NUMBERS"];

fn main() {
    println!("cargo::rerun-if-changed=build.rs");
    println!("cargo::rustc-check-cfg=cfg(encrypted_ooxml)");
    if std::env::var_os("CARGO_FEATURE_ENCRYPTION").is_some()
        && ["DOCX", "XLSX", "PPTX", "XLSB"]
            .iter()
            .any(|name| std::env::var_os(format!("CARGO_FEATURE_{name}")).is_some())
    {
        println!("cargo::rustc-cfg=encrypted_ooxml");
    }
    emit_if_any("odf_objects", &OBJECT_FORMATS);
    emit_if_any("iwork_adapter", &IWORK_FORMATS);
    emit_if_any("document_view", &DOCUMENT_FORMATS);
    emit_if_any("presentation_view", &PRESENTATION_FORMATS);
    emit_if_any("workbook_view", &WORKBOOK_FORMATS);
}

/// Declare `cfg(name)` and set it when one of `features` is enabled.
fn emit_if_any(name: &str, features: &[&str]) {
    println!("cargo::rustc-check-cfg=cfg({name})");
    let enabled = features
        .iter()
        .any(|feature| std::env::var_os(format!("CARGO_FEATURE_{feature}")).is_some());
    if enabled {
        println!("cargo::rustc-cfg={name}");
    }
}
