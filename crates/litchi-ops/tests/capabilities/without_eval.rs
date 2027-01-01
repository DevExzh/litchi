//! The Excel capability snapshots include the optional calculation engine.

use litchi_core::FileFormat;
use serde_json::{Value, json};

pub(super) fn project(expected: &mut Value, format: FileFormat) {
    if !matches!(
        format,
        FileFormat::Xlsx | FileFormat::Xlsb | FileFormat::Xls
    ) {
        return;
    }
    expected["verbs"]["evaluate"] = json!({
        "supported": false,
        "code": "unsupported_capability",
        "followUp": "build litchi-ops with the `eval` feature",
        "reason": "formula evaluation needs the litchi-eval engine, which this build leaves out"
    });
    expected["verbs"]["refresh"] = json!({
        "supported": false,
        "code": "unsupported_capability",
        "followUp": "follow-up: field refresh for PPT, RTF and the ODF object formats",
        "reason": "this format has no field refresh adapter"
    });
}
