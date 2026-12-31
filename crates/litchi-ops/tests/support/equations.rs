//! Differences from the complete Office capability tables without the
//! optional equation editors. Keep unrelated keys and flags under test.
use litchi_core::FileFormat::{self, Doc, Docx, Ppt, Pptx, Rtf, Xls, Xlsx};

pub(super) fn project(expected: &mut serde_json::Value, format: FileFormat) {
    if !matches!(format, Doc | Docx | Ppt | Pptx | Rtf | Xls | Xlsx) {
        return;
    }
    let equation = expected["elements"]
        .as_array_mut()
        .unwrap()
        .iter_mut()
        .find(|element| element["element"] == "equation")
        .unwrap();
    if format == Rtf {
        if !cfg!(feature = "markdown-equations") {
            equation["properties"]
                .as_object_mut()
                .unwrap()
                .remove("latex");
        }
        return;
    }
    let native = format == Pptx && cfg!(feature = "pptx-math");
    let word = format == Docx;
    let latex = native || word && cfg!(feature = "markdown-equations");
    let operations = &mut equation["operations"];
    operations["add"] = (word || native).into();
    operations["set"] = (word || format == Pptx).into();
    operations["remove"] = (word || native || matches!(format, Doc | Xls)).into();
    for (name, prop) in equation["properties"].as_object_mut().unwrap() {
        let access = match name.as_str() {
            "latex" => {
                if !latex {
                    prop.as_object_mut().unwrap().remove("aliases");
                }
                let doc = format == Doc
                    && cfg!(any(feature = "conversion", feature = "markdown-equations"));
                (native || doc, latex, latex)
            },
            "formula" => (false, latex, latex),
            "omml" => (
                matches!(format, Docx | Xlsx | Pptx),
                word || native,
                word || native,
            ),
            "mtef" | "error" => (matches!(format, Xls | Ppt), false, false),
            "progId" => (format != Xlsx, false, false),
            "x" | "y" | "width" | "height" => (true, native, format == Pptx),
            "anchor" => (true, false, false),
            "size" => (false, native, false),
            _ => continue,
        };
        prop["get"] = access.0.into();
        prop["add"] = access.1.into();
        prop["set"] = access.2.into();
    }
}
