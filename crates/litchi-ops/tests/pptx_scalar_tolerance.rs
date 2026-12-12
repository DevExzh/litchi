//! Compatibility of scalar reads with producer files and malformed values.
//! Keep this matrix independent of keys added by the formatting writers.
#![cfg(feature = "pptx")]

use litchi_ops::{Code, OpenOptions, SourceMode, open_bytes_with, props};
use std::{io::Cursor, path::Path};

const SHAPE: &str = "/slide[1]/shape[1]";
const PICTURE: &str = "/slide[1]/picture[1]";
const PARA: &str = "/slide[1]/shape[1]/paragraph[1]";
const RUN: &str = "/slide[1]/shape[1]/paragraph[1]/run[1]";
const TABLE: &str = "/slide[1]/table[1]";
const CELL: &str = "/slide[1]/table[1]/tr[1]/tc[1]";
const CHART: &str = "/slide[4]/chart[1]";

fn rewritten(path: &str, old: &str, new: &str) -> Vec<u8> {
    let (src, part) = if path == CHART {
        (
            "microsoft-office/powerpoint/powerpoint-visual-objects.pptx",
            "/ppt/charts/chart1.xml",
        )
    } else if path == "/" {
        ("ooxml/pptx/shapes.pptx", "/ppt/presentation.xml")
    } else {
        ("ooxml/pptx/shapes.pptx", "/ppt/slides/slide1.xml")
    };
    let file = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(src);
    let bytes = std::fs::read(file).unwrap();
    let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let tag = package
        .get_part_mut(&litchi_opc::PackURI::new(part).unwrap())
        .unwrap();
    let xml = std::str::from_utf8(tag.blob()).unwrap();
    assert!(xml.contains(old), "{old}");
    tag.set_blob(xml.replacen(old, new, 1).into_bytes());
    let mut bytes = Vec::new();
    package.write_to(Cursor::new(&mut bytes)).unwrap();
    bytes
}

#[test]
fn malformed_optional_scalars_leave_unrelated_facts_and_edits_available() {
    for (path, old, new, known) in [
        (
            SHAPE,
            "<a:spAutoFit/>",
            r#"<a:normAutofit fontScale="garbage"/>"#,
            "name",
        ),
        (
            SHAPE,
            "<a:spAutoFit/>",
            r#"<a:normAutofit lnSpcReduction="garbage"/>"#,
            "name",
        ),
        (SHAPE, "</p:spPr>", r#"<a:ln w="bad"/></p:spPr>"#, "name"),
        (
            SHAPE,
            "<a:noFill/></p:spPr>",
            r#"<a:solidFill><a:srgbClr val="112233"><a:lumMod val="bad"/></a:srgbClr></a:solidFill></p:spPr>"#,
            "name",
        ),
        (
            PICTURE,
            "<a:stretch>",
            r#"<a:srcRect l="bad" t="12500"/><a:stretch>"#,
            "cropTop",
        ),
        (TABLE, r#"w="1574800""#, r#"w="garbage""#, "rows"),
        (
            TABLE,
            r#"h="609600""#,
            r#"h="999999999999999999999999999999""#,
            "cols",
        ),
        (
            CELL,
            "<a:tcPr/>",
            r#"<a:tcPr marL="2147483648" marR="25400"/>"#,
            "padding.right",
        ),
        (
            CELL,
            "<a:tcPr/>",
            r#"<a:tcPr marR="25400"><a:lnL w="bad"/></a:tcPr>"#,
            "padding.right",
        ),
        (
            CELL,
            "<a:tc>",
            r#"<a:tc gridSpan="bad" rowSpan="2">"#,
            "rowspan",
        ),
        (
            "/slide[1]",
            "</p:cSld>",
            r#"</p:cSld><p:transition advTm="bad" advClick="bad"><p:fade/></p:transition>"#,
            "transition",
        ),
    ] {
        let bytes = rewritten(path, old, new);
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let open = |v| open_bytes_with(v, &OpenOptions::new().source_mode(mode)).unwrap();
            let file = open(bytes.clone());
            let read = |file: &litchi_ops::File| {
                let node = file.get(path).unwrap();
                node.view()
                    .format()
                    .unwrap_or_else(|e| panic!("{new}: {e}"))
                    .find(|p| p.key() == known)
                    .unwrap_or_else(|| panic!("lost {known} with {new}"))
                    .to_string()
            };
            let saved = read(&file);
            let edit = file.set(SHAPE, props! {litchi_ops::Key::wire("bold")=>"true"});
            // Both owners can read this transition. Source-backed
            // publication additionally validates the original transition.
            if path == "/slide[1]" && matches!(mode, SourceMode::Auto) {
                assert_eq!(edit.unwrap_err().code(), Code::CorruptFile);
                assert!(file.to_bytes().unwrap() == bytes);
                continue;
            }
            let edited = edit.unwrap_or_else(|e| panic!("editing with {new}: {e}"));
            assert_eq!(read(&open(edited.to_bytes().unwrap())), saved);
        }
    }
}

#[test]
fn optional_text_scalars_do_not_mask_siblings() {
    for (path, old, new, key) in [
        (RUN, r#"lang="en-US""#, r#"lang="en-US" sz="bad""#, "size"),
        (RUN, r#"lang="en-US""#, r#"lang="en-US" b="maybe""#, "bold"),
        (
            RUN,
            r#"lang="en-US""#,
            r#"lang="en-US" baseline="1e2%""#,
            "baseline",
        ),
        (
            RUN,
            r#"lang="en-US""#,
            r#"lang="en-US" cap="invalid""#,
            "cap",
        ),
        (
            PARA,
            "<a:p><a:r>",
            r#"<a:p><a:pPr lvl="bad"/><a:r>"#,
            "level",
        ),
        (
            PARA,
            "<a:p><a:r>",
            r#"<a:p><a:pPr><a:spcBef><a:spcPct val="bad"/></a:spcBef></a:pPr><a:r>"#,
            "spaceBefore",
        ),
    ] {
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let file = open_bytes_with(
                rewritten(path, old, new),
                &OpenOptions::new().source_mode(mode),
            )
            .unwrap();
            let node = file.get(path).unwrap();
            assert!(
                !node.view().format().unwrap().any(|p| p.key() == key),
                "{new}"
            );
            assert!(
                node.view()
                    .format()
                    .unwrap()
                    .any(|p| p.key() == "lang" && p.to_string() == "en-US")
            );
        }
    }
}

#[test]
fn malformed_strict_scalars_keep_their_error_class() {
    for (path, old, new, expected) in [
        (SHAPE, r#"x="914400""#, r#"x="bad""#, Code::CorruptFile),
        (SHAPE, r#"cx="2286000""#, r#"cx="1in""#, Code::CorruptFile),
        (
            SHAPE,
            r#"id="4" name"#,
            r#"id="bad" name"#,
            Code::CorruptFile,
        ),
        ("/", r#"cx="9144000""#, r#"cx="bad""#, Code::CorruptFile),
        (
            CHART,
            r#"<c:idx val="0""#,
            r#"<c:idx val="bad""#,
            Code::CorruptFile,
        ),
        (
            CHART,
            r#"<c:lblOffset val="100""#,
            r#"<c:lblOffset val="bad""#,
            Code::CorruptFile,
        ),
        (
            CHART,
            r#"<c:gapWidth val="219""#,
            r#"<c:gapWidth val="10.2%""#,
            Code::CorruptFile,
        ),
    ] {
        let bytes = rewritten(path, old, new);
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let result = open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                .and_then(|file| {
                    let node = file.get(path)?;
                    Ok(node.view().format()?.count())
                });
            assert_eq!(result.unwrap_err().code(), expected, "{new}");
        }
    }
}
