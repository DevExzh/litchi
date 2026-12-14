//! Defined-name edits across worksheet, drawing and pivot parts.
#![cfg(feature = "xlsx")]

use litchi_ops::{Code, File, Key, OpenOptions, SourceMode, props};

fn exercise(input: &[u8], check: impl Fn(&File)) {
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file =
            litchi_ops::open_bytes_with(input.to_vec(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        let before = file.to_bytes().unwrap();
        check(&file);
        assert_eq!(file.to_bytes().unwrap(), before);
    }
}

fn referenced(file: &File) {
    assert_eq!(
        file.remove("/namedrange[1]").unwrap_err().code(),
        Code::InvalidArgument
    );
    assert_eq!(
        file.set("/namedrange[1]", props! {Key::wire("name") => "Changed"})
            .unwrap_err()
            .code(),
        Code::InvalidArgument
    );
}

#[test]
fn chart_user_shape_text_link_retains_its_binding() {
    exercise(
        include_bytes!("../../../test-data/ooxml/defined-names/chart-usershape.xlsx"),
        referenced,
    );
}

#[test]
fn consolidation_source_retains_its_binding() {
    exercise(
        include_bytes!("../../../test-data/ooxml/defined-names/consolidate.xlsx"),
        referenced,
    );
}

#[test]
fn local_names_cannot_capture_a_table_display_name() {
    exercise(
        include_bytes!("../../../test-data/ooxml/defined-names/pv-tablename.xlsx"),
        |file| {
            for name in ["Tabelle1", "TaBeLlE1"] {
                assert_eq!(
                    file.set("/namedrange[2]", props! {Key::wire("name") => name})
                        .unwrap_err()
                        .code(),
                    Code::InvalidArgument
                );
            }
            file.set("/namedrange[2]", props! {Key::wire("name") => "Fresh"})
                .unwrap();
        },
    );
}

#[test]
fn html_break_in_a_vml_note_does_not_block_an_unrelated_rename() {
    exercise(
        include_bytes!("../../../test-data/ooxml/defined-names/vml-br.xlsx"),
        |file| {
            let updated = file
                .set("/namedrange[2]", props! {Key::wire("name") => "Fresh"})
                .unwrap();
            let reopened = litchi_ops::open_bytes(updated.to_bytes().unwrap()).unwrap();
            let name = reopened
                .get("/namedrange[2]")
                .unwrap()
                .view()
                .format()
                .unwrap()
                .find(|item| item.key() == "name")
                .unwrap()
                .value()
                .to_string();
            assert_eq!(name, "Fresh");
        },
    );
}

fn patch(input: &[u8], part: &str, before: &str, after: &str) -> Vec<u8> {
    use litchi_opc::{OpcPackage, PackURI};
    let mut package = OpcPackage::from_bytes(input, Default::default()).unwrap();
    let uri = PackURI::new(part).unwrap();
    let xml = std::str::from_utf8(package.get_part(&uri).unwrap().blob()).unwrap();
    assert_eq!(xml.matches(before).count(), 1);
    let xml = xml.replace(before, after);
    package
        .replace_part_payloads(vec![(uri, xml.into_bytes())])
        .unwrap();
    let mut output = Vec::new();
    package.write_to(&mut output).unwrap();
    output
}

#[test]
fn vml_formula_after_a_break_is_checked_and_broken_markup_is_refused() {
    let input = include_bytes!("../../../test-data/ooxml/defined-names/vml-br.xlsx");
    let part = "/xl/drawings/vmlDrawing1.vml";
    let linked = patch(
        input,
        part,
        "</x:ClientData>",
        "<x:FmlaLink>Rate</x:FmlaLink></x:ClientData>",
    );
    exercise(&linked, referenced);
    for replacement in ["<b>", "<v:br>", "<span>"] {
        exercise(&patch(input, part, "<br>", replacement), |file| {
            let error = file.remove("/namedrange[2]").unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
        });
    }
}

#[test]
fn consolidation_uses_the_explicit_sheet_scope_even_for_non_formula_names() {
    let input = include_bytes!("../../../test-data/ooxml/defined-names/consolidate.xlsx");
    let input = patch(
        input,
        "/xl/workbook.xml",
        "name=\"Src\"",
        "name=\"Rate\" localSheetId=\"1\"",
    );
    let data = |tab| {
        patch(
            &input,
            "/xl/worksheets/sheet1.xml",
            "name=\"Src\"",
            &format!("name=\"Rate\" sheet=\"{tab}\""),
        )
    };
    exercise(&data("Other"), referenced);
    exercise(&data("Data"), |file| {
        file.remove("/namedrange[1]").unwrap();
    });
    exercise(&data("Missing"), |file| {
        assert_eq!(
            file.remove("/namedrange[1]").unwrap_err().code(),
            Code::UnsupportedCapability
        );
    });
}

#[test]
fn a_fallback_consolidation_still_depends_on_its_source_name() {
    let source = include_bytes!("../../../test-data/ooxml/defined-names/consolidate.xlsx");
    let part = "/xl/worksheets/sheet1.xml";
    for (prefix, uri) in [
        (
            "mc",
            "http://schemas.openxmlformats.org/markup-compatibility/2006",
        ),
        (
            "compat",
            "http://schemas.openxmlformats.org/markup-compatibility/200&#54;",
        ),
    ] {
        let start = format!(
            r#"<{prefix}:AlternateContent xmlns:{prefix}="{uri}" xmlns:future="urn:example:future"><{prefix}:Choice Requires="future"/><{prefix}:Fallback><dataConsolidate "#
        );
        let end = format!("</dataConsolidate></{prefix}:Fallback></{prefix}:AlternateContent>");
        let bytes = patch(
            &patch(source, part, "<dataConsolidate ", &start),
            part,
            "</dataConsolidate>",
            &end,
        );
        exercise(&bytes, |file| {
            for err in [
                file.set("/namedrange[1]", props! {Key::wire("name")=>"Renamed"})
                    .unwrap_err(),
                file.remove("/namedrange[1]").unwrap_err(),
            ] {
                assert!(
                    matches!(
                        err.code(),
                        Code::InvalidArgument | Code::UnsupportedCapability
                    ),
                    "{err}"
                );
            }
        });
    }
}
