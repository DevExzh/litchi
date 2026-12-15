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
        let rule = r#"<dataConsolidate function="sum" link="0"><dataRefs count="1"><dataRef name="Src"/></dataRefs></dataConsolidate>"#;
        let wrapper = format!(
            r#"<{prefix}:AlternateContent xmlns:{prefix}="{uri}" xmlns:future="urn:example:future"><{prefix}:Choice Requires="future"/><{prefix}:Fallback>{rule}</{prefix}:Fallback></{prefix}:AlternateContent>"#
        );
        let bytes = patch(source, part, rule, &wrapper);
        exercise(&bytes, |file| {
            let changed = file
                .set("/namedrange[2]", props! {Key::wire("name")=>"Fresh"})
                .unwrap();
            let reopened = litchi_ops::open_bytes(changed.to_bytes().unwrap()).unwrap();
            assert!(
                reopened
                    .get("/namedrange[2]")
                    .unwrap()
                    .view()
                    .format()
                    .unwrap()
                    .any(|p| p.key() == "name" && p.value().to_string() == "Fresh")
            );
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

#[test]
fn vml_relationship_aliases_keep_the_owning_sheets_name_scope() {
    use litchi_opc::{OpcPackage, PackURI};
    let input = patch(
        include_bytes!("../../../test-data/ooxml/defined-names/vml-br.xlsx"),
        "/xl/drawings/vmlDrawing1.vml",
        "</x:ClientData>",
        "<x:FmlaLink>Unused</x:FmlaLink></x:ClientData>",
    );
    let mut package = OpcPackage::from_bytes(&input, Default::default()).unwrap();
    package
        .get_part_mut(&PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap()
        .rels_mut()
        .retarget("rIdV", "../Drawings/./VMLDRAWING1.vml".to_owned())
        .unwrap();
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    exercise(&bytes, |file| {
        let error = file
            .set("/namedrange[2]", props! {Key::wire("name")=>"Fresh"})
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidArgument, "{error}");
    });
}

fn shared_drawing(with_note: bool, alias: bool) -> Vec<u8> {
    use litchi_opc::{OpcPackage, PackURI};
    use litchi_ops::NewNode;
    let mut file = litchi_ops::create(litchi_core::FileFormat::Xlsx)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("shape").prop(Key::wire("text"), "Label"),
        )
        .unwrap()
        .file;
    if with_note {
        file = file
            .add(
                "/Sheet1",
                NewNode::wire("comment")
                    .prop(Key::wire("ref"), "A1")
                    .prop(Key::wire("text"), "Keep"),
            )
            .unwrap()
            .file;
    }
    let file = file
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Tab"))
        .unwrap()
        .file;
    let mut package =
        OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let first = package
        .get_part(&PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap();
    let body = first.blob().to_vec();
    let links: Vec<_> = first.rels().iter().cloned().collect();
    let second = package
        .get_part_mut(&PackURI::new("/xl/worksheets/sheet2.xml").unwrap())
        .unwrap();
    second.set_blob(body);
    for link in links {
        let mut target = link.target_ref().to_owned();
        if alias {
            target = target
                .replace("drawing1.xml", "DRAWING1.xml")
                .replace("vmlDrawing1.vml", "VMLDRAWING1.vml");
        }
        second
            .rels_mut()
            .try_add_relationship(
                link.reltype().to_owned(),
                target,
                link.r_id().to_owned(),
                link.target_mode(),
            )
            .unwrap();
    }
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    patch(
        &bytes,
        "/xl/workbook.xml",
        "</sheets>",
        r#"</sheets><definedNames><definedName name="Foo">Sheet1!$A$1</definedName></definedNames>"#,
    )
}

#[test]
fn shared_drawings_do_not_block_unrelated_name_changes() {
    for (with_note, alias) in [(true, false), (false, false), (true, true)] {
        exercise(&shared_drawing(with_note, alias), |file| {
            let tx = file
                .edit(|e| e.set("/namedrange[1]", props! {Key::wire("name")=>"Bar"}))
                .unwrap();
            let read = litchi_ops::open_bytes(tx.file().to_bytes().unwrap()).unwrap();
            assert!(
                read.get("/namedrange[1]")
                    .unwrap()
                    .view()
                    .format()
                    .unwrap()
                    .any(|p| p.key() == "name" && p.value().to_string() == "Bar")
            );
            let repeat = read
                .set("/namedrange[1]", props! {Key::wire("name")=>"Bar"})
                .unwrap();
            assert_eq!(read.to_bytes().unwrap(), repeat.to_bytes().unwrap());
            assert_eq!(
                tx.patch()
                    .inverse()
                    .apply(tx.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        });
    }
}

#[test]
fn a_name_used_only_in_the_second_owners_scope_is_protected() {
    let local = patch(
        &shared_drawing(true, true),
        "/xl/workbook.xml",
        r#"name="Foo""#,
        r#"name="Foo" localSheetId="1""#,
    );
    let shape = patch(
        &local,
        "/xl/drawings/drawing1.xml",
        r#"textlink="""#,
        r#"textlink="Foo""#,
    );
    exercise(&shape, referenced);
    let vml = patch(
        &local,
        "/xl/drawings/vmlDrawing1.vml",
        "</x:ClientData>",
        "<x:FmlaLink>Foo</x:FmlaLink></x:ClientData>",
    );
    exercise(&vml, referenced);
}
