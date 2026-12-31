use super::*;
use litchi_ops::Key;

const SHAPE: &str = "/Sheet1/shape[1]";
const PICTURE: &str = "/Sheet1/picture[1]";

#[test]
fn formatting_survives_reopen_and_undo() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("shape")
                .prop(Key::wire("text"), "First\nSecond")
                .prop(Key::wire("fill"), "#123456")
                .prop(Key::wire("font.name"), "Liberation Sans")
                .prop(Key::wire("valign"), "ctr")
                .prop(Key::wire("font.bold"), true)
                .prop(Key::wire("align"), "centre")
                .prop(Key::wire("margin"), "1,2pt,3,4"),
        )
        .must()
        .file;
    let file = reopen(&file, false);
    let commit = file
        .edit(|tx| {
            tx.set(
                SHAPE,
                props! {
                    Key::wire("font.size") => "16pt",
                    Key::wire("color") => "#22BB44",
                    Key::wire("underline") => "dbl",
                    Key::wire("italic") => true,
                    Key::wire("shadow") => "#110033",
                },
            )
        })
        .must();
    let updated = reopen(commit.file(), true);
    assert_eq!(prop(&updated, SHAPE, "fill").as_deref(), Some("#123456"));
    for (key, expected) in [
        ("font", "Liberation Sans"),
        ("valign", "middle"),
        ("bold", "true"),
        ("italic", "true"),
        ("underline", "double"),
        ("align", "center"),
        ("color", "#22BB44"),
        ("margin", "1pt,2pt,3pt,4pt"),
        ("shadow", "#110033"),
    ] {
        let got = prop(&updated, SHAPE, key).unwrap();
        assert_eq!(got, expected, "{key}");
        assert_eq!(
            updated
                .set(SHAPE, props! {Key::wire(key)=>got})
                .must()
                .to_bytes()
                .must(),
            updated.to_bytes().must(),
            "{key}"
        );
    }
    assert!(part(&updated, "content.xml").contains("fo:font-size=\"16pt\""));
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .must()
            .to_bytes()
            .must(),
        file.to_bytes().must()
    );
    for props in [
        props! {Key::wire("font.bold")=>false,Key::wire("bold")=>true},
        props! {Key::wire("bold")=>true,Key::wire("font.bold")=>false},
    ] {
        assert!(updated.set(SHAPE, props).is_err());
    }
}

#[test]
fn pictures_and_shapes_share_one_style_publication() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("opacity"), "70%"),
        )
        .must()
        .file
        .add(
            "/Sheet1",
            NewNode::wire("shape").prop(Key::wire("text"), "Shape"),
        )
        .must()
        .file;
    let commit = file
        .edit(|tx| {
            tx.set(
                PICTURE,
                props! {Key::wire("opacity")=>"0.5",Key::wire("shadow")=>"true"},
            )?;
            tx.set(SHAPE, props! {Key::wire("bold")=>true})?;
            Ok(())
        })
        .must();
    assert_eq!(commit.diagnostics().commits(), 1);
    let updated = reopen(commit.file(), false);
    assert_eq!(prop(&updated, PICTURE, "opacity").as_deref(), Some("0.5"));
    assert_eq!(prop(&updated, SHAPE, "bold").as_deref(), Some("true"));
    let xml = part(&updated, "content.xml");
    assert!(xml.contains("draw:image-opacity=\"50%\""));
    assert!(xml.contains("draw:shadow=\"visible\""));
    assert_eq!(
        updated
            .dump()
            .must()
            .warnings()
            .iter()
            .filter(|e| e.to_string().contains("drawings"))
            .count(),
        1
    );
}

#[test]
fn shared_paragraph_and_span_styles_in_flat_sheets() {
    let styles = r#"<office:automatic-styles
        xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
        xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
        <style:style style:name="para" style:family="paragraph">
            <style:text-properties fo:font-weight="bold" style:font-weight-asian="bold"
                style:font-weight-complex="bold" fo:font-style="italic"
                style:font-style-asian="italic" style:font-style-complex="italic"/>
        </style:style>
        <style:style style:name="span" style:family="text">
            <style:text-properties fo:font-weight="normal"/>
        </style:style>
    </office:automatic-styles><office:body>"#;
    let xml = include_str!("../../../../test-data/odf/ods/sheet-shapes.fods")
        .replace("<office:body>", styles)
        .replace("<text:p>Quarterly totals", r#"<text:p text:style-name="para">Quarterly <text:span text:style-name="span">totals</text:span>"#)
        .replace("<text:p>Go", r#"<text:p text:style-name="para">Go"#);
    let path = "/Shapes/shape[1]";
    let file = litchi_ops::open_bytes(xml.as_bytes().to_vec()).must();
    assert_eq!(prop(&file, path, "bold"), None);
    let updated = file
        .set(
            path,
            props! {Key::wire("bold")=>true,Key::wire("italic")=>false},
        )
        .must();
    assert_eq!(prop(&updated, path, "bold").as_deref(), Some("true"));
    assert_eq!(prop(&updated, path, "italic").as_deref(), Some("false"));
    assert_eq!(
        prop(&updated, "/Shapes/shape[2]", "italic").as_deref(),
        Some("true")
    );
    let bytes = updated.to_bytes().must();
    assert!(
        std::str::from_utf8(&bytes)
            .unwrap()
            .contains(r#"<text:p text:style-name="para">Go</text:p>"#)
    );
    assert_eq!(
        updated
            .set(
                path,
                props! {Key::wire("italic")=>false,Key::wire("bold")=>true}
            )
            .must()
            .to_bytes()
            .must(),
        bytes
    );
}

#[test]
fn equal_follow_up_preserves_add_in_either_order() {
    for props in [
        props! { Key::wire("bold") => true, Key::wire("align") => "center" },
        props! { Key::wire("align") => "center", Key::wire("bold") => true },
    ] {
        let commit = workbook()
            .edit(|tx| {
                tx.add(
                    "/Sheet1",
                    NewNode::wire("shape")
                        .prop(Key::wire("text"), "One")
                        .prop(Key::wire("bold"), true)
                        .prop(Key::wire("align"), "center"),
                )?;
                tx.set(SHAPE, props)?;
                Ok(())
            })
            .must();
        assert_eq!(prop(commit.file(), SHAPE, "text").as_deref(), Some("One"));
        assert_eq!(prop(commit.file(), SHAPE, "bold").as_deref(), Some("true"));
        let updated = commit
            .file()
            .edit(|tx| {
                tx.set(SHAPE, props! {Key::wire("bold")=>false})?;
                tx.set(SHAPE, props! {Key::wire("bold")=>true})?;
                Ok(())
            })
            .must();
        assert_eq!(prop(updated.file(), SHAPE, "bold").as_deref(), Some("true"));
    }
}

#[test]
fn drawings_are_children_of_an_empty_sheet() {
    let empty = litchi_ops::create(FileFormat::Ods).must();
    for node in [
        NewNode::wire("shape").prop(Key::wire("text"), "Hello"),
        NewNode::wire("shape")
            .prop(Key::wire("text"), "Hello")
            .prop(Key::wire("bold"), true),
    ] {
        let added = empty.add("/Sheet1", node).must().file;
        assert_eq!(
            prop(&reopen(&added, false), SHAPE, "text").as_deref(),
            Some("Hello")
        );
        let xml = part(&added, "content.xml");
        assert!(xml.find("</table:shapes>").unwrap() < xml.find("</table:table>").unwrap());
    }
    let picture = empty
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("opacity"), "42%"),
        )
        .must()
        .file;
    assert_eq!(
        prop(&reopen(&picture, true), PICTURE, "opacity").as_deref(),
        Some("0.42")
    );
}

#[test]
fn dump_warns_once_per_sheet_with_drawings() {
    let xml = include_str!("../../../../test-data/odf/ods/sheet-shapes.fods").replace(
        "</office:spreadsheet>",
        r#"<table:table table:name="Empty"/>
            <table:table table:name="Other"><table:shapes><draw:rect/></table:shapes></table:table>
            </office:spreadsheet>"#,
    );
    let file = litchi_ops::open_bytes(xml.into_bytes()).must();
    let warnings: Vec<_> = file
        .dump()
        .must()
        .warnings()
        .iter()
        .map(ToString::to_string)
        .filter(|s| s.contains("drawings"))
        .collect();
    assert_eq!(warnings.len(), 2);
    assert!(warnings[0].contains("/sheet[1]"));
    assert!(warnings[1].contains("/sheet[3]"));
}

fn styled(properties: &str, shape: &str) -> File {
    with_sheet(properties, &format!("<table:shapes>{shape}</table:shapes>"))
}

fn with_sheet(properties: &str, contents: &str) -> File {
    let xml = format!(
        r#"<office:document office:version="1.3"
        office:mimetype="application/vnd.oasis.opendocument.spreadsheet"
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
        xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
        xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
        xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
        xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0">
        {properties}
        <office:body><office:spreadsheet><table:table table:name="Sheet1">
        {contents}
        <table:table-row><table:table-cell/></table:table-row>
        </table:table></office:spreadsheet></office:body></office:document>"#
    );
    litchi_ops::open_bytes(xml.into_bytes()).must()
}

#[test]
fn mixed_scripts_need_matching_size_weight_and_style() {
    let file = styled(
        r#"<office:automatic-styles>
        <style:style style:name="Mixed" style:family="paragraph">
        <style:text-properties fo:font-size="28pt" fo:font-weight="bold"
            style:font-weight-asian="normal" style:font-weight-complex="bold"
            fo:font-style="italic" style:font-style-asian="italic" style:font-style-complex="normal"/>
        </style:style></office:automatic-styles>"#,
        r#"<draw:rect><text:p text:style-name="Mixed">中文 Latin عربي</text:p></draw:rect>"#,
    );
    for key in ["size", "bold", "italic"] {
        assert_eq!(prop(&file, SHAPE, key), None, "{key}");
    }
    let props = props! { Key::wire("bold") => true, Key::wire("italic") => true, Key::wire("size") => "28pt" };
    let updated = file.set(SHAPE, props.clone()).must();
    let bytes = updated.to_bytes().must();
    let xml = std::str::from_utf8(&bytes).unwrap();
    for script in ["asian", "complex"] {
        for (key, value) in [("weight", "bold"), ("style", "italic"), ("size", "28pt")] {
            assert!(xml.contains(&format!("style:font-{key}-{script}=\"{value}\"")));
        }
    }
    assert_eq!(prop(&updated, SHAPE, "italic").as_deref(), Some("true"));
    assert_eq!(updated.set(SHAPE, props).must().to_bytes().must(), bytes);
}

#[test]
fn list_items_participate_in_the_whole_shape_value() {
    let file = styled(
        r#"<office:automatic-styles>
        <style:style style:name="Heading" style:family="paragraph">
        <style:text-properties fo:font-weight="bold"
            style:font-weight-asian="bold" style:font-weight-complex="bold"/>
        </style:style></office:automatic-styles>"#,
        r#"<draw:rect><text:p text:style-name="Heading">Head</text:p>
           <text:list><text:list-item><text:p>Item</text:p></text:list-item></text:list></draw:rect>"#,
    );
    assert_eq!(prop(&file, SHAPE, "bold"), None);
    let updated = file.set(SHAPE, props! {Key::wire("bold")=>true}).must();
    let bytes = updated.to_bytes().must();
    assert!(
        std::str::from_utf8(&bytes)
            .unwrap()
            .contains("<text:list-item><text:p text:style-name=")
    );
    assert_eq!(prop(&updated, SHAPE, "bold").as_deref(), Some("true"));
}

#[test]
fn missing_shadow_color_and_automatic_text_color_are_not_explicit_colors() {
    let file = styled(
        r##"<office:styles><style:style style:name="Parent" style:family="graphic">
            <style:graphic-properties draw:shadow-color="#ff0000"/></style:style></office:styles>
        <office:automatic-styles>
        <style:style style:name="G" style:family="graphic" style:parent-style-name="Parent">
            <style:graphic-properties draw:shadow="visible"/></style:style>
        <style:style style:name="P" style:family="paragraph">
            <style:text-properties fo:color="#ff0000" style:use-window-font-color="true"/>
        </style:style></office:automatic-styles>"##,
        r#"<draw:rect draw:style-name="G"><text:p text:style-name="P">Text</text:p></draw:rect>"#,
    );
    assert_eq!(prop(&file, SHAPE, "shadow"), None);
    assert_eq!(prop(&file, SHAPE, "color"), None);
    for props in [
        props! {Key::wire("color")=>"#FF0000",Key::wire("shadow")=>"#000000"},
        props! {Key::wire("shadow")=>"#000000",Key::wire("color")=>"#FF0000"},
    ] {
        let updated = file.set(SHAPE, props).must();
        assert_eq!(prop(&updated, SHAPE, "color").as_deref(), Some("#FF0000"));
        assert_eq!(prop(&updated, SHAPE, "shadow").as_deref(), Some("#000000"));
    }
}

#[test]
fn font_face_references_resolve_to_families() {
    let file = styled(
        r#"<office:font-face-decls>
        <style:font-face style:name="FaceA" svg:font-family="'Liberation Serif'"/>
        </office:font-face-decls>
        <office:automatic-styles><style:style style:name="P" style:family="paragraph">
        <style:text-properties style:font-name="FaceA" fo:font-family="Fallback"/>
        </style:style></office:automatic-styles>"#,
        r#"<draw:rect draw:text-style-name="P"><text:p>Text</text:p></draw:rect>"#,
    );
    let font = prop(&file, SHAPE, "font").unwrap();
    assert_eq!(font, "Liberation Serif");
    assert_eq!(
        file.set(SHAPE, props! {Key::wire("font")=>font})
            .must()
            .to_bytes()
            .must(),
        file.to_bytes().must()
    );
}

#[test]
fn replacing_and_removing_drawings_releases_only_unused_styles() {
    let mut file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("shape")
                .prop(Key::wire("text"), "One")
                .prop(Key::wire("fill"), "#112233")
                .prop(Key::wire("shadow"), "true")
                .prop(Key::wire("bold"), true),
        )
        .must()
        .file;
    for value in [false, true, false, true] {
        file = file
            .set(
                SHAPE,
                props! {Key::wire("bold")=>value,Key::wire("shadow")=>value.to_string()},
            )
            .must();
        let xml = part(&file, "content.xml");
        assert_eq!(xml.matches("style:name=\"Litchi_Drawing_").count(), 2);
        assert!(!xml.contains("Litchi_Shape_"));
        assert_eq!(prop(&file, SHAPE, "fill").as_deref(), Some("#112233"));
    }
    let removed = file.remove(SHAPE).must();
    assert!(!part(&removed, "content.xml").contains("Litchi_Drawing_"));

    let shared = styled(
        r#"<office:automatic-styles>
        <style:style style:name="Litchi_Drawing_1" style:family="paragraph">
        <style:paragraph-properties fo:text-align="end"/></style:style></office:automatic-styles>"#,
        r#"<draw:rect><text:p text:style-name="Litchi_Drawing_1">A</text:p></draw:rect>
           <draw:rect><text:p text:style-name='Litchi_Drawing_1'>B</text:p></draw:rect>"#,
    );
    let updated = shared
        .set(SHAPE, props! {Key::wire("align")=>"left"})
        .must();
    assert_eq!(
        prop(&updated, "/Sheet1/shape[2]", "align").as_deref(),
        Some("right")
    );
    let removed = updated.remove(SHAPE).must();
    assert_eq!(prop(&removed, SHAPE, "align").as_deref(), Some("right"));
}

#[test]
fn warn_applies_supported_assignments_with_unrepresentable_fonts_or_shadows() {
    use litchi_ops::batch::{Options, Unsupported};

    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("shape").prop(Key::wire("text"), "One"),
        )
        .must()
        .file;
    let options = Options::new().unsupported(Unsupported::Warn);
    for (key, value) in [
        ("font", "Arial, Helvetica"),
        ("shadow", "000000-4-45-3-40"),
        ("shadow", "accent1"),
    ] {
        for props in [
            props! {Key::wire("name")=>"New",Key::wire(key)=>value},
            props! {Key::wire(key)=>value,Key::wire("name")=>"New"},
        ] {
            let mut item = litchi_ops::BatchItem::new("set");
            item.path = Some(SHAPE.into());
            item.props = Some(litchi_ops::Props::from_props(props).must());
            assert_eq!(
                file.apply(&item).unwrap_err().code(),
                Code::UnsupportedProperty
            );
            let commit = file.apply_with(&item, &options).must();
            assert_eq!(commit.value().warnings.len(), 1);
            assert_eq!(commit.value().warnings[0].property_wire(), Some(key));
            assert_eq!(prop(commit.file(), SHAPE, "name").as_deref(), Some("New"));
        }
    }
    let invalid = file
        .set(SHAPE, props! {Key::wire("align")=>"distributed"})
        .unwrap_err();
    assert_eq!(invalid.code(), Code::InvalidValue);
    assert!(
        invalid
            .to_string()
            .contains("left, center, right or justify")
    );
}

#[test]
fn pictures_follow_frame_order_through_groups_links_and_cells() {
    let file = with_sheet(
        "",
        r#"<table:shapes><draw:g xmlns:xlink="http://www.w3.org/1999/xlink">
        <draw:a xlink:href="https://example.org/"><draw:g>
        <draw:frame draw:name="First" svg:x="1cm" svg:width="3cm">
        <draw:image xlink:href="Pictures/first.png"/><svg:desc>Badge</svg:desc>
        </draw:frame></draw:g></draw:a></draw:g>
        </table:shapes>
        <table:table-row><table:table-cell table:number-columns-repeated="3"/>
        <table:table-cell><draw:g><draw:frame draw:name="Second">
        <draw:image/></draw:frame></draw:g></table:table-cell></table:table-row>"#,
    );
    assert_eq!(file.query("picture").must().count(), 2);
    for (key, expected) in [
        ("name", "First"),
        ("alt", "Badge"),
        ("src", "Pictures/first.png"),
        ("hyperlink", "https://example.org/"),
        ("x", "360000emu"),
        ("width", "1080000emu"),
    ] {
        assert_eq!(
            prop(&file, PICTURE, key).as_deref(),
            Some(expected),
            "{key}"
        );
    }
    let second = "/Sheet1/picture[2]";
    assert_eq!(prop(&file, second, "name").as_deref(), Some("Second"));
    assert_eq!(prop(&file, second, "x").as_deref(), Some("3"));
    assert_eq!(
        prop(&file, second, "anchorMode").as_deref(),
        Some("oneCell")
    );
}

#[test]
fn pictures_report_package_paths_and_sizes() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("picture").prop(Key::wire("src"), PNG),
        )
        .must()
        .file;
    let src = prop(&file, PICTURE, "src").unwrap();
    assert!(src.starts_with("Pictures/"));
    assert_eq!(prop(&file, PICTURE, "fileSize").as_deref(), Some("70"));
}

#[test]
fn pictures_use_the_requested_cell_and_reuse_one_member() {
    let add = || NewNode::wire("picture").prop(Key::wire("src"), PNG);
    let file = workbook()
        .add("/Sheet1", add().prop(Key::wire("anchor"), "C3:E6"))
        .must()
        .file;
    for (key, value) in [
        ("x", "2"),
        ("y", "2"),
        ("width", "3"),
        ("height", "4"),
        ("anchorMode", "twoCell"),
    ] {
        assert_eq!(prop(&file, PICTURE, key).as_deref(), Some(value), "{key}");
    }
    let xml = part(&file, "content.xml");
    for attr in [
        r#"table:end-cell-address="Sheet1.F7""#,
        r#"table:end-x="0cm""#,
        r#"table:end-y="0cm""#,
    ] {
        assert!(xml.contains(attr), "{xml}");
    }
    let result = file
        .add(
            "/Sheet1",
            add()
                .prop(Key::wire("anchorMode"), "oneCell")
                .prop(Key::wire("x"), 1)
                .prop(Key::wire("y"), 1)
                .prop(Key::wire("width"), "3cm"),
        )
        .must();
    assert_eq!(result.path.to_string(), "/sheet[1]/picture[1]");
    let file = result.file;
    assert_eq!(prop(&file, PICTURE, "width").as_deref(), Some("1080000emu"));
    assert_eq!(
        prop(&file, PICTURE, "anchorMode").as_deref(),
        Some("oneCell")
    );
    let result = file
        .add("/Sheet1", add().prop(Key::wire("name"), "Page"))
        .must();
    assert_eq!(result.path.to_string(), "/sheet[1]/picture[1]");
    let file = reopen(&result.file, true);
    assert_eq!(prop(&file, PICTURE, "name").as_deref(), Some("Page"));
    assert_eq!(file.query("picture").must().count(), 3);
    assert_eq!(
        part(&file, "META-INF/manifest.xml")
            .matches("image/png")
            .count(),
        1
    );
    assert_eq!(
        prop(&file, PICTURE, "src"),
        prop(&file, "/Sheet1/picture[3]", "src")
    );
}

#[test]
fn pictures_store_clip_in_source_units_and_rotate_about_the_centre() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("rotation"), 30)
                .prop(Key::wire("crop"), "20,0,0,0")
                .prop(Key::wire("brightness"), "20%")
                .prop(Key::wire("contrast"), -10)
                .prop(Key::wire("x"), "2cm")
                .prop(Key::wire("y"), "3cm"),
        )
        .must()
        .file;
    let xml = part(&file, "content.xml");
    assert!(
        xml.contains("fo:clip=") && xml.contains("draw:transform="),
        "{xml}"
    );
    for (key, value) in [
        ("x", "720000emu"),
        ("y", "1080000emu"),
        ("rotation", "30"),
        ("brightness", "20"),
        ("contrast", "-10"),
        ("cropLeft", "20"),
    ] {
        assert_eq!(
            prop(&file, PICTURE, key).as_deref(),
            Some(value),
            "{key} {xml}"
        );
    }
}

#[test]
fn pictures_replace_only_one_reference_and_release_unused_images() {
    let picture = || NewNode::wire("picture").prop(Key::wire("src"), PNG);
    let file = workbook()
        .add("/Sheet1", picture())
        .must()
        .file
        .add("/Sheet1", picture())
        .must()
        .file;
    let gif = "data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==";
    let saved = file.to_bytes().must();
    let edit = file
        .edit(|tx| {
            tx.set(
                PICTURE,
                props! {Key::wire("image")=>gif,Key::wire("title")=>"new",Key::wire("alt")=>"logo"},
            )?;
            Ok(())
        })
        .must();
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .must()
            .to_bytes()
            .must(),
        saved
    );
    let result = edit.file();
    assert_eq!(
        prop(result, PICTURE, "contentType").as_deref(),
        Some("image/gif")
    );
    assert_eq!(prop(result, PICTURE, "title").as_deref(), Some("new"));
    assert_eq!(prop(result, PICTURE, "alt").as_deref(), Some("logo"));
    assert_eq!(
        prop(result, "/Sheet1/picture[2]", "contentType").as_deref(),
        Some("image/png")
    );
    let xml = part(result, "META-INF/manifest.xml");
    assert!(xml.contains("image/png") && xml.contains("image/gif"));
    let removed = result.remove("/Sheet1/picture[2]").must();
    assert!(!part(&removed, "META-INF/manifest.xml").contains("image/png"));
    let replaced = removed.set(PICTURE, props! {Key::wire("path")=>PNG}).must();
    assert!(!part(&replaced, "META-INF/manifest.xml").contains("image/gif"));
    assert_eq!(file.to_bytes().must(), saved);
}

#[test]
fn pictures_address_the_original_cell_and_batch_state() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("anchor"), "B3:D5")
                .prop(Key::wire("rotation"), 30)
                .prop(Key::wire("crop"), "20,0,0,0"),
        )
        .must()
        .file;
    let bytes = file.to_bytes().must();
    for name in [
        "x", "y", "width", "height", "src", "name", "rotation", "crop", "cropLeft",
    ] {
        let value = prop(&file, PICTURE, name).unwrap();
        let same = file.set(PICTURE, props! {Key::wire(name)=>value}).must();
        assert_eq!(same.to_bytes().must(), bytes, "{name}");
    }
    for changes in [
        props! {Key::wire("width")=>4,Key::wire("x")=>3},
        props! {Key::wire("x")=>3,Key::wire("width")=>4},
    ] {
        let moved = file.set(PICTURE, changes).must();
        assert_eq!(prop(&moved, PICTURE, "x").as_deref(), Some("3"));
        assert_eq!(prop(&moved, PICTURE, "width").as_deref(), Some("4"));
        assert_eq!(prop(&moved, PICTURE, "rotation").as_deref(), Some("30"));
    }
    let commit = file
        .edit(|tx| {
            for (angle, brightness) in [(60, 30), (30, -10)] {
                tx.set(
                    PICTURE,
                    props! {Key::wire("rotation")=>angle,Key::wire("brightness")=>brightness},
                )?;
            }
            Ok(())
        })
        .must();
    assert_eq!(
        prop(commit.file(), PICTURE, "rotation").as_deref(),
        Some("30")
    );
    assert_eq!(
        prop(commit.file(), PICTURE, "brightness").as_deref(),
        Some("-10")
    );
}

#[test]
fn picture_in_a_split_row_formats_only_the_inserted_frame() {
    let rows = r#"<table:table-row table:number-rows-repeated="3">
        <table:table-cell><draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" draw:name="Old"><draw:image/></draw:frame></table:table-cell>
        <table:table-cell table:number-columns-repeated="3"/></table:table-row>"#;
    let result = structure::input("", "", &rows.replace(">\n        <", "><"), "", "")
        .add(
            "/S",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("anchor"), "C2:D3")
                .prop(Key::wire("name"), "Added")
                .prop(Key::wire("opacity"), "70%"),
        )
        .must();
    let path = result.path.to_string();
    assert_eq!(prop(&result.file, &path, "name").as_deref(), Some("Added"));
    assert_eq!(prop(&result.file, &path, "opacity").as_deref(), Some("0.7"));
    assert_eq!(prop(&result.file, "/S/picture[1]", "opacity"), None);
}

#[test]
fn picture_warning_keeps_the_callers_spelling_and_applies_the_other_key() {
    use litchi_ops::batch::{Options, Unsupported};
    let row = r#"<table:table-row><table:table-cell><draw:g xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"><draw:frame draw:name="Old"><draw:image/></draw:frame></draw:g></table:table-cell></table:table-row>"#;
    let file = structure::input("", "", row, "", "");
    let path = "/S/picture[1]";
    let options = Options::new().unsupported(Unsupported::Warn);
    for (key, value) in [("X", "1"), ("Y", "2cm"), ("crop.l", "10"), ("Path", PNG)] {
        for props in [
            props! {Key::wire(key)=>value,Key::wire("name")=>"New"},
            props! {Key::wire("name")=>"New",Key::wire(key)=>value},
        ] {
            let mut item = litchi_ops::BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(litchi_ops::Props::from_props(props).must());
            let err = file.apply(&item).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty, "{key} {err}");
            let result = file.apply_with(&item, &options).must();
            assert_eq!(result.value().warnings[0].property_wire(), Some(key));
            assert_eq!(prop(result.file(), path, "name").as_deref(), Some("New"));
        }
    }
}

#[test]
fn picture_cell_and_far_edge_follow_sheet_and_line_edits() {
    use litchi_ops::Placement;
    let at = |n| Placement::Position(litchi_core::Position::new(n));
    let book = workbook()
        .set("/Sheet1/F6", props! {Key::wire("value")=>6})
        .must()
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("anchor"), "B2:C4"),
        )
        .must()
        .file;
    let check = |book: &File, x: &str, y: &str| {
        for (key, expected) in [("x", x), ("y", y), ("width", "2"), ("height", "3")] {
            assert_eq!(prop(book, PICTURE, key).as_deref(), Some(expected), "{key}");
        }
    };
    check(
        &book
            .add("/Sheet1", NewNode::wire("row").at(at(0)))
            .must()
            .file,
        "1",
        "2",
    );
    check(
        &book
            .add("/Sheet1", NewNode::wire("col").at(at(0)))
            .must()
            .file,
        "2",
        "1",
    );
    check(&book.remove("/Sheet1/row[1]").must(), "1", "0");
    check(&book.remove("/Sheet1/col[A]").must(), "0", "1");
    check(&book.move_to("/Sheet1/row[2]", at(3)).must(), "1", "3");
    check(&book.move_to("/Sheet1/col[B]", at(2)).must(), "2", "1");
    let taller = book
        .add("/Sheet1", NewNode::wire("row").at(at(2)))
        .must()
        .file;
    assert_eq!(prop(&taller, PICTURE, "height").as_deref(), Some("4"));
    assert!(part(&taller, "content.xml").contains("svg:height=\"2.116667cm\""));
    let wider = book
        .add("/Sheet1", NewNode::wire("col").at(at(2)))
        .must()
        .file;
    assert_eq!(prop(&wider, PICTURE, "width").as_deref(), Some("3"));
    let original = part(&book, "content.xml");
    let frame = original
        .split_once("<draw:frame ")
        .unwrap()
        .1
        .split_once("</draw:frame>")
        .unwrap()
        .0;
    assert!(
        frame.contains("table:end-cell-address")
            && frame.contains("svg:height")
            && frame.contains("svg:width")
    );
    for path in ["/Sheet1/row[2]", "/Sheet1/col[B]"] {
        let kept = book.remove(path).must();
        check(&kept, "1", "1");
        assert!(part(&kept, "content.xml").contains(frame));
        assert!(part(&kept, "META-INF/manifest.xml").contains("image/png"));
    }
    let mut copy = litchi_ops::BatchItem::new("add");
    copy.parent = Some("/".into());
    copy.from = Some("/Sheet1".into());
    copy.props = Some(litchi_ops::Props::from_props(props! {Key::wire("name")=>"Copy"}).must());
    let copied = book.apply(copy).must();
    let renamed = copied
        .file()
        .set("/Sheet1", props! {Key::wire("name")=>"New Name"})
        .must();
    let moved = renamed.move_to("/Copy", at(0)).must();
    let xml = part(&moved, "content.xml");
    assert!(
        xml.contains("Copy.D5") && xml.contains("New Name") && !xml.contains("Sheet1.D5"),
        "{xml}"
    );
    let kept = moved.remove("/Copy").must();
    assert_eq!(kept.query("picture").must().count(), 1);
    assert!(part(&kept, "META-INF/manifest.xml").contains("image/png"));
}

#[test]
fn shapes_share_the_picture_anchor_and_rotation() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("shape")
                .prop(Key::wire("anchor"), "C3:D4")
                .prop(Key::wire("rotate"), 30)
                .prop(Key::wire("text"), "Label"),
        )
        .must()
        .file;
    for (key, value) in [
        ("rotation", "30"),
        ("x", "2"),
        ("y", "2"),
        ("width", "2"),
        ("height", "2"),
    ] {
        assert_eq!(prop(&file, SHAPE, key).as_deref(), Some(value));
        assert_eq!(
            file.set(SHAPE, props! {Key::wire(key)=>value})
                .must()
                .to_bytes()
                .must(),
            file.to_bytes().must()
        );
    }
    let changed = file
        .set(SHAPE, props! {Key::wire("x")=>3,Key::wire("rot")=>90})
        .must();
    assert_eq!(prop(&changed, SHAPE, "rotation").as_deref(), Some("90"));
    assert_eq!(prop(&changed, SHAPE, "x").as_deref(), Some("3"));
    assert_eq!(prop(&changed, SHAPE, "text").as_deref(), Some("Label"));
}
