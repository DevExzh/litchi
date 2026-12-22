use super::{FileFormat, NewNode, fixture, open_bytes, prop, props, reopen, ruby_doc};

#[test]
fn common_style_edits_keep_automatic_overrides_and_family_identity() {
    use litchi_ops::Key;
    let automatic = r#"<office:automatic-styles><s:style s:name="A" s:family="paragraph" s:parent-style-name="Child"><s:text-properties f:font-style="normal"/></s:style></office:automatic-styles>"#;
    let source = format!(r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
    xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
    <office:styles><s:style s:name="Heading_20_1" s:display-name="Heading 1" s:family="paragraph"><s:text-properties f:font-weight='bold'/></s:style>
    <s:style s:name="Child" s:family="paragraph" s:parent-style-name="Heading_20_1"/>
    <s:style s:name="Child" s:family="text"/></office:styles>{automatic}
    <office:body><office:text><text:p text:style-name="A"><text:span text:style-name="Child">sample</text:span></text:p></office:text></office:body></office:document>"#).into_bytes();
    let file = open_bytes(source.clone()).unwrap();
    assert_eq!(
        prop(&file, "/styles/Heading 1", "id").as_deref(),
        Some("Heading_20_1")
    );
    let heading = "/styles/Heading_20_1";
    let same = file
        .set(heading, props! {Key::wire("bold") => true})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), source);
    let edit = file
        .edit(|tx| {
            tx.set(
                heading,
                props! {Key::wire("italic") => true, Key::wire("align") => "center", Key::wire("size") => "16pt"},
            )?;
            tx.set("/styles/character:Child", props! {Key::wire("italic") => true})?;
            Ok(())
        })
        .unwrap();
    let edited = reopen(edit.file());
    assert!(
        String::from_utf8(edited.to_bytes().unwrap())
            .unwrap()
            .contains(automatic)
    );
    assert_eq!(
        prop(&edited, "/body/p[1]", "align").as_deref(),
        Some("center")
    );
    assert_eq!(
        prop(&edited, "/body/p[1]", "italic").as_deref(),
        Some("false")
    );
    assert_eq!(
        prop(&edited, "/body/p[1]/r[1]", "italic").as_deref(),
        Some("true")
    );
    assert!(
        edited
            .set(heading, props! {Key::wire("basedOn") => "Child"})
            .is_err()
    );
    for path in [
        heading,
        "/styles/paragraph:Child",
        "/styles/character:Child",
    ] {
        assert!(edited.remove(path).is_err(), "{path}");
    }
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source
    );
}

#[test]
fn packaged_style_creation_references_and_removal() {
    use litchi_ops::Key;
    let file = litchi_ops::create(FileFormat::Odt).unwrap();
    let base = file
        .add(
            "/styles",
            NewNode::wire("style").prop(Key::wire("name"), "My Base"),
        )
        .unwrap();
    let new = base
        .file
        .add(
            "/styles",
            NewNode::wire("style")
                .prop(Key::wire("id"), "Child")
                .prop(Key::wire("basedOn"), "My Base")
                .prop(Key::wire("next"), "My Base")
                .prop(Key::wire("lineSpacing"), "1.5x")
                .prop(Key::wire("keepNext"), true)
                .prop(Key::wire("color"), "#123456")
                .prop(Key::wire("font.latin"), "Liberation Serif"),
        )
        .unwrap();
    let path = new.path.to_string();
    let unchanged = litchi_odf_common::package::raw_identical_members(
        &base.file.to_bytes().unwrap(),
        &new.file.to_bytes().unwrap(),
    )
    .unwrap();
    assert!(unchanged.contains("content.xml") && unchanged.contains("META-INF/manifest.xml"));
    let file = reopen(&new.file);
    assert_eq!(prop(&file, &path, "basedOn").as_deref(), Some("My_20_Base"));
    assert_eq!(prop(&file, &path, "keepNext").as_deref(), Some("true"));
    assert_eq!(prop(&file, &path, "lineSpacing").as_deref(), Some("150%"));
    assert!(file.remove("/styles/My_20_Base").is_err());
    assert!(
        file.set(
            &path,
            props! {Key::wire("name") => "Updated", Key::wire("qFormat") => true}
        )
        .is_err()
    );
    let file = file
        .set(&path, props! {Key::wire("name") => "Updated"})
        .unwrap();
    assert_eq!(
        prop(&file, "/styles/Updated", "id").as_deref(),
        Some("Child")
    );
    assert!(file.remove("/styles/Updated").unwrap().get(&path).is_err());
}

#[test]
fn character_style_sharing_a_paragraph_id_replays_as_run_formatting() {
    use litchi_ops::{BatchMode, Key};
    let file = ruby_doc(
        r#"<style:style style:name="Base" style:family="paragraph"/>"#,
        "",
        "text",
    );
    let added = file
        .add(
            "/styles",
            NewNode::wire("style")
                .prop(Key::wire("id"), "Base")
                .prop(Key::wire("name"), "My character")
                .prop(Key::wire("type"), "character")
                .prop(Key::wire("bold"), true),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/styles/character:Base");
    let file = reopen(&added.file);
    assert!(
        file.set(&added.path, props! {Key::wire("align")=>"center"})
            .is_err()
    );
    let path = "/body/p[1]/r[1]";
    let file = file
        .set(path, props! {Key::wire("style")=>"My character"})
        .unwrap();
    assert_eq!(prop(&file, path, "bold").as_deref(), Some("true"));
    let dump = file.dump().unwrap();
    let blank = litchi_ops::create(FileFormat::Odt).unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(prop(replay.file(), path, "bold").as_deref(), Some("true"));
}

#[test]
fn first_flat_style_add_preserves_the_original_body_and_undo() {
    use litchi_ops::Key;
    let source = fixture("odt/frame-content.fodt");
    let file = open_bytes(source.clone()).unwrap();
    let edit = file
        .edit(|tx| {
            tx.add(
                "/styles",
                NewNode::wire("style")
                    .prop(Key::wire("name"), "First")
                    .prop(Key::wire("align"), "center"),
            )?;
            Ok(())
        })
        .unwrap();
    let updated = reopen(edit.file());
    assert_eq!(
        prop(&updated, "/styles/First", "align").as_deref(),
        Some("center")
    );
    let xml = String::from_utf8(updated.to_bytes().unwrap()).unwrap();
    let before = String::from_utf8(source.clone()).unwrap();
    assert_eq!(
        xml.split_once("<office:body>").unwrap().1,
        before.split_once("<office:body>").unwrap().1
    );
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source
    );
}

#[test]
fn display_references_and_line_multiples_preserve_source_spelling() {
    use litchi_ops::Key;
    let file = ruby_doc(
        r#"<style:style style:name="Parent" style:family="paragraph" style:display-name="My Parent"/>
           <style:style style:name="Child" style:family="paragraph"
            style:parent-style-name='Parent' style:next-style-name='Parent'>
            <style:paragraph-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:line-height='115%'/>
           </style:style>"#,
        "",
        "text",
    );
    let unchanged = file
        .set(
            "/styles/Child",
            props! {
                Key::wire("basedOn")=>"My Parent",
                Key::wire("next")=>"My Parent",
                Key::wire("lineSpacing")=>"1.15x"
            },
        )
        .unwrap();
    assert_eq!(file.to_bytes().unwrap(), unchanged.to_bytes().unwrap());
}
