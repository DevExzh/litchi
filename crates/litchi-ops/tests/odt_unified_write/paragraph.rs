use super::{File, FileFormat, NewNode, open_bytes, prop, props, reopen};
use litchi_ops::{BatchMode, Key};

const P: &str = "/body/p[1]";
const STYLE: &str = "/styles/Frame";

fn flat() -> File {
    open_bytes(br##"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
    xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
    <office:styles><s:style s:name="Frame" s:family="paragraph"><s:paragraph-properties f:border="1pt solid #112233" f:padding="2pt" f:background-color="#ddeeff">
    <s:tab-stops><s:tab-stop s:position="1in"/></s:tab-stops></s:paragraph-properties></s:style>
    <s:style s:name="Blank" s:family="paragraph"/></office:styles>
    <office:automatic-styles><s:style s:name="A" s:family="paragraph" s:parent-style-name="Frame"><s:paragraph-properties f:padding="2pt"/></s:style></office:automatic-styles>
    <office:body><office:text><text:p text:style-name="A">First</text:p><text:p>Second</text:p></office:text></office:body></office:document>"##.to_vec()).unwrap()
}

#[test]
fn tab_stop_can_bind_its_own_style_prefix() {
    let source = String::from_utf8(flat().to_bytes().unwrap()).unwrap();
    let xml = source.replace(r#"<s:tab-stop s:position="1in"/>"#, r#"<q:tab-stop xmlns:q="urn:oasis:names:tc:opendocument:xmlns:style:1.0" q:position="1in"/>"#);
    let file = open_bytes(xml.into_bytes()).unwrap();
    assert_eq!(prop(&file, P, "tabs").as_deref(), Some("1440"));
    let edited = file.set(STYLE, props! {Key::wire("tabs")=>"720"}).unwrap();
    assert_eq!(prop(&edited, P, "tabs").as_deref(), Some("720"));
}

#[test]
fn flat_shorthands_inheritance_and_style_replacement() {
    let file = flat();
    let border = "single;8;112233;2";
    assert_eq!(prop(&file, P, "pbdr.top").as_deref(), Some(border));
    let same = file.set(P,props!{Key::wire("border.top")=>border, Key::wire("fill")=>"#DDEEFF",Key::wire("tabs")=>vec!["1440".to_owned()]}).unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    for props in [
        props! {Key::wire("style")=>"Blank", Key::wire("pbdr.top")=>border, Key::wire("shading")=>"#DDEEFF"},
        props! {Key::wire("shading.fill")=>"#DDEEFF", Key::wire("border.top")=>border,Key::wire("style")=>"Blank"},
    ] {
        let changed = reopen(&file.set(P, props).unwrap());
        assert_eq!(prop(&changed, P, "style").as_deref(), Some("Blank"));
        assert_eq!(prop(&changed, P, "border.top").as_deref(), Some(border));
        assert_eq!(prop(&changed, P, "shading").as_deref(), Some("#DDEEFF"));
        assert!(prop(&changed, P, "border.left").is_none());
    }
    let edited = file.set(STYLE,props!{Key::wire("border.top")=>"dotted;12;223344;7",Key::wire("tabs")=>"720:right:dot",Key::wire("contextualSpacing")=>true}).unwrap();
    let edited = reopen(&edited);
    assert_eq!(
        prop(&edited, STYLE, "border.top").as_deref(),
        Some("dotted;12;223344;7")
    );
    assert_eq!(
        prop(&edited, P, "border.top").as_deref(),
        Some("dotted;12;223344;2")
    );
    assert_eq!(prop(&edited, P, "border.right").as_deref(), Some(border));
    assert_eq!(
        prop(&edited, P, "contextualSpacing").as_deref(),
        Some("true")
    );
    assert!(prop(&edited, P, "tabs").unwrap().contains("720:right:dot"));
    let xml = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
    assert_eq!(xml.matches("<s:tab-stops").count(), 1);
}

#[test]
fn packaged_add_and_replay_and_conflicts() {
    let blank = litchi_ops::create(FileFormat::Odt).unwrap();
    let added = blank
        .add(
            "/body",
            NewNode::wire("p")
                .prop(Key::wire("text"), "Example")
                .prop(Key::wire("tabs"), "1440:right:dot,720:center")
                .prop(Key::wire("border.bottom"), "double;16;009900;3")
                .prop(Key::wire("padding.left"), "1.5pt")
                .prop(Key::wire("fill"), "#CCFFCC"),
        )
        .unwrap();
    let file = reopen(&added.file);
    let dump = file.dump().unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    for key in ["tabs", "border.bottom", "padding.left", "shading"] {
        let expected = prop(&file, P, key).unwrap();
        assert_eq!(prop(replay.file(), P, key).unwrap(), expected, "{key}");
    }
    for bad in [
        props! {Key::wire("pbdr.left")=>"none",Key::wire("border.left")=>"none"},
        props! {Key::wire("padding.top")=>"3pt",Key::wire("border.top")=>"single;8;123456;2"},
        props! {Key::wire("border.top")=>"single;8;123456;2",Key::wire("padding.top")=>"3pt"},
        props! {Key::wire("shading")=>"#CCFFCC",Key::wire("fill")=>"#112233"},
        props! {Key::wire("tabs")=>"720,720:right", Key::wire("padding.right")=>"1pt"},
        props! {Key::wire("tabs")=>"720",Key::wire("tabstops")=>"720"},
        props! {Key::wire("tabs")=>"720:bar",Key::wire("padding.right")=>"1pt"},
        props! {Key::wire("border.left")=>"single;8;123456;2;ignored",Key::wire("padding.right")=>"1pt"},
        props! {Key::wire("contextualSpacing")=>true,Key::wire("spaceAfterAuto")=>true},
    ] {
        assert!(file.set(P, bad).is_err());
    }
}

#[test]
fn equal_values_are_per_target_and_per_batch_item() {
    let file = flat();
    let all = file
        .set(
            litchi_ops::QueryArg::parse("/body/p").unwrap(),
            props! {Key::wire("padding.top")=>"2pt"},
        )
        .unwrap();
    assert_eq!(
        prop(&all, "/body/p[2]", "padding.top"),
        prop(&all, P, "padding.top")
    );
    let edit = file
        .edit(|tx| {
            tx.set(P, props! {Key::wire("padding.left")=>"4pt"})?;
            tx.set(P, props! {Key::wire("padding.left")=>"2pt"})?;
            Ok(())
        })
        .unwrap();
    assert_eq!(
        prop(edit.file(), P, "padding.left"),
        prop(&file, P, "padding.left")
    );
}

#[test]
fn packaged_layout_preserves_manifest_and_auxiliary_parts() {
    use std::io::{Cursor, Read};
    let before = super::fixture("corpus/writer-paragraph-styles.odt");
    let file = open_bytes(before.clone()).unwrap();
    let modified = file
        .set(
            "/body/p[2]",
            props! {Key::wire("border.right")=>"1pt single 224466", Key::wire("tabstops")=>"1440"},
        )
        .unwrap();
    let after = modified.to_bytes().unwrap();
    let mut old = zip::ZipArchive::new(Cursor::new(before)).unwrap();
    let mut new = zip::ZipArchive::new(Cursor::new(after)).unwrap();
    for i in 0..old.len() {
        let mut part = old.by_index(i).unwrap();
        let name = part.name().unwrap().into_owned();
        if part.is_dir() || name == "content.xml" {
            continue;
        }
        let mut a = Vec::new();
        let mut b = Vec::new();
        part.read_to_end(&mut a).unwrap();
        new.by_name(&name).unwrap().read_to_end(&mut b).unwrap();
        assert_eq!(a, b, "{name}");
    }
}

#[test]
fn first_flat_automatic_style_keeps_undo_and_missing_namespaces() {
    let source = super::unicode_document(false, "", "");
    let file = open_bytes(source.clone()).unwrap();
    let edit = file
        .edit(|tx| {
            tx.set(P, props! {Key::wire("border.bottom")=>"single;12;AABBCC;4"})?;
            tx.set("/body/p[2]", props! {Key::wire("contextualSpacing")=>true})?;
            Ok(())
        })
        .unwrap();
    let saved = reopen(edit.file());
    let xml = String::from_utf8(saved.to_bytes().unwrap()).unwrap();
    assert_eq!(xml.matches("<office:automatic-styles>").count(), 1);
    assert!(xml.contains("xmlns:fo=") && xml.contains("xmlns:style="));
    assert_eq!(
        prop(&saved, P, "border.bottom").as_deref(),
        Some("single;12;AABBCC;4")
    );
    assert_eq!(
        prop(&saved, "/body/p[2]", "contextualSpacing").as_deref(),
        Some("true")
    );
    let undo = edit.patch().inverse().apply(edit.file()).unwrap();
    assert_eq!(undo.to_bytes().unwrap(), source);
}

#[test]
fn a_style_and_its_paragraph_see_sequential_layout_changes() {
    let file = flat();
    let edit = file
        .edit(|tx| {
            tx.set(STYLE, props! {Key::wire("shading")=>"#000000"})?;
            tx.set(P, props! {Key::wire("shading")=>"#DDEEFF"})?;
            tx.set("/styles/Blank", props! {Key::wire("padding.top")=>"2pt"})?;
            Ok(())
        })
        .unwrap();
    let result = reopen(edit.file());
    assert_eq!(prop(&result, STYLE, "shading").as_deref(), Some("#000000"));
    assert_eq!(prop(&result, P, "shading").as_deref(), Some("#DDEEFF"));
    assert_eq!(
        prop(&result, "/styles/Blank", "padding.top").as_deref(),
        Some("2pt")
    );
}

#[test]
fn an_equal_side_overrides_an_inconsistent_shorthand() {
    for attrs in [
        r##"f:border="1pt solid #112233" f:border-left="2pt dashed #AABBCC""##,
        r##"f:border-left="2pt dashed #AABBCC" f:border="1pt solid #112233""##,
    ] {
        let raw = String::from_utf8(flat().to_bytes().unwrap())
            .unwrap()
            .replace(r##"f:border="1pt solid #112233""##, attrs);
        let source = open_bytes(raw.into_bytes()).unwrap();
        let value = prop(&source, STYLE, "border.left").unwrap();
        let changed = source
            .set(STYLE, props! {Key::wire("border.left")=>value.clone()})
            .unwrap();
        let bytes = changed.to_bytes().unwrap();
        assert!(!String::from_utf8_lossy(&bytes).contains("f:border="));
        assert_eq!(
            changed
                .set(STYLE, props! {Key::wire("border.left")=>value})
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}
