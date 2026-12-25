use super::{File, FileFormat, NewNode, fixture, open_bytes, prop, props};
use litchi_ops::{BatchItem, BatchMode, Code, Key, Props};

pub(super) fn document(styles: &str, paragraphs: &str) -> File {
    open_bytes(format!(r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink">
        <office:styles>{styles}</office:styles><office:automatic-styles/>
        <office:body><office:text>{paragraphs}</office:text></office:body></office:document>"#).into_bytes()).unwrap()
}

const P: &str = "/body/p[1]";
const BASE: &str = r#"<style:style style:name="P" style:family="paragraph"/><style:style style:name="F" style:family="paragraph" style:display-name="Full one"/>"#;
const BODY: &str = r#"<text:p text:style-name="P">sample</text:p>"#;

#[test]
fn alternate_declarations_block_inheritance_and_survive_replay() {
    for spacing in ["line-height-at-least", "line-spacing"] {
        let file = document(
            &format!(
                r##"
            <style:style style:name="Parent" style:family="paragraph">
                <style:paragraph-properties fo:line-height="200%" fo:margin="1cm"/>
                <style:text-properties fo:font-size="20pt" fo:color="#ff0000" fo:font-weight="bold"/>
            </style:style>
            <style:style style:name="Child" style:family="paragraph" style:parent-style-name="Parent">
                <style:paragraph-properties style:{spacing}="0.3cm" fo:margin-left="2pt" fo:margin="0cm"/>
                <style:text-properties style:font-size-rel="2pt" style:use-window-font-color="true"/>
            </style:style>
            <style:style style:name="P" style:family="paragraph" style:parent-style-name="Child"/>
        "##
            ),
            BODY,
        );
        let dump = file.dump().unwrap();
        let replay = litchi_ops::create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        for f in [&file, replay.file()] {
            for key in ["lineSpacing", "size", "color"] {
                assert_eq!(prop(f, P, key), None, "{spacing} {key}");
            }
            for key in ["spaceBefore", "spaceAfter", "rightIndent"] {
                assert_eq!(prop(f, P, key).as_deref(), Some("0pt"), "{key}");
            }
            assert_eq!(prop(f, P, "indent").as_deref(), Some("2pt"));
            assert_eq!(prop(f, P, "bold").as_deref(), Some("true"));
        }
    }
}

#[test]
fn duplicate_display_names_are_refused_in_the_same_family() {
    let file = document(BASE, BODY);
    for label in ["Full one", "P"] {
        let node = NewNode::wire("style")
            .prop(Key::wire("id"), "New")
            .prop(Key::wire("name"), label);
        assert_eq!(
            file.add("/styles", node).unwrap_err().code(),
            Code::DuplicateName
        );
    }
}

#[test]
fn renamed_display_names_are_unique() {
    let file = document(BASE, BODY);
    for (path, label) in [("/styles/F", "P"), ("/styles/P", "Full one")] {
        assert_eq!(
            file.set(path, props! {Key::wire("name")=>label})
                .unwrap_err()
                .code(),
            Code::DuplicateName
        );
    }
}

#[test]
fn ambiguous_display_name_cannot_be_applied() {
    let file = document(
        &format!(
            r#"{BASE}<style:style style:name="G" style:family="paragraph" style:display-name="Full one"/>"#
        ),
        BODY,
    );
    assert!(
        file.set(P, props! {Key::wire("style")=>"Full one"})
            .is_err()
    );
    assert!(
        file.set("/styles/P", props! {Key::wire("basedOn")=>"Full one"})
            .is_err()
    );
}

#[test]
fn unqualified_read_returns_first_family_but_writes_require_a_unique_target() {
    let file = open_bytes(fixture("odt/note-tracked-changes.fodt")).unwrap();
    let path = "/styles/Fließtext";
    assert!(file.get(path).is_ok());
    assert_eq!(
        file.set(path, props! {Key::wire("italic")=>true})
            .unwrap_err()
            .code(),
        Code::InvalidPath
    );
    assert_eq!(file.remove(path).unwrap_err().code(), Code::InvalidPath);
}

#[test]
fn printed_point_values_preserve_foreign_units() {
    let f = document(
        r#"<style:style style:name="P" style:family="paragraph"><style:paragraph-properties fo:margin-top="0.139in" fo:margin-bottom="0.35cm"/><style:text-properties fo:font-size="4mm" fo:letter-spacing="0.8mm"/></style:style>"#,
        BODY,
    );
    for k in ["spaceBefore", "spaceAfter", "charSpacing", "size"] {
        let printed = prop(&f, "/styles/P", k).unwrap();
        let same = f.set("/styles/P", props! {Key::wire(k)=>printed}).unwrap();
        assert!(same.to_bytes().unwrap() == f.to_bytes().unwrap(), "{k}");
    }
}

#[test]
fn character_style_references_in_line_and_tab_properties_prevent_removal() {
    for child in [
        r#"<style:paragraph-properties><style:tab-stops><style:tab-stop style:position="1cm" style:leader-text-style="X"/></style:tab-stops></style:paragraph-properties>"#,
        r#"<style:text-properties style:text-line-through-text="-" style:text-line-through-text-style="X"/>"#,
    ] {
        let file = document(
            &format!(
                r#"<style:style style:name="X" style:family="text"/><style:style style:name="P" style:family="paragraph">{child}</style:style>"#
            ),
            BODY,
        );
        assert!(file.remove("/styles/X").is_err());
    }
}

#[test]
fn a_self_reference_does_not_keep_an_unused_style_alive() {
    let file = document(
        r#"<style:style style:name="X" style:family="paragraph" style:next-style-name="X"/>"#,
        "",
    );
    assert!(file.remove("/styles/X").unwrap().get("/styles/X").is_err());
}

#[test]
fn body_outline_is_not_a_tenth_level_heading() {
    let f = document(BASE, BODY)
        .set("/styles/F", props! {Key::wire("outlineLvl")=>9})
        .unwrap();
    assert!(
        !String::from_utf8(f.to_bytes().unwrap())
            .unwrap()
            .contains("default-outline-level=\"10\"")
    );
    assert_eq!(prop(&f, "/styles/F", "outlineLvl").as_deref(), Some("9"));
}

#[test]
fn fractional_line_multiples_are_decimal() {
    let f = document(BASE, BODY)
        .set("/styles/F", props! {Key::wire("lineSpacing")=>"1.23456x"})
        .unwrap();
    assert_eq!(
        prop(&f, "/styles/F", "lineSpacing").as_deref(),
        Some("123.456%")
    );
}

#[test]
fn style_name_selectors_use_display_name_and_id_selectors_use_the_identifier() {
    let f = document(BASE, BODY);
    assert_eq!(f.query("style[id=F]").unwrap().count(), 1);
    assert_eq!(f.query(r#"style[name="Full one"]"#).unwrap().count(), 1);
    assert_eq!(f.query("style[name=F]").unwrap().count(), 0);
}

fn assignment(path: &str, key: &'static str, value: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.to_owned().into());
    item.props = Some(Props::from_wire([(key, value)]));
    item
}

#[test]
fn style_and_paragraph_sets_share_a_publication() {
    let file = document(BASE, BODY);
    let original = file.to_bytes().unwrap();
    let mut items = vec![
        assignment("/styles/P", "bold", "true"),
        assignment(P, "italic", "true"),
        assignment("/styles/F", "bold", "false"),
    ];
    let commit = file.batch(&items, BatchMode::Atomic).unwrap();
    assert_eq!(commit.diagnostics().commits(), 1);
    assert_eq!(prop(commit.file(), P, "bold").as_deref(), Some("true"));
    assert_eq!(prop(commit.file(), P, "italic").as_deref(), Some("true"));
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        original
    );
    items.push(assignment("/styles/F", "color", "wrong"));
    let err = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(err.item(), Some(3));
    assert_eq!(file.to_bytes().unwrap(), original);
}

#[test]
fn style_adds_share_one_publication() {
    for file in [
        document(BASE, BODY),
        litchi_ops::create(FileFormat::Odt).unwrap(),
    ] {
        let commit = file
            .edit(|tx| {
                for i in 0..20 {
                    tx.add(
                        "/styles",
                        NewNode::wire("style").prop(Key::wire("name"), format!("Item {i}")),
                    )?;
                }
                Ok(())
            })
            .unwrap();
        assert_eq!(commit.diagnostics().commits(), 1);
        assert!(commit.file().get("/styles/Item_20_19").is_ok());
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn absolute_size_replaces_a_relative_declaration() {
    let f = document(
        r#"<style:style style:name="P" style:family="paragraph"><style:text-properties style:font-size-rel="2pt"/></style:style>"#,
        BODY,
    ).set("/styles/P", props! {Key::wire("size")=>"15pt"}).unwrap();
    assert_eq!(prop(&f, P, "size").as_deref(), Some("15pt"));
    assert!(
        !String::from_utf8(f.to_bytes().unwrap())
            .unwrap()
            .contains("font-size-rel")
    );
}

#[test]
fn a_batch_reports_the_same_duplicate_as_separate_additions() {
    let f = document(BASE, BODY);
    let mut add = BatchItem::new("add");
    add.parent = Some("/styles".into());
    add.kind = Some("style".into());
    add.props = Some(Props::from_wire([("name", "Extra")]));
    let mut duplicate = add.clone();
    duplicate.props = Some(Props::from_wire([("id", "Another"), ("name", "Extra")]));
    let error = f.batch(&[add, duplicate], BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert_eq!(error.code(), Code::DuplicateName);
    assert!(f.get("/styles/Extra").is_err());
}
