//! Comment edits share the XML limits of the presentation they edit.
use super::{FLAT, SECOND, check, presentations, xml};
use litchi_ops::{BatchItem, BatchMode, ItemResult, Key, NewNode, Props, props};

const COMMENT: &str = "/slide[2]/comment[1]";
const MODES: [BatchMode; 2] = [BatchMode::Atomic, BatchMode::BestEffort];

fn deck(text: &str, comment: &str) -> String {
    FLAT.replace(r#"<d:frame p:class="title">"#,
        r#"<d:frame svg:x="1cm" svg:y="1cm" svg:width="9cm" svg:height="3cm">"#)
        .replace(">Title<", &format!(">{text}<"))
        .replace("<d:g><d:rect><text:p>Body</text:p></d:rect></d:g>", "")
        .replace(r#"d:name="Two" d:style-name="dp" d:master-page-name="Default"/>"#,
            &format!(r#"d:name="Two" d:master-page-name="Default"><office:annotation xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Lee</dc:creator><text:p>{comment}</text:p></office:annotation></d:page>"#))
}

#[test]
fn long_text_on_another_slide_keeps_the_comment_on_replay() {
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for len in [65535, 65536, 68000, 1024 * 1024] {
        let text = "x".repeat(len);
        let [source, _] = presentations(&deck(&text, "Check"));
        let dump = source.dump().unwrap();
        assert!(
            !dump
                .warnings()
                .iter()
                .any(|w| w.message().contains("comment"))
        );
        for mode in MODES {
            let replay = blank.batch(dump.items(), mode).unwrap();
            assert!(
                replay
                    .value()
                    .iter()
                    .all(|item| matches!(item, ItemResult::Applied(_)))
            );
            let shape = replay.file().get("/slide[1]/shape[1]").unwrap();
            assert!(
                shape.view().text().unwrap().as_deref() == Some(text.as_str()),
                "{len}"
            );
            check(replay.file(), COMMENT, "text", "Check");
        }
    }
}

#[test]
fn comment_edits_beside_long_text_match_single_commands() {
    let text = "Sentence with ordinary words. ".repeat(2300);
    let mut set = BatchItem::new("set");
    set.path = Some(COMMENT.into());
    set.props = Some(Props::from_wire([("text", "Changed")]));
    let mut add = BatchItem::new("add");
    add.parent = Some(SECOND.into());
    add.kind = Some("comment".into());
    add.props = Some(Props::from_wire([("author", "Jo"), ("text", "New")]));
    for file in presentations(&deck(&text, "Check")) {
        let changed = file
            .set(COMMENT, props! {Key::wire("text")=>"Changed"})
            .unwrap();
        let next = || {
            NewNode::wire("comment")
                .prop(Key::wire("author"), "Jo")
                .prop(Key::wire("text"), "New")
        };
        let one = changed
            .add(SECOND, next())
            .unwrap()
            .file
            .add(SECOND, next())
            .unwrap()
            .file;
        assert!(xml(&one).contains(&text));
        for mode in MODES {
            let batch = file.batch([&set, &add, &add], mode).unwrap();
            assert_eq!(xml(batch.file()), xml(&one));
            check(batch.file(), COMMENT, "text", "Changed");
            check(batch.file(), "/slide[2]/comment[3]", "text", "New");
            assert_eq!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn the_first_comment_honours_a_narrower_xml_policy() {
    use litchi_odf_common::{OpenOptions, XmlStreamLimits};
    let xml = FLAT.replace("Title", &"x".repeat(16_384));
    let [source, _] = presentations(&xml);
    let options = litchi_ops::OpenOptions::new().odf_options(
        OpenOptions::new()
            .xml_limits(XmlStreamLimits::new(1 << 20, 256, 4096, 4096, 8192).unwrap()),
    );
    let file = litchi_ops::open_bytes_with(source.to_bytes().unwrap(), &options).unwrap();
    let error = file
        .add(
            SECOND,
            NewNode::wire("comment")
                .prop(Key::wire("author"), "Jo")
                .prop(Key::wire("text"), "No"),
        )
        .err()
        .expect("explicit token limit");
    assert!(error.message().contains("token"), "{error}");
}

#[test]
fn native_annotation_removal_accepts_the_same_slide_text() {
    let text = "a".repeat(68000);
    let [file, _] = presentations(&deck(&text, "Check"));
    let package = litchi_odp::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let mut edit = package.edit().unwrap();
    edit.remove_annotation(0).unwrap();
    let package = edit.commit().unwrap().into_package();
    let presentation = package.presentation().unwrap();
    assert!(presentation.annotations().unwrap().is_empty());
    assert!(presentation.content_xml().contains(&text));
    let mut edit = package.edit().unwrap();
    let at = edit
        .add_annotation(
            &litchi_odp::annotation::Anchor::page(1),
            &litchi_odp::annotation::Annotation::new("Add"),
        )
        .unwrap();
    edit.replace_annotation(at, &litchi_odp::annotation::Annotation::new("Replace"))
        .unwrap();
    assert_eq!(edit.annotations().unwrap()[at].annotation.text(), "Replace");
    edit.remove_annotation(at).unwrap();
    assert_eq!(
        edit.commit().unwrap().into_package().as_bytes(),
        package.as_bytes()
    );
}

#[test]
fn an_oversized_comment_is_named_and_other_content_replays() {
    let max = litchi_odf_common::GeneratedXmlLimits::default().max_token_bytes();
    let source = deck("Keep", &"c".repeat(max + 1))
        .replace("</office:annotation>",r#"</office:annotation><office:annotation xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Pat</dc:creator><text:p>After</text:p></office:annotation>"#);
    let [file, _] = presentations(&source);
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("comment"))
    );
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for mode in MODES {
        let replay = blank.batch(dump.items(), mode).unwrap();
        assert!(
            replay
                .value()
                .iter()
                .all(|i| matches!(i, ItemResult::Applied(_)))
        );
        assert!(xml(replay.file()).contains(">Keep<"));
        check(replay.file(), super::FIRST, "notes", "Speak");
        check(replay.file(), COMMENT, "text", "After");
        assert!(replay.file().get("/slide[2]/comment[2]").is_err());
    }
}

#[test]
fn comment_edits_stay_readable_under_the_callers_xml_limits() {
    use litchi_odf_common::{OpenOptions, XmlStreamLimits};
    let [source, _] = presentations(&deck("Slide text", "Check"));
    let options = litchi_ops::OpenOptions::new().odf_options(
        OpenOptions::new()
            .xml_limits(XmlStreamLimits::new(1 << 20, 256, 4096, 4096, 8192).unwrap()),
    );
    let file = litchi_ops::open_bytes_with(source.to_bytes().unwrap(), &options).unwrap();
    let large = "a".repeat(16384);
    let mut set = BatchItem::new("set");
    set.path = Some(COMMENT.into());
    set.props = Some(Props::from_wire([("text", large.as_str())]));
    assert!(file.apply(&set).is_err());
    let mut add = BatchItem::new("add");
    add.parent = Some(SECOND.into());
    add.kind = Some("comment".into());
    add.props = Some(Props::from_wire([
        ("author", "Pat"),
        ("text", large.as_str()),
    ]));
    assert!(file.apply(&add).is_err());
    let mut good = add.clone();
    good.props = Some(Props::from_wire([("author", "Pat"), ("text", "New")]));
    for mode in MODES {
        let result = file.batch([&good, &add], mode);
        match mode {
            BatchMode::Atomic => assert_eq!(result.unwrap_err().item(), Some(1)),
            _ => {
                let applied = result.unwrap();
                assert!(matches!(applied.value()[1], ItemResult::Failed(_)));
                check(applied.file(), "/slide[2]/comment[2]", "text", "New");
            },
        }
    }
}
