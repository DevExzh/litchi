//! Slide content follows the drawing projection without changing its addresses.
use super::{FIRST, FLAT, check, presentations, xml};
use litchi_ops::{BatchMode, ItemResult};

#[test]
fn preserves_roles_stories_and_review_metadata() {
    let styles = r##"<style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold" fo:color="#ff0000"/></style:style>
<style:style style:name="I" style:family="text"><style:text-properties fo:font-style="italic"/></style:style>
<style:style style:name="P" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/></style:style>"##;
    let frames = ["title", "subtitle", "outline"].map(|role|format!(r#"<d:frame svg:x="1cm" svg:y="2cm" svg:width="6cm" svg:height="2cm" p:class="{role}"><d:text-box><text:p>{role}</text:p></d:text-box></d:frame>"#)).concat();
    let data = FLAT.replace("</office:automatic-styles>", &format!("{styles}</office:automatic-styles>"))
        .replace(r#"<d:frame p:class="title"><d:text-box><text:p>Title</text:p></d:text-box></d:frame>"#, &frames)
        .replace(r#"p:visibility="visible""#, r#"m:type="fade" m:subtype="crossfade""#)
        .replace("<text:p>Speak</text:p>",r#"<text:p text:style-name="P"><text:span text:style-name="B">Read</text:span><text:span text:style-name="I"> aloud</text:span></text:p><text:p>Second</text:p>"#)
        .replace("</d:page>", r#"<office:annotation xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>A. Lee</dc:creator><dc:date>2025-04-20T09:00:00Z</dc:date><text:p>Check</text:p><text:p>this</text:p></office:annotation></d:page>"#);
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for source in presentations(&data) {
        let dump = source.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = blank.batch(dump.items(), mode).unwrap();
            assert!(
                replay
                    .value()
                    .iter()
                    .all(|item| matches!(item, ItemResult::Applied(_))),
                "{:?}",
                replay.value()
            );
            let saved = litchi_ops::open_bytes(replay.file().to_bytes().unwrap()).unwrap();
            for (i, role) in ["title", "subtitle", "outline"].iter().enumerate() {
                check(
                    &saved,
                    &format!("{FIRST}/shape[{}]", i + 1),
                    "placeholderType",
                    role,
                );
            }
            check(&saved, FIRST, "layout", "Layout");
            check(&saved, "/slidelayout[1]", "name", "Layout");
            check(&saved, FIRST, "transition", "fade");
            check(&saved, FIRST, "notes", "Read aloud\nSecond");
            check(&saved, "/slide[1]/notes/paragraph[1]", "align", "center");
            check(
                &saved,
                "/slide[1]/notes/paragraph[1]/run[1]",
                "bold",
                "true",
            );
            check(
                &saved,
                "/slide[1]/notes/paragraph[1]/run[2]",
                "italic",
                "true",
            );
            for (key, want) in [
                ("author", "A. Lee"),
                ("date", "2025-04-20T09:00:00Z"),
                ("text", "Check\nthis"),
            ] {
                check(&saved, "/slide[1]/comment[1]", key, want);
            }
            assert_eq!(
                replay
                    .patch()
                    .inverse()
                    .apply(replay.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                blank.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn role_and_layout_edits_observe_the_staged_value() {
    use litchi_ops::{BatchItem, Props};
    for file in presentations(&FLAT.replace(
        "<office:automatic-styles>",
        r#"<office:styles><style:presentation-page-layout style:name="Layout"/><style:presentation-page-layout style:name="Other"/></office:styles><office:automatic-styles>"#,
    )) {
        for (path, key, a, b) in [
            (FIRST, "layout", "Layout", "Other"),
            ("/slide[1]/shape[1]", "placeholderType", "title", "subtitle"),
            ("/slide[1]/notes", "text", "Speak", "Hello"),
        ] {
            let items = [a, b, b, a].map(|v| {
                let mut set = BatchItem::new("set");
                set.path = Some(path.into());
                set.props = Some(Props::from_wire([(key, v)]));
                set
            });
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let equal = file.batch(&items[..1], mode).unwrap();
                assert_eq!(equal.file().to_bytes().unwrap(), file.to_bytes().unwrap());
                let batch = file.batch(&items, mode).unwrap_or_else(|e| {
                    panic!(
                        "{key} {mode:?} flat={} {e}",
                        !file.to_bytes().unwrap().starts_with(b"PK")
                    )
                });
                let changed = batch
                    .value()
                    .iter()
                    .map(|i| matches!(i,ItemResult::Applied(a) if a.changed))
                    .collect::<Vec<_>>();
                assert_eq!(changed, [false, true, false, true], "{key}");
                check(batch.file(), path, key, a);
            }
        }
    }
}

#[test]
fn skips_only_unwritable_comment_fields() {
    let data = FLAT.replace("</d:page>",r#"<office:annotation><text:p>Anonymous</text:p></office:annotation>
        <office:annotation xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Lee</dc:creator><dc:date>yesterday</dc:date><text:p>Keep</text:p></office:annotation></d:page>"#);
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for file in presentations(&data) {
        let dump = file.dump().unwrap();
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("comments"))
        );
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("comment dates"))
        );
        let result = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        check(result.file(), "/slide[1]/comment[1]", "text", "Keep");
        // The source title inherits its box dimensions from the layout.
        check(result.file(), FIRST, "title", "Title");
    }
}
#[test]
fn ambiguous_presentation_prefixes_only_refuse_the_requested_role_or_layout() {
    use litchi_ops::{
        BatchItem, Code, Props,
        batch::{Options, Unsupported},
    };
    let source = FLAT.replace("<d:g>", r#"<d:g xmlns:p="urn:private" p:flag="kept">"#);
    for file in presentations(&source) {
        for (path, key, value) in [
            (FIRST, "LayOut", "Other"),
            ("/slide[1]/shape[1]", "PlaceholderType", "subtitle"),
        ] {
            let mut set = BatchItem::new("set");
            set.path = Some(path.into());
            set.props = Some(Props::from_wire([(key, value), ("name", "Kept")]));
            let err = file.apply(&set).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some(key));
            let warn = Options::new().unsupported(Unsupported::Warn);
            let single = file.apply_with(&set, &warn).unwrap();
            check(single.file(), path, "name", "Kept");
            assert_eq!(single.value().warnings[0].property_wire(), Some(key));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = file.batch_with([&set], &warn.mode(mode)).unwrap();
                check(result.file(), path, "name", "Kept");
                assert!(xml(result.file()).contains(r#"p:flag="kept""#));
                assert!(
                    matches!(&result.value()[0],ItemResult::Applied(a) if a.warnings[0].property_wire()==Some(key))
                );
            }
        }
    }
}

#[test]
fn consecutive_comments_share_a_splice_and_preserve_their_order() {
    use litchi_ops::{BatchItem, Props};
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    let items: Vec<_> = (0..64)
        .map(|i| {
            let mut item = BatchItem::new("add");
            item.parent = Some(FIRST.into());
            item.kind = Some("comment".into());
            item.props = Some(Props::from_wire([
                ("author", "Lee".to_string()),
                ("text", i.to_string()),
            ]));
            item
        })
        .collect();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = blank.batch(&items, mode).unwrap();
        for i in [1, 32, 64] {
            check(
                commit.file(),
                &format!("{FIRST}/comment[{i}]"),
                "text",
                &(i - 1).to_string(),
            );
        }
        assert!(commit.diagnostics().snapshot_bytes() < 100_000);
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            blank.to_bytes().unwrap()
        );
    }
}

#[test]
fn clearing_layout_does_not_change_the_frame_or_its_neighbour() {
    use litchi_ops::{Key, props};
    for file in presentations(FLAT) {
        let clear = file
            .set(FIRST, props! {Key::wire("layout") => "blank"})
            .unwrap();
        assert!(!xml(&clear).contains("presentation-page-layout-name"));
        check(&clear, FIRST, "title", "Title");
        assert_eq!(
            clear
                .set(FIRST, props! {Key::wire("layout") => "blank"})
                .unwrap()
                .to_bytes()
                .unwrap(),
            clear.to_bytes().unwrap()
        );
    }
}
