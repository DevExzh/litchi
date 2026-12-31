//! A run target and a paragraph match both create a paragraph child.
use super::{
    BatchItem, BatchMode, Code, ItemResult, Options, Props, Unsupported, add, document_xml,
    fixture, open, package, property, reopen, text,
};

const P: &str = "/body/p[1]";
const RUN: &str = "/body/p[1]/r[1]";
const CONTROL: &str = "/body/p[1]/sdt[1]";

#[test]
fn wrapping_a_run_inserts_before_later_controls_and_undo_restores_the_package() {
    for eager in [true, false] {
        let f = add(
            &open(eager, fixture()),
            P,
            CONTROL,
            &[("tag", "tail"), ("text", "Tail")],
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let items=litchi_ops::batch::from_bytes(br#"[
                {"command":"add","parent":"/body/p[1]/r[1]","type":"sdt","props":{"type":"text","tag":"first"}},
                {"command":"set","path":"/body/p[1]/sdt[1]","props":{"tag":"first","text":"Lead "}},
                {"command":"set","path":"/body/p[1]/sdt[1]","props":{"tag":"middle"}},
                {"command":"set","path":"/body/p[1]/sdt[1]","props":{"tag":"first"}}
            ]"#,&Default::default()).unwrap();
            let edit = f.batch(items, mode).unwrap();
            assert!(
                matches!(&edit.value()[0],ItemResult::Applied(add) if add.changed && add.path.as_ref().unwrap().to_string()==CONTROL)
            );
            assert!(matches!(&edit.value()[1],ItemResult::Applied(set) if !set.changed));
            let result = reopen(edit.file(), eager);
            assert_eq!(text(&result, CONTROL), "Lead ");
            assert_eq!(property(&result, CONTROL, "tag").unwrap(), "first");
            assert_eq!(text(&result, "/body/p[1]/sdt[2]"), "Tail");
            assert_eq!(text(&result, RUN), "link");
            assert_eq!(
                edit.patch()
                    .inverse()
                    .apply(edit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                f.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn a_unique_match_carries_its_formatting_across_runs() {
    let bytes = package(
        r#"<a:document xmlns:a="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:q="urn:extra"><a:body><a:p><a:r q:x="1"><a:rPr><a:b/></a:rPr><a:t>Before α&amp;</a:t></a:r><a:r><a:rPr><a:i/></a:rPr><a:t>β after</a:t></a:r></a:p><a:sectPr/></a:body></a:document>"#,
    );
    for eager in [true, false] {
        let f = open(eager, bytes.clone());
        let f = add(&f, P, CONTROL, &[("find", "α&β"), ("type", "text")]);
        let f = reopen(&f, eager);
        assert_eq!(text(&f, CONTROL), "α&β");
        assert_eq!(text(&f, RUN), "Before ");
        assert_eq!(text(&f, "/body/p[1]/r[2]"), " after");
        let xml = document_xml(&f);
        assert!(xml.contains(r#"<w:sdtContent><a:r q:x="1"><a:rPr><a:b/></a:rPr><a:t>α&amp;</a:t></a:r><a:r><a:rPr><a:i/></a:rPr><a:t>β</a:t></a:r></w:sdtContent>"#),"{xml}");
    }
}

#[test]
fn wrapping_checks_the_entire_target_and_reports_the_original_key() {
    let f = open(false, fixture());
    for bad in [("FiNd", "link"), ("TyPe", "picture"), ("TeXt", "other")] {
        let target = if bad.0 == "FiNd" { P } else { RUN };
        for keys in [[bad, ("tag", "keep")], [("tag", "keep"), bad]] {
            let mut item = BatchItem::new("add");
            item.parent = Some(target.into());
            item.kind = Some("sdt".into());
            item.props = Some(Props::from_wire(keys));
            let error = f.apply(&item).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some(bad.0));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let options = Options::new().unsupported(Unsupported::Warn).mode(mode);
                let edit = f.batch_with([item.clone()], &options).unwrap();
                let ItemResult::Applied(result) = &edit.value()[0] else {
                    panic!("expected the remaining properties to apply")
                };
                assert_eq!(result.warnings[0].property_wire(), Some(bad.0));
                assert_eq!(property(edit.file(), CONTROL, "tag").unwrap(), "keep");
                assert_eq!(text(edit.file(), P), text(&f, P));
            }
        }
    }
}

#[test]
fn wrapping_a_checkbox_preserves_the_label_and_tracks_its_display() {
    for label in ["Approved", "☐ Approved", "☒ Approved"] {
        let f = open(
            false,
            package(&format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:rPr><w:i/></w:rPr><w:t>Was {label} once</w:t></w:r></w:p></w:body></w:document>"#
            )),
        );
        let f = add(
            &f,
            P,
            CONTROL,
            &[("checked", "true"), ("find", label), ("type", "checkbox")],
        );
        let f = reopen(&f, false);
        assert_eq!(text(&f, CONTROL), "☒ Approved");
        assert_eq!(text(&f, P), "Was ☒ Approved once");
        let same = f
            .set(CONTROL, Props::from_wire([("checked", "true")]))
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), f.to_bytes().unwrap());
        let f = f
            .set(CONTROL, Props::from_wire([("checked", "false")]))
            .unwrap();
        assert_eq!(text(&f, CONTROL), "☐ Approved");
    }
}

#[test]
fn a_control_never_swallows_a_range_marker_or_selects_an_ambiguous_match() {
    let xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>ab</w:t></w:r><w:bookmarkStart w:name="Mark" w:id="1"/><w:r><w:t>ba</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p></w:body></w:document>"#;
    let f = open(false, package(xml));
    for (find, code) in [
        ("bb", Code::UnsupportedProperty),
        ("a", Code::InvalidArgument),
        ("", Code::InvalidValue),
        ("c", Code::NotFound),
    ] {
        let mut item = BatchItem::new("add");
        item.parent = Some(P.into());
        item.kind = Some("sdt".into());
        item.props = Some(Props::from_wire([("FiNd", find), ("tag", "Test")]));
        let e = f.apply(&item).unwrap_err();
        assert_eq!(e.code(), code, "{find}");
        assert_eq!(e.property_wire(), Some("FiNd"));
        assert_eq!(document_xml(&f), xml);
    }
}
#[test]
fn controls_in_custom_xml_count_and_hyperlinks_stay_intact() {
    let bytes = package(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:customXml w:element="name"><w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>First</w:t></w:r></w:sdtContent></w:sdt></w:customXml><w:r><w:t>Second</w:t></w:r><w:hyperlink w:anchor="dest"><w:r><w:t>Link</w:t></w:r></w:hyperlink></w:p></w:body></w:document>"#,
    );
    let f = open(false, bytes);
    let wrapped = add(&f, RUN, "/body/p[1]/sdt[2]", &[("type", "text")]);
    assert_eq!(text(&wrapped, "/body/p[1]/sdt[2]"), "Second");
    for (path, props) in [
        (P, Props::from_wire([("find", "SecondLink")])),
        ("/body/p[1]/r[2]", Props::new()),
    ] {
        let err = f
            .add(path, super::NewNode::wire("sdt").with_props(props).unwrap())
            .unwrap_err();
        assert!(err.message().contains("link"), "{err}");
    }
}
