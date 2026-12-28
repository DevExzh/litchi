use super::{BatchMode, Code, File, Key, Must, PIC, anchored, modify, part, prop};
use litchi_ops::{BatchItem, Props, batch::ItemResult};
use quick_xml::{NsReader, events::Event, name::ResolveResult};

fn check_names(file: &File) {
    let xml = part(file, "content.xml");
    let mut reader = NsReader::from_str(&xml);
    loop {
        match reader.read_resolved_event().unwrap() {
            (ResolveResult::Unknown(prefix), _) => panic!("unbound element prefix {prefix:?}"),
            (_, Event::Start(e) | Event::Empty(e)) => {
                for attr in e.attributes().with_checks(false) {
                    let key = attr.unwrap().key;
                    if !key.as_ref().starts_with(b"xmlns") {
                        assert!(
                            !matches!(
                                reader.resolver().resolve_attribute(key).0,
                                ResolveResult::Unknown(_)
                            ),
                            "{key:?}"
                        );
                    }
                }
            },
            (_, Event::Eof) => break,
            _ => {},
        }
    }
}

fn exercise(book: &File, allowed: bool) {
    check_names(book);
    let before = book.to_bytes().must();
    let mut item = BatchItem::new("set");
    item.path = Some(PIC.into());
    item.props = Some(Props::new().with(Key::wire("X"), 4).with(Key::wire("Y"), 5));
    let check = |moved: &File| {
        check_names(moved);
        assert_eq!(prop(moved, PIC, "x").as_deref(), Some("4"));
        assert_eq!(prop(moved, PIC, "src"), prop(book, PIC, "src"));
    };
    if allowed {
        check(book.apply(&item).must().file());
    } else {
        let err = book.apply(&item).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("X"));
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = book.batch(std::slice::from_ref(&item), mode);
        if allowed {
            check(result.must().file());
            continue;
        }
        let err = match result {
            Err(e) => e,
            Ok(commit) => {
                assert_eq!(commit.file().to_bytes().must(), before);
                let ItemResult::Failed(e) = &commit.value()[0] else {
                    panic!("unsafe move succeeded")
                };
                e.clone()
            },
        };
        assert_eq!(err.property_wire(), Some("X"));
    }
    assert_eq!(book.to_bytes().must(), before);
}

#[test]
fn moving_a_frame_checks_the_bindings_it_will_keep() {
    let book = anchored();
    for (owner, allowed) in [
        ("office:document-content", true),
        ("table:table", true),
        ("table:table-row", false),
        ("table:table-cell", false),
        ("draw:frame", true),
    ] {
        let file = modify(&book, |xml| {
            let mut xml = xml.replace("<draw:image ", r#"<draw:image loext:decorative="true" "#);
            let start = xml.find("<draw:frame ").unwrap();
            let pos = xml[..start + 12]
                .rmatch_indices(&format!("<{owner}"))
                .map(|(i, _)| i + owner.len() + 1)
                .find(|&at| matches!(xml.as_bytes()[at], b' ' | b'>'))
                .unwrap();
            xml.insert_str(pos, r#" xmlns:loext="urn:extension""#);
            xml
        });
        exercise(&file, allowed);
    }
}

#[test]
fn a_different_sheet_cannot_supply_an_image_namespace() {
    let book = modify(&anchored(), |xml| {
        let start = xml.find("<table:table ").unwrap();
        let end = xml[start..].find("table:name=").unwrap() + start;
        let mut xml = xml.to_owned();
        xml.replace_range(start..end, "<table:table ");
        xml.replace("office:version=",r#"xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="#)
            .replace(r#" xmlns:xlink="http://www.w3.org/1999/xlink""#,"")
            .replace("<office:spreadsheet>",r#"<office:spreadsheet><table:table xmlns:xlink="http://www.w3.org/1999/xlink" table:name="First"><table:table-row/></table:table>"#)
            .replace(r#"<table:table table:name="Sheet1">"#,r#"<table:table table:name="Sheet1"><table:shapes xmlns:xlink="http://www.w3.org/1999/xlink"/>"#)
            .replace("<table:table-cell><draw:frame",r#"<table:table-cell xmlns:xlink="http://www.w3.org/1999/xlink"><draw:frame"#)
    });
    exercise(&book, false);
}

#[test]
fn nested_extension_names_follow_the_destination_scope() {
    for (uri, allowed) in [("urn:source", true), ("urn:other", false)] {
        let file = modify(&anchored(), |xml| {
            xml.replace("<table:table-cell><draw:frame",r#"<table:table-cell xmlns:e="urn:source"><draw:frame"#)
                .replace(r#"xlink:actuate="onLoad"/>"#,r#"xlink:actuate="onLoad"><e:child/></draw:image>"#)
                .replace("</table:table>", &format!(r#"<table:table-row table:number-rows-repeated="2"/><table:table-row><table:table-cell table:number-columns-repeated="4"/><table:table-cell xmlns:e="{uri}"/></table:table-row></table:table>"#))
        });
        exercise(&file, allowed);
    }
}
