//! The RTF `/metadata` set path over the typed `\info` group edit.
#![cfg(feature = "rtf")]

use litchi_core::metadata::Timestamp;
use litchi_ops::props::PropValue;
use litchi_ops::{Code, File, open_bytes, props};

const INPUT: &[u8] = br"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\info{\title Old}{\author Ada}{\*\unknowninfo keep}{\nofpages2}}\pard Body\par}";

fn metadata(file: &File) -> litchi_core::Metadata {
    file.metadata().unwrap().unwrap()
}

#[test]
fn metadata_path_sets_reopens_and_keeps_unknown_members() {
    let file = open_bytes(INPUT).unwrap();
    assert_eq!(metadata(&file).page_count, Some(2));
    let edited = file
        .set(
            "/metadata",
            props! {
                litchi_ops::Key::wire("title") => "Quarterly report",
                litchi_ops::Key::wire("company") => "Litchi Project",
                litchi_ops::Key::wire("keywords") => PropValue::List(vec!["alpha".to_owned(), "beta".to_owned()].into()),
                litchi_ops::Key::wire("created") => "2026-10-05T09:30:00",
                litchi_ops::Key::wire("revisionNumber") => 3,
            },
        )
        .unwrap();
    let bytes = edited.to_bytes().unwrap();
    let text = String::from_utf8(bytes.clone()).unwrap();
    assert!(text.contains(r"{\*\unknowninfo keep}"), "{text}");
    assert!(text.contains(r"{\author Ada}"), "{text}");
    for file in [edited, open_bytes(bytes).unwrap()] {
        let read = metadata(&file);
        assert_eq!(read.title.as_deref(), Some("Quarterly report"));
        assert_eq!(read.company.as_deref(), Some("Litchi Project"));
        assert_eq!(read.author.as_deref(), Some("Ada"));
        assert_eq!(read.keywords, ["alpha", "beta"]);
        assert_eq!(
            read.created,
            Some(Timestamp::parse("2026-10-05T09:30:00").unwrap())
        );
        assert_eq!(read.revision.as_deref(), Some("3"));
        assert_eq!(file.text().unwrap(), "Body\n");
    }
}

#[test]
fn metadata_path_creates_the_group_and_removes_members() {
    let file = open_bytes(br"{\rtf1\ansi{\fonttbl{\f0 Arial;}}\pard Body\par}").unwrap();
    let edited = file
        .set(
            "/metadata",
            props! {litchi_ops::Key::wire("title") => "New"},
        )
        .unwrap();
    assert_eq!(
        edited.to_bytes().unwrap(),
        br"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\info{\title New}}\pard Body\par}"
    );
    let removed = edited
        .set(
            "/metadata",
            props! {litchi_ops::Key::wire("title") => PropValue::Null},
        )
        .unwrap();
    assert_eq!(metadata(&removed).title, None);

    // A no-op set keeps the exact source.
    let same = open_bytes(INPUT)
        .unwrap()
        .set(
            "/metadata",
            props! {litchi_ops::Key::wire("title") => "Old"},
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), INPUT);
}

#[test]
fn metadata_path_refuses_unowned_unknown_and_invalid_values() {
    let file = open_bytes(INPUT).unwrap();
    for (key, value, code) in [
        (
            "application",
            PropValue::from("x"),
            Code::UnsupportedCapability,
        ),
        (
            "custom.Department",
            PropValue::from("x"),
            Code::UnsupportedCapability,
        ),
        (
            "identifier",
            PropValue::from("x"),
            Code::UnsupportedProperty,
        ),
        ("title", PropValue::Bool(true), Code::InvalidValue),
        ("title", PropValue::from("two\nlines"), Code::InvalidValue),
        ("created", PropValue::from("yesterday"), Code::InvalidValue),
        ("revisionNumber", PropValue::Int(-1), Code::InvalidValue),
    ] {
        let error = file
            .set("/metadata", props! {litchi_ops::Key::wire(key) => value})
            .unwrap_err();
        assert_eq!(error.code(), code, "{key}: {error}");
        assert_eq!(error.property_wire(), Some(key), "{key}");
    }
}

#[test]
fn setting_the_reported_times_keeps_omitted_seconds() {
    let input = br"{\rtf1\ansi{\info{\creatim\yr2025\mo5\dy7\hr9\min40}{\revtim\yr2025\mo5\dy7\hr10\min40}{\printim\yr2025\mo5\dy7\hr11\min40}}Body}";
    let file = open_bytes(input).unwrap();
    let props = file.get("/metadata").unwrap();
    for prop in props.view().format().unwrap() {
        let same = file
            .set(
                "/metadata",
                props! {litchi_ops::Key::wire(prop.key())=>prop.to_string()},
            )
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), input, "{}", prop.key());
    }
    let changed = file
        .set(
            "/metadata",
            props! {litchi_ops::Key::wire("lastPrinted")=>"2025-05-07T10:40:00"},
        )
        .unwrap();
    let values = metadata(&changed);
    assert_eq!(values.last_printed, values.modified);
    assert_ne!(changed.to_bytes().unwrap(), input);
}
