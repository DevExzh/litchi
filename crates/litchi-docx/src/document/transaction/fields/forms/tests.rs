use super::{FormChange, Kind};
use crate::document::{ElementPath, ElementStep, Snapshot};
use litchi_core::Position;

const SEP: &str = r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#;

fn document(content: &str) -> Snapshot {
    Snapshot::from_xml(format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>{content}</w:p></w:body></w:document>"#
    )).unwrap()
}

fn field(code: &str, control: &str, result: &str) -> String {
    format!(
        r#"<w:r><w:fldChar w:fldCharType="begin"><w:ffData>{control}</w:ffData></w:fldChar></w:r><w:r><w:instrText> {code} </w:instrText></w:r>{result}<w:r><w:fldChar w:fldCharType="end"/></w:r>"#
    )
}

fn edit(source: &Snapshot, change: Option<&FormChange>) -> Snapshot {
    let mut edit = source.edit();
    edit.change_form_fields(&[0], change).unwrap();
    let (target, patch) = edit.commit().unwrap().into_parts();
    assert_eq!(
        patch.inverse().apply(&target).unwrap().xml_bytes(),
        source.xml_bytes()
    );
    target
}

fn xml(snapshot: &Snapshot) -> &str {
    std::str::from_utf8(snapshot.xml_bytes()).unwrap()
}

#[test]
fn checkbox_state_does_not_create_a_cached_result() {
    let change = FormChange {
        checked: Some(true),
        ..FormChange::default()
    };
    for result in ["", SEP] {
        let source = document(&field("FORMCHECKBOX", "<w:checkBox/>", result));
        let target = edit(&source, Some(&change));
        let form = &target.form_fields().unwrap()[0];
        assert_eq!(form.checked, Some(true));
        assert!(form.text.is_empty());
        assert_eq!(xml(&target).contains(SEP), !result.is_empty());
        assert!(!xml(&target).contains("<w:t>"));
    }
    let source = document("");
    let mut add = source.edit();
    let path = ElementPath::new([ElementStep::Paragraph(Position::new(0))]);
    add.insert_form_field_at(
        &path,
        None,
        &FormChange {
            kind: Some(Kind::CheckBox),
            ..change
        },
    )
    .unwrap();
    let target = add.projected();
    let form = &target.form_fields().unwrap()[0];
    assert_eq!(form.default.as_deref(), Some("true"));
    assert!(xml(target).contains(&format!(r#"{SEP}<w:r><w:fldChar w:fldCharType="end"/>"#)));
}

#[test]
fn limits_count_characters_and_preserve_the_default_on_edit() {
    for (limit, valid) in [(0, true), (3, true), (2, false)] {
        let control = format!(
            r#"<w:textInput><w:default w:val="old"/><w:maxLength w:val="{limit}"/></w:textInput>"#
        );
        let source = document(&field("FORMTEXT", &control, SEP));
        let mut edit = source.edit();
        let change = FormChange {
            text: Some("Δ界🙂".into()),
            ..FormChange::default()
        };
        let result = edit.change_form_fields(&[0], Some(&change));
        if valid {
            result.unwrap();
            let form = &edit.projected().form_fields().unwrap()[0];
            assert_eq!(form.text, "Δ界🙂");
            assert_eq!(form.default.as_deref(), Some("old"));
        } else {
            assert!(matches!(
                result,
                Err(super::Error::FormField {
                    index: Some(0),
                    reason: super::FormRefusal::MaxLength(2)
                })
            ));
            assert_eq!(xml(edit.projected()), xml(&source));
        }
    }
}

#[test]
fn typed_inputs_accept_valid_values_and_clearing() {
    for (ty, good, bad) in [
        ("number", "-42.5", "abc"),
        ("number", "123", "NaN"),
        ("date", "2024-02-29", "2023-02-29"),
        ("date", "1/2/2020", "not a date"),
    ] {
        let control = format!(r#"<w:textInput><w:type w:val="{ty}"/></w:textInput>"#);
        let source = document(&field("FORMTEXT", &control, SEP));
        let change = |value: &str| FormChange {
            text: Some(value.to_owned()),
            ..FormChange::default()
        };
        assert!(
            source
                .edit()
                .change_form_fields(&[0], Some(&change(bad)))
                .is_err()
        );
        for value in [good, ""] {
            let changed = edit(&source, Some(&change(value)));
            assert_eq!(changed.form_fields().unwrap()[0].text, value);
        }
    }
}

#[test]
fn generated_names_skip_bookmarks_and_rename_both_layouts() {
    let source = document(r#"<w:bookmarkStart w:id="5" w:name="ff_6"/><w:bookmarkEnd w:id="5"/>"#);
    let mut added = source.edit();
    let path = ElementPath::new([ElementStep::Paragraph(Position::new(0))]);
    assert_eq!(
        added
            .insert_form_field_at(&path, None, &FormChange::default())
            .unwrap(),
        "ff_7"
    );
    let word = field("FORMTEXT", r#"<w:name w:val="ff_7"/><w:textInput/>"#, SEP).replace(
        "<w:r><w:instrText>",
        r#"<w:bookmarkStart w:id="6" w:name="ff_7"/><w:r><w:instrText>"#,
    );
    let word = document(&format!(r#"{word}<w:bookmarkEnd w:id="6"/>"#));
    let change = FormChange {
        name: Some("Renamed".into()),
        ..FormChange::default()
    };
    for layout in [added.projected(), &word] {
        let target = edit(layout, Some(&change));
        assert_eq!(xml(&target).matches("Renamed").count(), 2);
        assert!(!xml(&target).contains("ff_7"));
    }
}
