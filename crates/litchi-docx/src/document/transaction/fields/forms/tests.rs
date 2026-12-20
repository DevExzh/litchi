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
