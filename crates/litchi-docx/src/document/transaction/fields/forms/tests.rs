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
fn checkbox_toggles_sync_only_a_single_cached_box() {
    for (old, checked, expected) in [
        ("☐", true, "☒"),
        ("☒", false, "☐"),
        ("☑", false, "☐"),
        ("☐ label", true, "☐ label"),
    ] {
        let result = format!("{SEP}<w:r><w:rPr><w:b/></w:rPr><w:t>{old}</w:t></w:r>");
        let source = document(&field("FORMCHECKBOX", "<w:checkBox/>", &result));
        let change = FormChange {
            checked: Some(checked),
            ..FormChange::default()
        };
        let target = edit(&source, Some(&change));
        let form = &target.form_fields().unwrap()[0];
        assert_eq!(form.checked, Some(checked));
        assert_eq!(form.text, expected);
        assert!(xml(&target).contains("<w:b/>"));
    }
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

fn set_text(value: &str) -> FormChange {
    FormChange {
        text: Some(value.to_owned()),
        ..FormChange::default()
    }
}

#[test]
fn typed_inputs_preserve_word_display_formats() {
    for (ty, format, value) in [
        ("number", "$#,##0.00", "$1,234.50"),
        ("number", "#,##0", "1,234"),
        ("number", "0%", "50%"),
        ("number", "#,##0.00;(#,##0.00)", "(12.00)"),
        ("number", "", "12"),
        ("date", "dddd, MMMM d, yyyy", "Monday, January 6, 2020"),
        ("date", "M/d/yy", "1/6/20"),
        ("date", "MMMM yyyy", "January 2020"),
        ("date", "dd-MMM-yy", "06-Jan-20"),
        ("date", "M/d/yyyy h:mm am/pm", "1/6/2020 3:45 PM"),
        ("date", "yyyy-MM-dd", "2020-01-06"),
        ("date", "yyyy年M月d日", "2020年1月6日"),
    ] {
        let control = format!(
            r#"<w:textInput><w:type w:val="{ty}"/><w:format w:val="{format}"/></w:textInput>"#
        );
        let source = document(&field("FORMTEXT", &control, SEP));
        let change = set_text(value);
        let target = edit(&source, Some(&change));
        assert_eq!(target.form_fields().unwrap()[0].text, value);
        assert!(xml(&target).contains(&control));
        assert_eq!(xml(&edit(&target, Some(&change))), xml(&target));
        assert!(
            edit(&target, Some(&set_text(""))).form_fields().unwrap()[0]
                .text
                .is_empty()
        );
    }
}

#[test]
fn number_validation_allows_grouping_but_requires_a_finite_number() {
    let source = document(&field(
        "FORMTEXT",
        r#"<w:textInput><w:type w:val="number"/></w:textInput>"#,
        SEP,
    ));
    for good in [
        "-42.5",
        "€1.234,50",
        "1\u{a0}234,50 ₽",
        "1\u{202f}234",
        "₿1'234.56",
        "1’234",
        "(£12.50%)",
        "(12)%",
        "₹ 1,23,456",
        "1.234.567",
    ] {
        let target = edit(&source, Some(&set_text(good)));
        assert_eq!(target.form_fields().unwrap()[0].text, good);
    }
    for bad in [
        "abc", "NaN", "-inf", "1e9999", "$", "()%", "$1a", "12%%", "(42", "1+2",
    ] {
        assert!(
            source
                .edit()
                .change_form_fields(&[0], Some(&set_text(bad)))
                .is_err(),
            "{bad}"
        );
    }
}

#[test]
fn cached_numbers_are_replayable_and_dates_only_check_length() {
    let result = format!(r#"{SEP}<w:r><w:t>USD 7</w:t></w:r>"#);
    let number = document(&field(
        "FORMTEXT",
        r#"<w:textInput><w:type w:val="number"/><w:maxLength w:val="1"/></w:textInput>"#,
        &result,
    ));
    assert_eq!(xml(&edit(&number, Some(&set_text("USD 7")))), xml(&number));
    let date = document(&field(
        "FORMTEXT",
        r#"<w:textInput><w:type w:val="date"/><w:maxLength w:val="4"/></w:textInput>"#,
        SEP,
    ));
    assert_eq!(
        edit(&date, Some(&set_text("春分"))).form_fields().unwrap()[0].text,
        "春分"
    );
    for (source, value) in [(&number, "12"), (&date, "abcde")] {
        assert!(matches!(
            source
                .edit()
                .change_form_fields(&[0], Some(&set_text(value))),
            Err(super::Error::FormField {
                reason: super::FormRefusal::MaxLength(_),
                ..
            })
        ));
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

#[test]
fn proofing_and_cursor_markers_survive_setting_and_removing_the_result() {
    let start = r#"<w:proofErr w:type="spellStart"/>"#;
    let end = r#"<w:proofErr w:type="spellEnd"/>"#;
    let cursor = r#"<w:bookmarkStart w:id="3" w:name="_GoBack"/><w:bookmarkEnd w:id="3"/>"#;
    let result =
        format!(r#"{SEP}{start}<w:r><w:rPr><w:b/></w:rPr><w:t>old</w:t></w:r>{end}{cursor}"#);
    let source = document(&field("FORMTEXT", "<w:textInput/>", &result));
    let change = FormChange {
        text: Some("changed".into()),
        ..FormChange::default()
    };
    let updated = edit(&source, Some(&change));
    assert_eq!(updated.form_fields().unwrap()[0].text, "changed");
    assert!(xml(&updated).contains("<w:b/>"));
    let removed = edit(&updated, None);
    assert!(removed.form_fields().unwrap().is_empty());
    for target in [&updated, &removed] {
        for marker in [start, end, cursor] {
            assert_eq!(xml(target).matches(marker).count(), 1);
        }
    }
    let other = document(&field(
        "FORMTEXT",
        "<w:textInput/>",
        &result.replace("_GoBack", "Other"),
    ));
    for action in [None, Some(&change)] {
        assert!(other.edit().change_form_fields(&[0], action).is_err());
    }
}

#[test]
fn removal_only_unwraps_a_hyperlink_with_no_remaining_content() {
    let control = field("FORMTEXT", "<w:textInput/>", SEP);
    let link = |other: &str| {
        document(&format!(
            r#"<w:hyperlink w:anchor="A"> {control}{other} </w:hyperlink>"#
        ))
    };
    assert_eq!(xml(&edit(&link(""), None)), xml(&document("")));
    let kept = edit(&link("<w:r><w:t>keep</w:t></w:r>"), None);
    assert!(
        xml(&kept)
            .contains(r#"<w:hyperlink w:anchor="A"> <w:r><w:t>keep</w:t></w:r> </w:hyperlink>"#)
    );
    let source = link(&control);
    let mut both = source.edit();
    both.change_form_fields(&[1, 0], None).unwrap();
    assert_eq!(xml(both.projected()), xml(&document("")));
}

#[test]
fn dropdown_selection_precedes_entries_and_preserves_the_default() {
    for default in ["", r#"<w:default w:val="1"/>"#] {
        let control = format!(
            r#"<w:ddList>{default}<w:listEntry w:val="One"/><w:listEntry w:val="Two"/></w:ddList>"#
        );
        let source = document(&field("FORMDROPDOWN", &control, SEP));
        assert_eq!(
            source.form_fields().unwrap()[0].result,
            Some(usize::from(!default.is_empty()))
        );
        let changed = edit(
            &source,
            Some(&FormChange {
                result: Some(0),
                ..FormChange::default()
            }),
        );
        assert!(xml(&changed).contains(&format!(
            r#"<w:ddList><w:result w:val="0"/>{default}<w:listEntry"#
        )));
        assert_eq!(changed.form_fields().unwrap()[0].text, "One");
    }
}

#[test]
fn dropdown_entry_limits_apply_when_authoring_items() {
    for items in [
        vec![],
        vec!["".to_owned()],
        vec!["X".to_owned(); 26],
        vec!["A".to_owned(), " ".to_owned()],
    ] {
        let change = FormChange {
            items: Some(items),
            ..FormChange::default()
        };
        assert!(change.render("w:", Kind::DropDown, None).is_err());
    }
    let full = FormChange {
        items: Some(vec!["X".to_owned(); 25]),
        ..FormChange::default()
    };
    assert!(full.render("w:", Kind::DropDown, None).is_ok());
}
