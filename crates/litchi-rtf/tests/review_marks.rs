//! Overlapping marks and references as stored by Word.
use litchi_rtf::Package;

#[test]
fn insertion_deleted_by_another_author_is_current_on_neither_decision() {
    for changes in [
        r"\deleted\revised\revauth1\revdttm100\revauthdel2\revdttmdel200",
        r"\revised\revauth1\deleted\revauthdel2",
        r"\deleted\deleted\revauthdel1\revauthdel2",
    ] {
        let s = format!(r"{{\rtf1\ansi A{{{changes} Old}}B}}");
        let file = Package::from_bytes(s.as_bytes()).unwrap();
        assert_eq!(file.text(), "AB");
        assert!(!file.tolerance_report().is_clean());
        assert_eq!(file.to_bytes().unwrap(), s.as_bytes());
    }
}

#[test]
fn unusual_metadata_and_overlapping_cell_marks_remain_readable() {
    for s in [
        r"{\rtf1{\*\revtbl{A;}}\revauth0 x}",
        r"{\rtf1{\*\revtbl{A;}}{\revised\revauthdel0\revdttm1 x}}",
    ] {
        let file = Package::from_bytes(s.as_bytes()).unwrap();
        assert_eq!(file.text(), "x");
        assert!(!file.tolerance_report().is_clean());
    }
    let s = br"{\rtf1\trowd\cellx1000{\intbl A{\revised\deleted\revauth0 x}B\cell}\row}";
    let file = Package::from_bytes(s).unwrap();
    assert_eq!(file.tables()[0].rows()[0].cells()[0].text(), "AB");
    assert_eq!(file.to_bytes().unwrap(), s);
}

#[test]
fn deleting_a_comment_reference_drops_only_its_own_range() {
    let s=br"{\rtf1 A{\*\atrfstart 1}B{\*\atrfend 1}{\deleted{\*\atnid A}{\*\atnauthor Ada}\chatn{\*\annotation{\*\atnref 1}Old}}C{\*\atnid B}{\*\atnauthor Bob}\chatn{\*\annotation Kept}}";
    let file = Package::from_bytes(s).unwrap();
    assert_eq!(file.text(), "ABC");
    assert_eq!(file.annotations().len(), 1);
    assert_eq!(file.annotations()[0].text, "Kept");
    assert_eq!(file.to_bytes().unwrap(), s);
}

#[test]
fn a_shorter_replacement_cannot_leave_an_insertion_at_a_stale_offset() {
    let s = br"{\rtf1\trowd\cellx1400\pard\intbl Long{\deleted Old}{\revised New}\cell\row}";
    let p = Package::from_bytes(s).unwrap();
    let mut edit = p.edit();
    assert!(matches!(
        edit.set_table_cell_text(litchi_rtf::TableCellPath::outer(0, 0, 0), "X"),
        Err(litchi_rtf::edit::Error::Refused(_))
    ));
}

#[test]
fn rejecting_changes_cannot_revive_an_insertion_removed_in_the_same_run() {
    use litchi_rtf::review::DeletionStory::{Comment, Field};
    for changes in [r"\revised\deleted", r"\deleted\revised"] {
        let s = r#"{\rtf1 A{\field{\*\fldinst HYPERLINK "https://example.org"}{\fldrslt First{@ Old}Last}}B{\*\atnid A}{\*\atnauthor Ada}\chatn{\*\annotation First{@ Old}Last}}"#.replace('@', changes);
        let file = Package::from_bytes(s.as_bytes()).unwrap();
        assert_eq!(file.annotations()[0].text, "FirstLast");
        assert_eq!(file.fields()[0].result, "FirstLast");
        for story in [Field(0), Comment(0)] {
            assert!(file.story_deletions(story).is_empty(), "{story:?}");
        }
        assert_eq!(file.to_bytes().unwrap(), s.as_bytes());
    }
}

#[test]
fn drawings_inside_overlapping_changes_are_kept_only_in_the_original() {
    let s = br"{\rtf1 A{\revised\deleted {\pict\pngblip 00}}B{\deleted\revised {\object{\*\objclass None}{\result Hidden}}}C}";
    let p = Package::from_bytes(s).unwrap();
    assert_eq!(p.text(), "ABC");
    assert!(p.objects().is_empty() && p.pictures().is_empty());
    assert!(!p.tolerance_report().is_clean());
    assert_eq!(p.to_bytes().unwrap(), s);
}

#[test]
fn a_zero_revision_parameter_inside_a_deletion_does_not_restore_the_run() {
    let s = br"{\rtf1 A{\deleted Old\revised0 Omit}B{\deleted\revised Skip\revised0 More}C{\field{\*\fldinst QUOTE x}{\fldrslt D{\deleted\revised Skip\revised0 More}E}}}";
    let p = Package::from_bytes(s).unwrap();
    assert_eq!(p.revisions().len(), 1);
    assert_eq!(p.revisions()[0].content, "Old");
    assert_eq!(p.fields()[0].result, "DE");
    assert!(
        p.story_deletions(litchi_rtf::review::DeletionStory::Field(0))
            .is_empty()
    );
    assert_eq!(p.to_bytes().unwrap(), s);
}

#[test]
fn starred_equations_inside_deletions_are_inert() {
    for ctl in [r"\*\moMath", r"\*\moMathPara"] {
        let s = r"{\rtf1 A{\deleted{@{\mr x}}}B{@{\mr y}}C}".replace('@', ctl);
        let p = Package::from_bytes(s.as_bytes()).unwrap();
        assert_eq!(p.equation_count(), 1);
        assert_eq!(p.text(), "ABC");
        assert_eq!(p.to_bytes().unwrap(), s.as_bytes());
    }
}
