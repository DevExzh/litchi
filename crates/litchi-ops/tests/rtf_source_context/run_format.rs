//! Word reads the two script selectors as a pair, including in nested groups.
use litchi_ops::{Placement, open_bytes};

#[test]
fn exact_run_edits_pair_the_word_script_selectors() {
    let input = br"{\rtf1\ansi\pard {\rtlch\fcs1\ab\af1\afs36\alang1025\ltrch\fcs0\lang1031\insrsid2\fs36\b First}{\rtlch\fcs1\ai\af1\afs28\alang1025\ltrch\fcs0\lang1033\insrsid3\fs28\i Other}\par Second\par}";
    let file = open_bytes(input.as_slice()).unwrap();
    let first = "/body/p[1]/r[1]";
    for edit in [
        file.swap(first, "/body/p[1]/r[2]"),
        file.swap(first, "/body/p[2]/r[1]"),
        file.move_to(first, 1usize),
        file.move_to(first, Placement::inside("/body/p[2]").unwrap()),
    ] {
        let raw = String::from_utf8(edit.unwrap().to_bytes().unwrap()).unwrap();
        assert!(raw.contains(r"{\plain\insrsid2\rtlch\fcs1\ab1\af1\afs36\alang1025\ltrch\fcs0\lang1031\fs36\b\uc0 "), "{raw}");
    }
}

#[test]
fn word_table_swap_keeps_complex_font_before_the_latin_selector() {
    let input =
        include_bytes!("../../../../test-data/microsoft-office/word/word-tables-layout.rtf");
    let file = open_bytes(input.as_slice()).unwrap();
    let edit = file.swap("/body/p[2]/r[1]", "/body/p[5]/r[1]").unwrap();
    let bytes = edit.to_bytes().unwrap();
    let pair = br"\rtlch\fcs1\af31507\afs24\alang1025\ltrch\fcs0\cgrid\lang1033\langfe1033\langnp1033\langfenp1033\f31506\fs24\kerning2\uc0 ";
    assert_eq!(bytes.windows(pair.len()).filter(|b| *b == pair).count(), 2);
}

#[test]
fn changing_run_direction_resets_both_script_weights_and_the_font_selector() {
    let input = br"{\rtf1\ansi{\fonttbl{\f0 Arial;}{\f1 Times New Roman;}{\f2 David;}}\pard {\ltrch\fcs1\af1\afs24\alang1025\rtlch\fcs0\insrsid2\f1\loch\f1\hich\f1\dbch\af2\dbch\fs24\b ltr}\par {\rtlch\fcs1\ai\af1\afs20\ltrch\fcs0\insrsid2\i\fs20 ital}\par}";
    let file = open_bytes(input.as_slice()).unwrap();
    let changed = file.swap("/body/p[1]/r[1]", "/body/p[2]/r[1]").unwrap();
    let raw = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
    assert!(
        raw.contains(r"{\plain\insrsid2\ltrch\fcs1\af1\afs24\alang1025\rtlch\fcs0"),
        "{raw}"
    );
    assert!(
        raw.contains(r"{\plain\insrsid2\rtlch\fcs1\af1\afs20\ai1\ltrch\fcs0"),
        "{raw}"
    );
    assert!(raw.contains(r"\u108 \u116 \u114 \loch}"), "{raw}");
}

#[test]
fn swapping_directions_does_not_inherit_the_other_runs_weight() {
    let input = br"{\rtf1\ansi\pard {\ltrch\fcs1\af1\rtlch\fcs0\b RTL}\par {\rtlch\fcs1\af1\ltrch\fcs0\i Latin}\par}";
    let file = open_bytes(input.as_slice()).unwrap();
    let swapped = file.swap("/body/p[1]/r[1]", "/body/p[2]/r[1]").unwrap();
    let raw = String::from_utf8(swapped.to_bytes().unwrap()).unwrap();
    assert!(raw.contains(r"{\plain\ltrch\fcs1\af1\rtlch\fcs0"), "{raw}");
    assert!(raw.contains(r"{\plain\rtlch\fcs1\af1\ltrch\fcs0"), "{raw}");
}
