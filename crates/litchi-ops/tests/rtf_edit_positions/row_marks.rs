//! Deleted paragraph marks at the end of a row or between rows.

use super::{BatchItem, Placement, check, open_bytes};

#[test]
fn a_deleted_mark_directly_after_a_row_is_a_body_revision() {
    let row = r"\trowd\cellx2000\pard\intbl Cell\cell\row";
    let mark = r"\deleted\revauthdel1\revdttmdel666961920\par";
    let header = r"{\rtf1\ansi{\*\revtbl{Unknown;}{Author;}}\pard First\par";
    let src = format!(r"{header}{row}{{{mark}}}\pard Second\par\pard Third\par}}");
    let file = open_bytes(src.as_bytes()).unwrap();
    let mut mov = BatchItem::new("move");
    mov.path = Some("/body/p[2]".into());
    mov.after = Some("/body/p[3]".into());
    check(&file, mov.clone(), "First\nCell\nThird\nSecond\n");
    let moved = file.apply(mov).unwrap();
    let bytes = moved.file().to_bytes().unwrap();
    assert_eq!(
        bytes,
        format!(r"{header}{row}{{\pard{mark}}}\pard Third\par\pard Second\par}}").as_bytes()
    );
    for bytes in [src.as_bytes(), bytes.as_slice()] {
        let doc = litchi_rtf::Package::from_bytes(bytes).unwrap();
        assert_eq!(doc.revisions().len(), 1);
        assert_eq!(doc.revisions()[0].content, "\n");
        assert_eq!(doc.revisions()[0].author, "Author");
    }
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/body/p[1]".into());
    check(&file, remove, "Cell\nSecond\nThird\n");
}

#[test]
fn a_deleted_mark_between_rows_never_splits_the_grid() {
    let grid = concat!(
        r"\trowd\cellx2000\pard\intbl First\cell\row{\deleted\par}",
        r"\trowd\cellx2000\pard\intbl Next\cell\row",
    );
    let src = format!(r"{{\rtf1\ansi{grid}\pard A\par\pard B\par}}");
    let file = open_bytes(src.as_bytes()).unwrap();
    let moved = file
        .move_to("/body/p[1]", Placement::after("/body/p[2]").unwrap())
        .unwrap();
    assert_eq!(moved.query("tbl").unwrap().count(), 1);
    assert_eq!(
        moved.to_bytes().unwrap(),
        format!(r"{{\rtf1\ansi{grid}\pard B\par\pard A\par}}").as_bytes()
    );
}

#[test]
fn objects_in_a_cell_do_not_claim_the_mark_after_the_row() {
    for object in [
        r"{\*\shppict{\pict\pngblip 89504e470d0a1a0a}}",
        r"{\super\chftn{\footnote\pard\plain {\super\chftn} Kept note}}",
    ] {
        let grid =
            format!(r"\trowd\cellx2000\pard\intbl Cell{object}\cell\row\pard{{\deleted\par}}");
        let src = format!(r"{{\rtf1\ansi{grid}\pard A\par\pard B\par}}");
        let file = open_bytes(src.as_bytes()).unwrap();
        assert_eq!(
            file.remove("/body/p[1]").unwrap().to_bytes().unwrap(),
            format!(r"{{\rtf1\ansi{grid}\pard B\par}}").as_bytes()
        );
    }
}

#[test]
fn a_deleted_mark_after_a_row_stays_when_later_paragraphs_move() {
    let header = b"{\\rtf1\\ansi\\pard caf\xe9\\par\\trowd\\cellx2000\\pard\\intbl Cell\\cell\\row";
    let src = [header.as_slice(), br"{\deleted\par}\pard A\par\pard B\par}"].concat();
    let file = open_bytes(src).unwrap();
    let moved = file
        .move_to("/body/p[2]", Placement::after("/body/p[3]").unwrap())
        .unwrap();
    assert_eq!(
        moved.to_bytes().unwrap(),
        [
            header.as_slice(),
            br"{\pard\deleted\par}\pard B\par\pard A\par}",
        ]
        .concat()
    );
}

// Word ignores the parameter: the deletion lasts until its group ends.
#[test]
fn a_zero_parameter_does_not_end_a_deletion() {
    let file = open_bytes(br"{\rtf1\ansi\pard One\par\deleted\par\deleted0\pard Two\par}").unwrap();
    assert_eq!(file.text().unwrap(), "One\n");
}

#[test]
fn splitting_a_group_before_a_grid_keeps_its_cell_mark() {
    for reset in ["", r"\pard"] {
        let grid = format!(
            r"\trowd\cellx2000\pard\intbl First\cell\row{{\deleted\par}}{reset}\trowd\cellx2000\pard\intbl Next\cell\row"
        );
        let src = format!(r"{{\rtf1\ansi{{\b One\par Two\par}}{grid}\pard End\par}}");
        let file = open_bytes(src.as_bytes()).unwrap();
        let removed = file.remove("/body/p[1]").unwrap();
        assert_eq!(removed.query("tbl").unwrap().count(), 1);
        assert!(String::from_utf8_lossy(&removed.to_bytes().unwrap()).contains(&grid));
    }
}

#[test]
fn removing_a_picture_with_properties_preserves_unknown_destinations() {
    let opaque = r"{\*\untouched xyz}";
    let picture = r"{\*\shppict{\pict{\*\picprop\shplid1025{\sp{\sn shapeType}{\sv 75}}}\pngblip 89504e470d0a1a0a}}";
    let src = format!(
        r"{{\rtf1\ansi\pard Aa\par\pard{opaque}{picture}{{\deleted\par}}\pard Bb\par\pard Cc\par}}"
    );
    let file = open_bytes(src.as_bytes()).unwrap();
    let bytes = file.remove("/body/p[2]").unwrap().to_bytes().unwrap();
    let text = String::from_utf8_lossy(&bytes);
    assert!(text.contains(opaque));
    assert!(!text.contains(picture));
}
