//! A cell's layout applies to each of its own paragraphs.
use super::{open, prop, reopen};
use litchi_ops::{Key, props};

const CELL: &str = "/slide[1]/table[1]/tr[1]/tc[2]";

#[test]
fn cell_layout_follows_replacement_text_and_keeps_neighbours() {
    let file = open("odf/odp/cellspan.odp");
    let neighbor = "/slide[1]/table[1]/tr[1]/tc[1]";
    let commit = file.edit(|tx| {
        tx.set(CELL,props!{
            Key::wire("direction")=>"rtl",Key::wire("text")=>"New\nSecond",
            Key::wire("lineSpacing")=>"1.5x",Key::wire("spaceBefore")=>"12pt",Key::wire("spaceAfter")=>"6pt"
        })?;
        Ok(())
    }).unwrap();
    let saved = reopen(commit.file());
    for (key, value) in [
        ("direction", "rtl"),
        ("lineSpacing", "150%"),
        ("spaceBefore", "12pt"),
        ("spaceAfter", "6pt"),
    ] {
        assert_eq!(prop(&saved, neighbor, key), prop(&file, neighbor, key));
        for target in [
            CELL.to_owned(),
            format!("{CELL}/p[1]"),
            format!("{CELL}/p[2]"),
        ] {
            assert_eq!(
                prop(&saved, &target, key).as_deref(),
                Some(value),
                "{target} {key}"
            );
        }
        assert!(
            saved
                .set(CELL, props! {Key::wire(key)=>value})
                .unwrap()
                .to_bytes()
                .unwrap()
                == saved.to_bytes().unwrap()
        );
    }
    assert!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == file.to_bytes().unwrap()
    );
    let restored = saved
        .edit(|tx| {
            tx.set(CELL, props! {Key::wire("direction")=>"ltr"})?;
            tx.set(CELL, props! {Key::wire("direction")=>"rtl"})?;
            Ok(())
        })
        .unwrap();
    assert_eq!(
        prop(restored.file(), CELL, "direction").as_deref(),
        Some("rtl")
    );
}

#[test]
fn rectangular_merge_preserves_covered_contents() {
    let row = r#"<t:table-row><t:table-cell><text:p>left</text:p></t:table-cell><t:table-cell><text:p>right</text:p></t:table-cell></t:table-row>"#;
    let xml = super::FLAT.replace(
        "xmlns:draw=",
        r#"xmlns:t="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="#,
    );
    let (start, rest) = xml.split_once("<draw:text-box>").unwrap();
    let (_, end) = rest.split_once("</draw:text-box>").unwrap();
    let file =
        litchi_ops::open_bytes(format!("{start}<t:table>{row}{row}</t:table>{end}").into_bytes())
            .unwrap();
    let anchor = "/slide[1]/table[1]/tr[1]/tc[1]";
    let edit=file.edit(|tx|{
        tx.set(anchor,props!{Key::wire("merge.right")=>1,Key::wire("merge.down")=>2,Key::wire("fill")=>"FF0011"})?;
        Ok(())
    }).unwrap();
    let result = reopen(edit.file());
    for key in ["colSpan", "rowSpan"] {
        assert_eq!(prop(&result, anchor, key).as_deref(), Some("2"));
    }
    assert_eq!(
        result.get(CELL).unwrap().view().text().unwrap().as_deref(),
        Some("right")
    );
    let same = result
        .set(
            anchor,
            props! {Key::wire("rowspan")=>2,Key::wire("colspan")=>2},
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), result.to_bytes().unwrap());
    let err = result
        .set(anchor, props! {Key::wire("ColSpan")=>1})
        .unwrap_err();
    assert_eq!(err.property_wire(), Some("ColSpan"));
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
}

#[test]
fn covered_cell_accepts_its_reported_spans_only() {
    let file = open("odf/odp/cellspan.odp");
    let covered = "/slide[1]/table[1]/tr[1]/tc[3]";
    for key in ["colSpan", "rowSpan"] {
        let n = prop(&file, covered, key).unwrap();
        let same = file.set(covered, props! {Key::wire(key)=>n}).unwrap();
        assert!(same.to_bytes().unwrap() == file.to_bytes().unwrap());
        assert!(file.set(covered, props! {Key::wire(key)=>2}).is_err());
    }
}
