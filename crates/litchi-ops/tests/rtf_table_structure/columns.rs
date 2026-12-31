use super::*;
use litchi_ops::{
    ItemResult,
    batch::{Options, Unsupported},
};

const WORD: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/word/word-rtf-table-grid.rtf");
const COL: &str = "/body/tbl[1]/col[1]";

#[test]
fn columns_in_both_copies_of_word_rows_and_new_tables() {
    let new = create(FileFormat::Rtf)
        .unwrap()
        .add("/body", sample())
        .unwrap()
        .file;
    for file in [new, open_bytes(WORD).unwrap()] {
        let original = file.to_bytes().unwrap();
        let old = cells(&file);
        let mut insert = BatchItem::new("add");
        insert.parent = Some(TABLE.into());
        insert.kind = Some("column".into());
        insert.after = Some(COL.into());
        insert.props = Some(Props::from_wire([("width", "900"), ("text", "new")]));
        let mut moved = BatchItem::new("move");
        moved.path = Some(format!("{TABLE}/col[2]").into());
        moved.before = Some(COL.into());
        let mut remove = BatchItem::new("remove");
        remove.path = Some(format!("{TABLE}/col[2]").into());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let changed = file.batch([&insert, &moved, &remove], mode).unwrap();
            let after = changed.file();
            let expected = ["new", &old[1], "new", &old[3]];
            assert_eq!(cells(after), expected);
            assert_eq!(after.query("col").unwrap().count(), 2);
            assert_eq!(
                changed
                    .patch()
                    .inverse()
                    .apply(after)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                original
            );
            let replay = create(FileFormat::Rtf)
                .unwrap()
                .batch(after.dump().unwrap().into_items(), mode)
                .unwrap();
            assert_eq!(cells(replay.file()), expected);
            let raw = String::from_utf8(after.to_bytes().unwrap()).unwrap();
            assert_eq!(
                raw.matches(r"\clwWidth900").count(),
                if original == WORD { 3 } else { 2 }
            );
            assert!(raw.contains(r"\clbrdrt"));
        }
        let inserted = file
            .add(
                ROW,
                NewNode::wire("tc")
                    .at(Placement::Start)
                    .prop(Key::wire("text"), "fresh"),
            )
            .unwrap();
        assert_eq!(inserted.path.to_string(), format!("{ROW}/tc[1]"));
        assert_eq!(cells(&inserted.file)[0], "fresh");
        assert_eq!(
            cells(&inserted.file.remove(&format!("{ROW}/tc[1]")).unwrap()),
            old
        );
    }
}

#[test]
fn merging_and_positioning_survive_column_changes() {
    let src=br"{\rtf1\ansi\trowd\trleft0\clvmgf\clbrdrb\brdrs\brdrw10\cellx1800\cellx4500\cellx6500\pard\intbl A\cell B\cell C\cell\row\trowd\trleft0\clvmrg\cellx1800\cellx4500\cellx6500\pard\intbl\cell D\cell E\cell\row\pard\par}";
    let file = open_bytes(src.as_slice()).unwrap();
    let moved = file.move_to(COL, Placement::End).unwrap();
    assert_eq!(cells(&moved), ["B", "C", "A", "D", "E", ""]);
    let raw = String::from_utf8(moved.to_bytes().unwrap()).unwrap();
    assert!(
        raw.contains(r"\cellx4700\clvmgf\clbrdrb\brdrs\brdrw10\cellx6500"),
        "{raw}"
    );
    assert!(raw.contains(r"\cellx4700\clvmrg\cellx6500"));
    assert_eq!(cells(&file.remove(COL).unwrap()), ["B", "C", "D", "E"]);
    assert!(file.remove(&format!("{ROW}/tc[1]")).is_err());
    let h = open_bytes(
        include_bytes!("../../../../test-data/rtf/table-cell-horizontal-merge.rtf").as_slice(),
    )
    .unwrap();
    let smaller = h.remove(COL).unwrap();
    assert_eq!(cells(&smaller), ["A1"]);
    assert!(
        !String::from_utf8(smaller.to_bytes().unwrap())
            .unwrap()
            .contains(r"\clm")
    );
}

#[test]
fn column_warnings_keep_one_add_and_refuse_invalid_widths() {
    let file = open_bytes(WORD).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let mut item = BatchItem::new("add");
        item.kind = Some("col".into());
        item.parent = Some(TABLE.into());
        for props in [
            [("text", "ok"), ("WiDtH", "auto")],
            [("WiDtH", "auto"), ("text", "ok")],
        ] {
            item.props = Some(Props::from_wire(props));
            let result = file.batch_with([&item], &opts).unwrap();
            let ItemResult::Applied(added) = &result.value()[0] else {
                panic!("missing column")
            };
            assert_eq!(added.warnings[0].property_wire(), Some("WiDtH"));
            assert_eq!(
                cells(result.file()),
                ["Key", "Value", "ok", "RTF_CELL_006", "42", "ok"]
            );
        }
        for props in [
            [("text", "bad"), ("WiDtH", "-1")],
            [("width", "840"), ("WiDtH", "850")],
        ] {
            item.props = Some(Props::from_wire(props));
            assert_eq!(file.apply(&item).unwrap_err().code(), Code::InvalidValue);
        }
    }
}

#[test]
fn removing_a_column_keeps_a_merged_label_and_the_following_row() {
    let src=br"{\rtf1\ansi\trowd\trleft0\clmgf\clbrdrb\brdrs\brdrw10\cellx1500\clmrg\cellx3000\cellx4500\pard\intbl Merged\cell\cell Last\cell\row\trowd\trleft0\cellx1500\cellx3000\cellx4500\pard\intbl Xray\cell Yankee\cell Zulu\cell\row\pard\par}";
    let f = open_bytes(src.as_slice()).unwrap();
    assert_eq!(
        cells(&f.remove(COL).unwrap()),
        ["Merged", "Last", "Yankee", "Zulu"]
    );
}

#[test]
fn word_places_the_first_boundary_inside_a_merge_at_one_twip() {
    let src=br"{\rtf1\ansi\trowd\trleft0\clmgf\clftsWidth3\clwWidth3000\cellx1\clmrg\cellx3000\cellx4500\pard\intbl {Merged\cell \cell Last\cell }\row\trowd\trleft0\cellx1500\cellx3000\cellx4500\pard\intbl {Left\cell Middle\cell Right\cell }\row\pard\par}";
    let f = open_bytes(src.as_slice()).unwrap();
    for i in [1, 2] {
        let result = f.remove(&format!("{TABLE}/col[{i}]")).unwrap();
        assert_eq!(
            cells(&result),
            [
                "Merged",
                "Last",
                if i == 1 { "Middle" } else { "Left" },
                "Right"
            ]
        );
        let bytes = String::from_utf8(result.to_bytes().unwrap()).unwrap();
        assert!(bytes.contains(r"\clwWidth1500\cellx1500\cellx3000"));
    }
    let added = f
        .add(
            TABLE,
            NewNode::wire("column")
                .at(Placement::after(COL).unwrap())
                .prop(Key::wire("width"), "850"),
        )
        .unwrap();
    assert!(
        String::from_utf8(added.file.to_bytes().unwrap())
            .unwrap()
            .contains(r"\clwWidth3850\cellx1\clmrg\clftsWidth3\clwWidth850\cellx2")
    );
}

#[test]
fn uneven_rows_report_only_widths_shared_by_every_row() {
    let file=open_bytes(br"{\rtf1\trowd\cellx1200\cellx2400\pard\intbl A\cell B\cell\row\trowd\cellx1200\pard\intbl C\cell\row}".as_slice()).unwrap();
    assert_eq!(file.query("col").unwrap().count(), 2);
    for i in 1..=2 {
        let node = file.get(&format!("{TABLE}/col[{i}]")).unwrap();
        assert_eq!(
            node.view().format().unwrap().any(|p| p.key() == "width"),
            i == 1
        );
    }
    assert!(file.remove(COL).is_err());
}

#[test]
fn column_changes_retain_the_header_owner() {
    let input=br"{\rtf1\ansi{\header Top\par\trowd\cellx1400\cellx2800\pard\intbl One\cell Two\cell\row\pard End\par}\trowd\cellx1200\cellx2400\pard\intbl A\cell B\cell\row\pard Body\par}";
    let file = open_bytes(input.as_slice()).unwrap();
    let added = file
        .add(
            "/header[1]/tbl[1]",
            NewNode::wire("column")
                .at(Placement::Start)
                .prop(Key::wire("text"), "Inserted"),
        )
        .unwrap_or_else(|e| panic!("{}", e.message()));
    assert_eq!(added.path.to_string(), "/header[1]/tbl[1]/col[1]");
    assert_eq!(
        added
            .file
            .get("/header[1]/tbl[1]/tr[1]/tc[1]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap(),
        "Inserted"
    );
    let raw = String::from_utf8(added.file.to_bytes().unwrap()).unwrap();
    assert!(
        raw.ends_with(r"\trowd\cellx1200\cellx2400\pard\intbl A\cell B\cell\row\pard Body\par}")
    );
}

#[test]
fn removing_a_cell_never_leaves_its_objects_in_the_next_one() {
    let objects = [
        r"{\super\chftn{\footnote\pard\plain\chftn note}}",
        r"{\*\bkmkstart mark}{\*\bkmkend mark}",
        r"{\field{\*\fldinst PAGE}{\fldrslt 1}}",
        r"{\shp{\*\shpinst\shpleft0\shptop0\shpright900\shpbottom900{\sp{\sn shapeType}{\sv 1}}}}",
        r"{\mmath{\*\moMath{\mr\mscr0 x}}}",
    ];
    for object in objects {
        for content in [format!("{object}A"), format!("A{object}"), object.into()] {
            let src = format!(
                r"{{\rtf1\ansi\trowd\trleft0\cellx1500\cellx3000\cellx4500\pard\intbl {{{content}\cell B\cell C\cell }}\row\pard End\par}}"
            );
            let file = open_bytes(src.as_bytes()).unwrap();
            for path in [format!("{ROW}/tc[1]"), COL.to_string()] {
                match file.remove(&path) {
                    Ok(next) => {
                        let raw = String::from_utf8(next.to_bytes().unwrap()).unwrap();
                        assert!(!raw.contains(object), "{raw}");
                        assert_eq!(cells(&next), ["B", "C"]);
                    },
                    Err(error) => assert_eq!(error.code(), Code::UnsupportedCapability),
                }
            }
            let moved = file.move_to(COL, Placement::End).unwrap();
            let raw = String::from_utf8(moved.to_bytes().unwrap()).unwrap();
            assert_eq!(raw.matches(object).count(), 1, "{raw}");
            assert!(raw.contains(r"\intbl {B\cell C\cell "), "{raw}");
        }
    }
}

#[test]
fn changing_one_row_does_not_narrow_the_others() {
    let row = r"\trowd\trleft0\trftsWidth3\trwWidth4500\clbrdrt\brdrtbl\clshdrawnil\cellx1500\clcbpat1\clcbpatraw1\cellx3000\clshdrawnil\cellx4500\pard\intbl A\cell B\cell C\cell\row";
    let src = format!(r"{{\rtf1\ansi{{\colortbl;\red255\green0\blue0;}}{row}{row}\pard\par}}");
    let file = open_bytes(src.as_bytes()).unwrap();
    let raw = |f: &File| String::from_utf8(f.to_bytes().unwrap()).unwrap();
    let removed = file.remove(&format!("{ROW}/tc[2]")).unwrap();
    assert_eq!(cells(&removed), ["A", "C", "A", "B", "C"]);
    assert_eq!(raw(&removed).matches(r"\trwWidth4500").count(), 2);
    let cell = NewNode::wire("cell").prop(Key::wire("width"), "900");
    let added = file.add(ROW, cell.at(Placement::Start)).unwrap().file;
    assert_eq!(raw(&added).matches(r"\trwWidth5400").count(), 1);
    let column = raw(&file.remove(COL).unwrap());
    assert_eq!(column.matches(r"\trwWidth3000").count(), 2);
}

#[test]
fn many_cell_changes_fit_the_batch_history() {
    let mut src = String::from(r"{\rtf1\ansi");
    for i in 0..3000 {
        src.push_str(&format!(
            r"\trowd\cellx1500\cellx3000\pard\intbl {i:0200}\cell b{i}\cell\row"
        ));
    }
    src.push_str(r"\pard\par}");
    let file = open_bytes(src.as_bytes()).unwrap();
    let items: Vec<_> = (1..=200)
        .map(|i| {
            let mut item = BatchItem::new("remove");
            item.path = Some(format!("{TABLE}/tr[{i}]/tc[1]").into());
            item
        })
        .collect();
    let done = file.batch(&items, BatchMode::Atomic).unwrap();
    assert_eq!(cells(done.file()).len(), 5800);
    let undone = done.patch().inverse().apply(done.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), src.as_bytes());
}
