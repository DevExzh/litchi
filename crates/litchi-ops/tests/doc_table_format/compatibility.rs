//! Inspect the actual compatibility records, independently of TAP precedence.
use super::{CELL, Cursor, OleFile, OleFileLimits, Props, open_bytes};
use litchi_doc::parts::fkp::PapxFkp;
use litchi_doc::sprm::{Sprm, parse_sprms};

const TABLE: &str = "/body/tbl[1]";
const SOURCE: &[u8] = include_bytes!("../../../../test-data/ole/doc/commented-table.doc");

fn operand(records: &[Sprm], code: u16) -> &[u8] {
    records
        .iter()
        .find(|s| s.opcode == code)
        .unwrap_or_else(|| panic!("missing {code:#06x}"))
        .operand_bytes()
}

// Only visit active pages. Older copies of the same row are still in the file.
fn rows(bytes: &[u8]) -> Vec<(Vec<Sprm>, Vec<Sprm>)> {
    let mut ole = OleFile::open(Cursor::new(bytes), OleFileLimits::default()).unwrap();
    let word = ole.open_stream(&["WordDocument"]).unwrap();
    let table = ole.open_stream(&["1Table"]).unwrap();
    let data = ole.open_stream(&["Data"]).unwrap();
    let read = |b: &[u8]| u32::from_le_bytes(b[..4].try_into().unwrap()) as usize;
    let bte = &word[154 + 13 * 8..];
    let start = read(bte);
    let plc = &table[start..start + read(&bte[4..])];
    let mut rows = Vec::new();
    let pages = (plc.len() - 4) / 8;
    for pn in plc[4 * (pages + 1)..].chunks_exact(4) {
        let start = (read(pn) & 0x3fffff) * 512;
        let page = PapxFkp::parse(&word[start..start + 512], &data).unwrap();
        for i in 0..page.count() {
            let papx = &page.entry(i).unwrap().grpprl;
            let Some(body) = papx.get(2..).filter(|b| b.starts_with(&[0x6b, 0x64])) else {
                continue;
            };
            let inline = parse_sprms(body).unwrap();
            let offset = read(operand(&inline, 0x646b));
            let len = u16::from_le_bytes(data[offset..offset + 2].try_into().unwrap()) as usize;
            let list = parse_sprms(&data[offset + 2..offset + 2 + len]).unwrap();
            rows.push((inline, list));
        }
    }
    assert!(!rows.is_empty());
    rows
}

#[test]
fn both_border_formats_and_the_palette_fill_follow_the_full_color_edits() {
    let file = open_bytes(SOURCE.to_vec())
        .unwrap()
        .set(
            TABLE,
            Props::from_wire([("border.all", "double;12;FF0000")]),
        )
        .unwrap()
        .set(
            CELL,
            Props::from_wire([("fill", "ABCDEF"), ("border.all", "double;12;0000FE")]),
        )
        .unwrap();
    let (inline, list) = rows(&file.to_bytes().unwrap()).pop().unwrap();
    assert_eq!(operand(&inline, 0xd605), [12, 3, 6, 0].repeat(6));
    for body in [&inline, &list] {
        assert_eq!(operand(body, 0xd613), [255, 0, 0, 0, 12, 3, 0, 0].repeat(6));
        assert_eq!(&operand(body, 0xd612)[14..18], &[0xab, 0xcd, 0xef, 0]);
    }
    assert_eq!(operand(&inline, 0xd609), [255, 255, 0, 2]);
    assert_eq!(&operand(&inline, 0xd670)[14..18], &[0xab, 0xcd, 0xef, 0]);
    let tc = &operand(&inline, 0xd608)[7..];
    assert_eq!(&tc[4..20], &[0; 16]);
    assert_eq!(&tc[24..40], [12, 3, 2, 0].repeat(4));
    for code in 0xd61a..=0xd61d {
        assert_eq!(operand(&inline, code), [0, 0, 0, 255, 0, 0, 254, 0]);
    }
    assert!(!inline.iter().any(|s| s.opcode == 0xd62f));
    assert_eq!(
        operand(&list, 0xd62f),
        [1, 2, 15, 0, 0, 254, 0, 12, 3, 0, 0]
    );
}

#[test]
fn a_fill_fits_without_adding_a_third_inline_array() {
    let source = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/document/",
        "ca.kwsymphony.www_education_School_Concert_Seat_Booking_Form_2011-12.doc"
    ))
    .unwrap();
    let result = open_bytes(source)
        .unwrap()
        .set(
            "/body/tbl[1]/tr[4]/tc[4]",
            Props::from_wire([("fill", "ABCDEF")]),
        )
        .unwrap();
    let marks = rows(&result.to_bytes().unwrap());
    let (inline, list) = &marks[3];
    assert!(!inline.iter().any(|s| s.opcode == 0xd670));
    assert_eq!(&operand(inline, 0xd609)[6..8], &[0, 2]);
    assert_eq!(&operand(inline, 0xd612)[34..38], &[0xab, 0xcd, 0xef, 0]);
    assert_eq!(&operand(list, 0xd670)[34..38], &[0xab, 0xcd, 0xef, 0]);
}

#[test]
fn an_explicit_clear_suppresses_the_table_line_and_diagonals_stay_in_data() {
    let file = open_bytes(SOURCE.to_vec())
        .unwrap()
        .set(
            CELL,
            Props::from_wire([("border.left", "none"), ("border.tl2br", "single;8;FF0000")]),
        )
        .unwrap();
    let (inline, list) = rows(&file.to_bytes().unwrap()).pop().unwrap();
    assert_eq!(&operand(&inline, 0xd608)[7 + 28..7 + 32], &[255; 4]);
    assert!(!inline.iter().any(|s| s.opcode == 0xd62f));
    let ranges: Vec<_> = list
        .iter()
        .filter(|s| s.opcode == 0xd62f)
        .map(Sprm::operand_bytes)
        .collect();
    assert!(ranges.contains(&&[1, 2, 2, 0, 0, 0, 0, 255, 255, 255, 255][..]));
    assert!(ranges.contains(&&[1, 2, 16, 255, 0, 0, 0, 8, 1, 0, 0][..]));
}

#[test]
fn changing_the_grid_style_in_either_direction_materializes_only_the_inline_borders() {
    let mut file =
        open_bytes(include_bytes!("../../../../test-data/ole/doc/FloatingPictures.doc").to_vec())
            .unwrap();
    for (style, id, line) in [("TableNormal", 11, 0), ("TableGrid", 19, 1)] {
        file = file
            .set(TABLE, Props::from_wire([("style", style)]))
            .unwrap();
        let bytes = file.to_bytes().unwrap();
        let marks = rows(&bytes);
        assert_eq!(marks.len(), 4);
        for (inline, list) in marks {
            assert!(!inline.iter().any(|s| s.opcode == 0x563a));
            assert_eq!(operand(&list, 0x563a), [id, 0]);
            assert!(!list.iter().any(|s| s.opcode == 0xd613));
            assert_eq!(operand(&inline, 0xd605), [4 * line, line, 0, 0].repeat(6));
            assert_eq!(
                operand(&inline, 0xd613),
                [0, 0, 0, 255 * line, 4 * line, line, 0, 0].repeat(6)
            );
        }
        assert_eq!(
            file.set(TABLE, Props::from_wire([("style", style)]))
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn damaged_row_lists_explain_the_data_stream_refusal() {
    for (needle, byte, value) in [
        (&[0x6b, 0x64, 0, 0, 0, 0, 0x16, 0x24][..], 4, 1),
        (&[138, 0, 0x16, 0x24, 1, 0x17, 0x24, 1][..], 0, 9),
        (&[0x21, 0x76, 0, 2, 0x68, 1][..], 3, 3),
    ] {
        let mut source = SOURCE.to_vec();
        let at = source
            .windows(needle.len())
            .position(|s| s == needle)
            .unwrap();
        source[at + byte] = value;
        let file = open_bytes(source.clone()).unwrap();
        let err = file
            .set(CELL, Props::from_wire([("fill", "ABCDEF")]))
            .unwrap_err();
        assert!(err.message().contains("Data stream"), "{err}");
        assert_eq!(file.to_bytes().unwrap(), source);
    }
}

#[test]
fn a_direct_border_survives_a_style_change_in_both_key_orders() {
    let source = include_bytes!("../../../../test-data/ole/doc/FloatingPictures.doc");
    let file = open_bytes(source.to_vec()).unwrap();
    let style = ("style", "TableNormal");
    let top = ("border.top", "double;12;FF0000");
    for props in [[style, top], [top, style]] {
        let result = file.set(TABLE, Props::from_wire(props)).unwrap();
        for (inline, list) in rows(&result.to_bytes().unwrap()) {
            let old = operand(&inline, 0xd605);
            assert_eq!(&old[..4], &[12, 3, 6, 0]);
            assert_eq!(&old[4..], &[0; 20]);
            assert_eq!(operand(&inline, 0xd613), operand(&list, 0xd613));
        }
    }
}

#[test]
fn refuse_a_style_with_different_layout_defaults_atomically() {
    let mut source = include_bytes!("../../../../test-data/ole/doc/FloatingPictures.doc").to_vec();
    // Replace the ignored sprmTIstd inside the Table Grid style with
    // sprmTJc so the style also changes the row alignment.
    let at = source
        .windows(7)
        .position(|v| v == [0x3a, 0x56, 19, 0, 0x13, 0xd6, 48])
        .unwrap();
    source[at..at + 4].copy_from_slice(&[0x8a, 0x54, 1, 0]);
    let file = open_bytes(source.clone()).unwrap();
    let error = file
        .set(TABLE, Props::from_wire([("style", "TableNormal")]))
        .unwrap_err();
    assert!(error.message().contains("different properties"), "{error}");
    assert_eq!(file.to_bytes().unwrap(), source);
}
