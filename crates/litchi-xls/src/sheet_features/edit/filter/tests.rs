use super::*;

const LIBREOFFICE: &[u8] = include_bytes!("../../../../../../test-data/biff8/filter-criteria.xls");

fn built(rows: u32) -> Edit {
    let mut builder = crate::Builder::new();
    let sheet = builder.add_worksheet("Data").unwrap();
    for row in 0..rows {
        builder.write_number(sheet, row, 0, f64::from(row)).unwrap();
    }
    let mut edit = builder.build().unwrap().edit_sheet_features().unwrap();
    edit.ensure_ready().unwrap();
    edit
}

fn libreoffice() -> Edit {
    let mut edit = crate::Package::from_bytes(LIBREOFFICE)
        .unwrap()
        .edit_sheet_features()
        .unwrap();
    edit.ensure_ready().unwrap();
    edit
}

fn column(index: u16, first: Operand, second: Operand) -> FilterColumn {
    FilterColumn {
        index,
        or: false,
        conditions: [first, second],
        rank: None,
        extension: None,
    }
}

fn text(operator: u8, value: &str) -> Operand {
    Operand::String {
        operator,
        value: value.into(),
    }
}

/// The payloads of the records of one kind on the first worksheet.
fn payloads(edit: &Edit, kind: u16) -> Vec<Vec<u8>> {
    let (_, layout) = edit.sheet(0).unwrap();
    layout
        .records
        .iter()
        .filter(|r| r.kind == kind)
        .map(|r| r.payload(&edit.stream).to_vec())
        .collect()
}

fn hidden_rows(edit: &Edit) -> Vec<u16> {
    payloads(edit, ROW)
        .iter()
        .filter(|p| p[12] & 0x20 != 0)
        .map(|p| u16_at(p, 0) + 1)
        .collect()
}

#[test]
fn records_mark_simple_conditions_and_errors_as_excel_does() {
    let blanks = |operator| Operand::MatchAll { operator };
    let number = Operand::Number {
        operator: 4,
        value: 7.0,
    };
    for (first, second, flags, kinds) in [
        (text(2, "Red"), Operand::None, 0x04, [6, 0]),
        (text(5, "Red"), text(2, "R*d"), 0x04, [6, 6]),
        (text(2, "R?d"), text(2, "Red"), 0x08, [6, 6]),
        (blanks(2), blanks(5), 0x0c, [0x0c, 0x0e]),
        (number, text(2, "#N/A"), 0x00, [4, 8]),
    ] {
        let filter = column(3, first, second);
        let mut bytes = Vec::new();
        filter.encode(&mut bytes).unwrap();
        let data = &bytes[4..];
        assert_eq!(u16_at(data, 2), flags, "{filter:?}");
        assert_eq!([data[4], data[14]], kinds, "{filter:?}");
        let read = FilterColumn::classic(data);
        assert_eq!(format!("{read:?}"), format!("{filter:?}"));
    }
    let mut bytes = Vec::new();
    column(0, text(2, "#N/A"), Operand::None)
        .encode(&mut bytes)
        .unwrap();
    assert_eq!(bytes[8..12], [8, 2, 0x2a, 1]);
    assert_eq!(bytes.len(), 28);
}

#[test]
fn arrows_carry_the_filtered_bit_of_their_column() {
    let area = Area::new(0, 0, 3, 1);
    let mut edit = built(4);
    let arrows =
        |edit: &Edit| -> Vec<u8> { payloads(edit, stream::OBJ).iter().map(|p| p[60]).collect() };
    let one = |index| [column(index, text(2, "1"), Operand::None)];
    for (columns, flags) in [
        (one(1).to_vec(), [2, 10]),
        (one(0).to_vec(), [10, 2]),
        (Vec::new(), [2, 2]),
    ] {
        edit.set_filter_columns(0, area, &columns, &[None; 3])
            .unwrap();
        assert_eq!(arrows(&edit), flags);
    }
}

#[test]
fn an_unchanged_condition_keeps_the_record_of_its_producer() {
    let mut edit = libreoffice();
    let before = edit.stream.clone();
    let area = Area::new(0, 0, 9, 2);
    let columns = |edit: &Edit| -> Vec<_> {
        payloads(edit, stream::AUTO_FILTER)
            .iter()
            .map(|p| FilterColumn::classic(p))
            .collect()
    };
    let held = columns(&edit);
    assert_eq!(held.len(), 3);
    edit.set_filter_columns(0, area, &held, &[None; 9]).unwrap();
    assert_eq!(edit.stream, before);

    // Excel leaves the join bit set beside a single condition.
    let mut joined = Vec::new();
    held[0].encode(&mut joined).unwrap();
    joined[6] |= 1;
    assert!(!FilterColumn::classic(&joined[4..]).or);
}

#[test]
fn rows_without_a_record_can_be_hidden_with_and_without_an_index() {
    // The empty rows in the middle and at the end have no record.
    for with_index in [true, false] {
        let mut edit = built(40);
        let (_, layout) = edit.sheet(0).unwrap();
        assert!(layout.find(stream::INDEX).is_some());
        let row = |edit: &Edit, wanted: u16| {
            let (_, layout) = edit.sheet(0).unwrap();
            layout
                .records
                .iter()
                .find(|r| r.kind == ROW && u16_at(r.payload(&edit.stream), 0) == wanted)
                .map(|r| (r.start, r.end))
        };
        let (start, end) = row(&edit, 20).unwrap();
        stream::splice(&mut edit.stream, start, end, &[]).unwrap();
        if !with_index {
            let (_, layout) = edit.sheet(0).unwrap();
            let index = layout.records[layout.find(stream::INDEX).unwrap()];
            stream::splice(&mut edit.stream, index.start, index.end, &[]).unwrap();
        }
        let mut hidden = vec![Some(false); 49];
        for row in [20, 45, 49] {
            hidden[row - 1] = Some(true);
        }
        let area = Area::new(0, 0, 49, 0);
        edit.set_filter_columns(0, area, &[column(0, text(2, "x"), Operand::None)], &hidden)
            .unwrap();
        assert_eq!(hidden_rows(&edit), [21, 46, 50], "index: {with_index}");
        let rows: Vec<_> = payloads(&edit, ROW).iter().map(|p| u16_at(p, 0)).collect();
        assert!(rows.is_sorted(), "{rows:?}");
        assert_eq!(
            payloads(&edit, stream::INDEX).len(),
            usize::from(with_index)
        );
        if !with_index {
            assert!(payloads(&edit, 0xd7).is_empty());
        }
    }
}

#[test]
fn only_formulas_with_a_placeholder_result_are_uncalculated() {
    let mut builder = crate::Builder::new();
    let sheet = builder.add_worksheet("Data").unwrap();
    builder.write_formula(sheet, 1, 0, "1+1").unwrap();
    builder.write_formula(sheet, 2, 1, "1+1").unwrap();
    let mut edit = builder.build().unwrap().edit_sheet_features().unwrap();
    let area = Area::new(0, 0, 5, 1);
    assert_eq!(edit.uncalculated(0, area).unwrap(), [(1, 0), (2, 1)]);
    // Excel also sets fAlwaysCalc on calculated empty text, including
    // when all four unused bytes are zero.
    let (_, layout) = edit.sheet(0).unwrap();
    let first = layout.records.iter().find(|r| r.kind == 6).unwrap().start;
    edit.stream[first + 12..first + 16].fill(0);
    assert_eq!(edit.uncalculated(0, area).unwrap(), [(2, 1)]);
    // Without the calculation mark an empty result is a result.
    let (_, layout) = edit.sheet(0).unwrap();
    for r in layout.records.iter().filter(|r| r.kind == 6) {
        edit.stream[r.start + 4 + 14] &= !1;
    }
    assert!(edit.uncalculated(0, area).unwrap().is_empty());
    assert!(libreoffice().uncalculated(0, area).unwrap().is_empty());
}
