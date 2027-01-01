use super::*;

fn fixture() -> Vec<u8> {
    let mut builder = crate::Builder::new();
    let data = builder.add_worksheet("Data").unwrap();
    builder.write_number(data, 0, 0, 2.0).unwrap();
    builder.write_number(data, 0, 1, 7.0).unwrap();
    builder.write_string(data, 1, 0, "label").unwrap();
    builder.write_number(data, 2, 2, 5.0).unwrap();
    builder.write_formula(data, 3, 0, "A1+1").unwrap();
    builder.add_worksheet("Other").unwrap();
    builder.build().unwrap().to_bytes().unwrap()
}

fn reference(row: u32, column: u32) -> Reference {
    Reference::new(row, column).unwrap()
}

/// Rendered formula text and storage at one coordinate, from the complete
/// reader and the edit inventory.
fn formula_at(snapshot: &Snapshot, row: u32, column: u32) -> (Option<String>, Option<Storage>) {
    let reader = Reader::new(Cursor::new(snapshot.bytes().to_vec())).unwrap();
    let rendered = reader
        .xls_worksheet(0)
        .unwrap()
        .get_cell(row, column)
        .and_then(|cell| cell.formula().map(str::to_owned));
    let storage = snapshot
        .worksheet(Selector::Position(Position::new(0)))
        .unwrap()
        .unwrap()
        .cell(reference(row, column))
        .unwrap()
        .map(Cell::storage);
    (rendered, storage)
}

#[test]
fn formulas_are_authored_into_absent_and_scalar_cells() {
    let bytes = fixture();
    let source = Snapshot::from_bytes(bytes.clone(), Limits::default()).unwrap();
    let original_style = source
        .worksheet(Selector::Position(Position::new(0)))
        .unwrap()
        .unwrap()
        .cell(reference(0, 1))
        .unwrap()
        .unwrap()
        .style();
    let mut edit = source.edit();
    // Absent, standalone number, shared string, and a cell on the same
    // sheet's other row compose in one edit.
    edit.set_formula(Selector::Name("data"), reference(5, 5), "A1*2")
        .unwrap();
    edit.set_formula(
        Selector::Position(Position::new(0)),
        reference(0, 1),
        "A1*3",
    )
    .unwrap();
    edit.set_formula(
        Selector::Position(Position::new(0)),
        reference(1, 0),
        "SUM(A1:B1)",
    )
    .unwrap();
    edit.insert_cell(
        Selector::Position(Position::new(0)),
        reference(6, 0),
        Value::Number(1.5),
    )
    .unwrap();
    let (target, patch) = edit.commit().unwrap().into_parts();
    assert_eq!(
        formula_at(&target, 5, 5),
        (Some("=(A1*2)".into()), Some(Storage::Formula))
    );
    assert_eq!(
        formula_at(&target, 0, 1),
        (Some("=(A1*3)".into()), Some(Storage::Formula))
    );
    assert_eq!(
        formula_at(&target, 1, 0),
        (Some("=SUM(A1:B1)".into()), Some(Storage::Formula))
    );
    let replaced = target
        .worksheet(Selector::Position(Position::new(0)))
        .unwrap()
        .unwrap()
        .cell(reference(0, 1))
        .unwrap()
        .unwrap()
        .clone();
    assert_eq!(replaced.style(), original_style);
    // Exact inverse restores bytes; the semantic patch replays and inverts.
    assert_eq!(patch.inverse().apply(&target).unwrap().bytes(), &bytes[..]);
    let replayed = patch.semantic().apply(&source).unwrap().into_parts().0;
    assert_eq!(replayed.bytes(), target.bytes());
    let restored = patch.semantic().inverse().apply(&target).unwrap();
    let restored = restored.into_parts().0;
    assert_eq!(formula_at(&restored, 0, 1), (None, Some(Storage::Number)));
    assert_eq!(formula_at(&restored, 1, 0), (None, Some(Storage::LabelSst)));
    assert_eq!(formula_at(&restored, 5, 5), (None, None));
    let json = patch.semantic().to_deterministic_json().unwrap();
    assert!(SemanticPatch::from_deterministic_json(&json).is_ok());
}

#[test]
fn replacing_a_formula_retains_atomicity_and_reversible_tokens() {
    let source = Snapshot::from_bytes(fixture(), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.set_formula(Selector::Position(Position::new(0)), reference(0, 0), "B1")
        .unwrap();
    edit.set_formula(0.into(), reference(3, 0), "A1+2").unwrap();
    for (row, column, expression) in [(2, 2, ""), (2, 2, "Missing!A1")] {
        let before = edit.clone();
        assert!(
            edit.set_formula(
                Selector::Position(Position::new(0)),
                reference(row, column),
                expression
            )
            .is_err(),
            "{expression:?}"
        );
        assert_eq!(
            edit.structural_changes.len(),
            before.structural_changes.len()
        );
        assert_eq!(edit.resource_changes.len(), before.resource_changes.len());
    }
    // A second operation on a replaced coordinate is refused.
    assert!(
        edit.set_value(
            Selector::Position(Position::new(0)),
            reference(0, 0),
            Value::Number(1.0)
        )
        .is_err()
    );
    assert!(
        edit.insert_rows(Selector::Position(Position::new(0)), 10, 1)
            .is_err(),
        "an axis shift would move the authored Formula"
    );
    let commit = edit.commit().unwrap();
    let target = commit.package();
    assert_eq!(formula_at(target, 3, 0).0.as_deref(), Some("=(A1+2)"));
    let restored = commit.patch().semantic().inverse().apply(target).unwrap();
    assert_eq!(
        formula_at(restored.package(), 3, 0),
        formula_at(&source, 3, 0)
    );
    assert_eq!(
        formula_at(target, 0, 0),
        (Some("=B1".into()), Some(Storage::Formula))
    );
}

#[test]
fn semantic_replay_carries_the_functions_behind_the_tokens() {
    let source = Snapshot::from_bytes(fixture(), Limits::default()).unwrap();
    let mut edit = source.edit();
    let at = reference(5, 3);
    assert!(
        edit.set_formula(0.into(), at, "IFERROR(Missing!UnknownTax,0)")
            .is_err()
    );
    edit.set_formula(0.into(), at, "IFERROR(EOMONTH(A1,1),0)")
        .unwrap();
    edit.set_formula(0.into(), reference(6, 3), "IFERROR(ISODD(A1),0)")
        .unwrap();
    edit.set_formula(0.into(), reference(7, 3), "IFERROR(UnknownTax,0)")
        .unwrap();
    let (target, patch) = edit.commit().unwrap().into_parts();
    assert_eq!(
        formula_at(&target, 5, 3).0.as_deref(),
        Some("=IFERROR(EOMONTH(A1,1),0)")
    );
    assert_eq!(
        patch.inverse().apply(&target).unwrap().bytes(),
        source.bytes()
    );
    let json = patch.semantic().to_deterministic_json().unwrap();
    let semantic = SemanticPatch::from_deterministic_json(&json).unwrap();
    let replay = semantic.apply(&source).unwrap().into_parts().0;
    assert_eq!(target.bytes(), replay.bytes());
    let restored = semantic.inverse().apply(&target).unwrap().into_parts().0;
    assert_eq!(
        formula_at(&replay, 7, 3).0.as_deref(),
        Some("=IFERROR(UnknownTax,0)")
    );
    assert_eq!(formula_at(&restored, 5, 3), (None, None));
    assert_eq!(formula_at(&restored, 7, 3), (None, None));
    assert!(
        !restored
            .bytes()
            .windows(10)
            .any(|bytes| bytes == b"UnknownTax")
    );
    assert!(!restored.bytes().windows(6).any(|bytes| bytes == b"_xlfn."));
}

#[test]
fn sheet_links_replay_and_undo_with_name_links() {
    let source = Snapshot::from_bytes(fixture(), Limits::default()).unwrap();
    let mut edit = source.edit();
    let at = reference(6, 2);
    edit.set_formula(0.into(), at, "IFERROR(EOMONTH(Other!B1,0),Data!C1)")
        .unwrap();
    let (target, patch) = edit.commit().unwrap().into_parts();
    let replay = patch.semantic().apply(&source).unwrap().into_parts().0;
    assert_eq!(target.bytes(), replay.bytes());
    assert_eq!(
        patch.inverse().apply(&target).unwrap().bytes(),
        source.bytes()
    );
    let restored = patch
        .semantic()
        .inverse()
        .apply(&target)
        .unwrap()
        .into_parts()
        .0;
    assert_eq!(formula_at(&restored, 6, 2), (None, None));
}

#[test]
fn shared_members_retarget_the_template_and_replay_both_ways() {
    use crate::formula_metadata::{Cell, Range};
    let mut builder = crate::Builder::new();
    let sheet = builder.add_worksheet("Data").unwrap();
    let members = [
        Cell::new(0, 1),
        Cell::new(1, 1),
        Cell::new(2, 1),
        Cell::new(3, 1),
    ];
    builder
        .write_shared_formula(
            sheet,
            Range::try_new(0, 1, 3, 1).unwrap(),
            members[0],
            "B2+1",
            &members,
        )
        .unwrap();
    let source = Snapshot::from_bytes(
        builder.build().unwrap().to_bytes().unwrap(),
        Limits::default(),
    )
    .unwrap();
    let mut fill = source.edit();
    for row in 0..4 {
        fill.set_value(
            0.into(),
            reference(row, 1),
            Value::FormulaCache(FormulaCache::Number((4 - row).into())),
        )
        .unwrap();
    }
    let source = fill.commit().unwrap().into_parts().0;
    let owner = |book: &Snapshot| {
        let stream = book.workbook_stream();
        let record = Records::new(stream, litchi_biff::Limits::default())
            .unwrap()
            .map(|record| record.unwrap())
            .find(|record| record.kind().get() == groups::SHARED)
            .unwrap();
        crate::formula_metadata::shared::parse(record.payload(), &crate::SourceLimits::default())
            .unwrap()
    };
    for row in [0, 1, 3] {
        let mut edit = source.edit();
        edit.remove_cell(0.into(), reference(row, 1)).unwrap();
        let (target, patch) = edit.commit().unwrap().into_parts();
        let shared = owner(&target);
        assert_eq!(shared.count, 3);
        assert_eq!(shared.tokens, owner(&source).tokens);
        assert_eq!(
            patch.inverse().apply(&target).unwrap().bytes(),
            source.bytes()
        );
        let semantic = patch.semantic();
        assert_eq!(
            semantic.apply(&source).unwrap().package().bytes(),
            target.bytes()
        );
        let restored = semantic.inverse().apply(&target).unwrap().into_parts().0;
        assert_eq!(owner(&restored), owner(&source));
        for r in 0..4 {
            assert_eq!(formula_at(&restored, r, 1), formula_at(&source, r, 1));
            if r == row {
                assert_eq!(formula_at(&target, r, 1), (None, None));
                continue;
            }
            assert_eq!(formula_at(&target, r, 1), formula_at(&source, r, 1));
            let value = &target
                .worksheet(0.into())
                .unwrap()
                .unwrap()
                .cell(reference(r, 1))
                .unwrap()
                .unwrap()
                .value;
            let expected = if r < row {
                FormulaCache::Empty
            } else {
                FormulaCache::Number((4 - r).into())
            };
            assert_eq!(value, &Value::FormulaCache(expected));
        }
    }
}

#[test]
fn long_shared_formula_survives_wrapping_member_counts() {
    use crate::formula_metadata::{Cell, Range};
    let mut builder = crate::Builder::new();
    let sheet = builder.add_worksheet("Data").unwrap();
    let anchor = Cell::new(0, 1);
    builder
        .write_shared_formula(
            sheet,
            Range::try_new(0, 1, 4352, 1).unwrap(),
            anchor,
            "A1*2",
            &[anchor],
        )
        .unwrap();
    for row in 1..4353 {
        builder.write_formula(sheet, row, 1, "A1").unwrap();
    }
    // The builder limits new groups to 255 cells. Give the remaining
    // Formula records the same five-byte PtgExp as LibreOffice does.
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    let source = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
    let mut stream = source.workbook_stream().to_vec();
    for record in Records::new(source.workbook_stream(), litchi_biff::Limits::default()).unwrap() {
        let rec = record.unwrap();
        if rec.kind().get() == FORMULA {
            stream[rec.offset() + 18] |= 8;
            stream[rec.offset() + 26..rec.offset() + 4 + rec.payload().len()]
                .copy_from_slice(&[1, 0, 0, 1, 0]);
        }
    }
    let mut writer = litchi_cfb::OleWriter::new();
    writer.create_stream(&["Workbook"], &stream).unwrap();
    let mut bytes = Cursor::new(Vec::new());
    writer.write_to(&mut bytes).unwrap();
    let mut book = Snapshot::from_bytes(bytes.into_inner(), Limits::default()).unwrap();
    for (row, count) in [(0, 0), (128, 255), (4352, 254)] {
        let mut edit = book.edit();
        edit.remove_cell(0.into(), reference(row, 1)).unwrap();
        let (next, patch) = edit.commit().unwrap().into_parts();
        assert_eq!(patch.inverse().apply(&next).unwrap().bytes(), book.bytes());
        let semantic = patch.semantic();
        assert_eq!(
            semantic.apply(&book).unwrap().package().bytes(),
            next.bytes()
        );
        let restored = semantic.inverse().apply(&next).unwrap().into_parts().0;
        assert_eq!(formula_at(&book, 255, 1), formula_at(&restored, 255, 1));
        let raw = record_group::source(&next, 0, reference(1, 1)).unwrap();
        assert_eq!(raw[31 + 11], count);
        assert_eq!(formula_at(&next, 255, 1).0.as_deref(), Some("=(A256*2)"));
        assert_eq!(formula_at(&next, row, 1), (None, None));
        book = next;
    }
}

#[test]
fn saved_inverses_still_accept_earlier_calculation_placeholders() {
    let mut edit = Snapshot::from_bytes(fixture(), Limits::default())
        .unwrap()
        .edit();
    edit.set_value(
        0.into(),
        reference(3, 0),
        Value::FormulaCache(FormulaCache::Number(3.)),
    )
    .unwrap();
    let (source, _) = edit.commit().unwrap().into_parts();
    for authored in [false, true] {
        let mut edit = source.edit();
        if authored {
            edit.set_formula(0.into(), reference(5, 5), "A1*2").unwrap();
        } else {
            edit.set_value(0.into(), reference(0, 0), Value::Number(9.))
                .unwrap();
        }
        let (target, patch) = edit.commit().unwrap().into_parts();
        let mut bytes = target.bytes().to_vec();
        let pos = bytes
            .windows(9)
            .position(|w| w == crate::records::PENDING_RESULT)
            .unwrap();
        bytes[pos + 2..pos + 6].fill(0);
        let earlier = Snapshot::from_bytes(bytes, Limits::default()).unwrap();
        let (restored, _) = patch
            .semantic()
            .inverse()
            .apply(&earlier)
            .unwrap()
            .into_parts();
        assert_eq!(formula_at(&restored, 5, 5), (None, None));
        let sheet = restored.worksheet(0.into()).unwrap().unwrap();
        assert_eq!(
            sheet.cell(reference(3, 0)).unwrap().unwrap().value(),
            &Value::FormulaCache(FormulaCache::Number(3.))
        );
    }
}
