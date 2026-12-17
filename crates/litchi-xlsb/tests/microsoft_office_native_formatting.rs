//! Native styles, rich strings and merge lifecycle; no rendering or evaluation.
use litchi_xlsb::Package;
fn native(name: &str) -> Vec<u8> {
    std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/microsoft-office/excel")
            .join(name),
    )
    .unwrap()
}
fn members(bytes: &[u8]) -> std::collections::BTreeMap<String, Vec<u8>> {
    let reader = litchi_opc::phys_pkg::OwnedPhysPkgReader::from_bytes(
        bytes.to_vec(),
        litchi_opc::SourceLimits::default(),
    )
    .unwrap();
    reader
        .member_names()
        .unwrap()
        .into_iter()
        .map(|name| {
            let bytes = reader.read_member(&name).unwrap();
            (name, bytes)
        })
        .collect()
}

use litchi_core::sheet::{Cell as _, CellValue};
use litchi_xlsb::merged_cells::MergedCell;
#[test]
fn native_merge_anchor_and_formats_resolve_the_binary_style_table() {
    let bytes = native("excel-values-formulas-chart.xlsb");
    let p = Package::from_bytes(&bytes).unwrap();
    let b = p.workbook().unwrap();
    let s = b.worksheet(1).unwrap();
    assert_eq!(
        b.merged_cell_ranges_by_name("Sheet2").unwrap(),
        [MergedCell::new(0, 0, 0, 2)]
    );
    let c = s.get_cell(0, 0).unwrap();
    assert_eq!(
        c.value(),
        &CellValue::String("Native workbook summary".into())
    );
    let f = b.style_for_cell(c).unwrap();
    let font = b.styles().get_font(f.font_id as usize).unwrap();
    assert_eq!(
        (&*font.name, font.size, font.bold, font.italic),
        ("Aptos Narrow", 12., true, false)
    );
    assert_eq!(
        f.alignment.as_ref().unwrap().horizontal,
        litchi_xlsb::package::styles::HorizontalAlignment::Center
    );
    let data = b.worksheet(0).unwrap();
    for (row, col, id) in [
        (12, 1, 14),
        (12, 2, 14),
        (13, 1, 18),
        (13, 2, 21),
        (14, 1, 9),
        (14, 2, 10),
    ] {
        assert_eq!(
            b.style_for_cell(data.get_cell(row, col).unwrap())
                .unwrap()
                .num_fmt_id,
            id
        );
    }
    assert!(p.to_bytes().unwrap() == bytes);
}
#[test]
fn native_rich_sst_runs_resolve_exact_font_changes() {
    let p = Package::from_bytes(&native("excel-metadata.xlsb")).unwrap();
    let b = p.workbook().unwrap();
    let s = b.worksheet(0).unwrap();
    let c = s.get_cell(1, 0).unwrap();
    assert_eq!(
        c.value(),
        &CellValue::String("RICH_TEXT_015 bold italic".into())
    );
    let strings = b
        .shared_strings()
        .iter()
        .filter(|s| s.text == "RICH_TEXT_015 bold italic")
        .collect::<Vec<_>>();
    assert_eq!(strings.len(), 1);
    let rich = strings[0];
    assert_eq!(
        rich.runs
            .iter()
            .map(|r| (r.character_index, r.font_id))
            .collect::<Vec<_>>(),
        [(14, 4), (18, 0), (19, 3)]
    );
    assert!(rich.phonetic.is_none());
    for (run, (bold, italic)) in
        rich.runs
            .iter()
            .zip([(true, false), (false, false), (false, true)])
    {
        let f = b.styles().get_font(run.font_id as usize).unwrap();
        assert_eq!(
            (&*f.name, f.size, f.bold, f.italic),
            ("Aptos Narrow", 12., bold, italic)
        );
    }
}
#[test]
fn building_plain_and_formatted_copies_of_native_text_keeps_distinct_sst_entries() {
    use litchi_xlsb::builder::{Builder, CellData, CellTextFormat, CellTextFormats, Worksheet};
    use std::sync::Arc;

    let original = Package::from_bytes(&native("excel-metadata.xlsb")).unwrap();
    let source = original.workbook().unwrap();
    let mut rich = source
        .shared_strings()
        .iter()
        .find(|s| s.text == "RICH_TEXT_015 bold italic")
        .unwrap()
        .clone();
    let mut builder = Builder::new();
    for run in &mut rich.runs {
        let font = source.styles().get_font(usize::from(run.font_id)).unwrap();
        run.font_id = u16::try_from(builder.styles_mut().intern_font(font.clone())).unwrap();
    }
    let mut sheet = Worksheet::new("Draft");
    sheet.set_cell(0, 0, rich.text.clone());
    sheet.set_cell(0, 1, rich.text.clone());
    builder.add_worksheet(sheet);
    builder.add_worksheet(Worksheet::new("Stream"));
    let changes = CellTextFormat {
        runs: Arc::from(rich.runs.clone()),
        ..Default::default()
    };
    let runs = CellTextFormats::from([((0, 0, 1), changes.clone()), ((1, 0, 0), changes)]);
    let package = builder
        .build_with_cell_text(
            |index| {
                let cell = CellData {
                    value: CellValue::String(rich.text.clone()),
                    style: 0,
                    formula_binary: None,
                    formula_flags: 0,
                };
                (index == 1).then(|| (0, 0, std::iter::once((0, 0, cell))))
            },
            runs,
        )
        .unwrap();
    let reopened = Package::from_bytes(&package.to_bytes().unwrap()).unwrap();
    let book = reopened.workbook().unwrap();
    assert_eq!(book.shared_strings().len(), 2);
    assert!(book.shared_strings()[0].runs.is_empty());
    assert_eq!(book.shared_strings()[1], rich);
    for (sheet, col, entry) in [(0, 0, 0), (0, 1, 1), (1, 0, 1)] {
        let sheet = book.worksheet(sheet).unwrap();
        let cell = sheet.get_cell(0, col).unwrap();
        assert_eq!(cell.shared_string_index(), Some(entry));
    }
    let plain = builder.build().unwrap();
    assert_eq!(plain.workbook().unwrap().shared_strings().len(), 1);
}

#[test]
fn pronunciation_is_shared_but_visibility_and_failed_builds_are_local() {
    use litchi_xlsb::builder::{Builder, CellTextFormat, CellTextFormats, Worksheet};
    use litchi_xlsb::package::SharedStringRun;
    use std::sync::Arc;

    let source =
        Package::from_bytes(include_bytes!("../../../test-data/ooxml/xlsb/51519.xlsb")).unwrap();
    let book = source.workbook().unwrap();
    let sample = &book.shared_strings()[1];
    let mut guide = sample.phonetic.clone().unwrap();
    let mut builder = Builder::new();
    let index = usize::from(guide.font_id);
    let font = book.styles().get_font(index).unwrap();
    let details = book.style_details().font(index).unwrap();
    let plain = builder.styles_mut().intern_font(font.clone());
    let source_id = builder
        .styles_mut()
        .intern_font_with_details(font.clone(), details);
    assert_ne!(plain, source_id);
    assert_eq!(plain, builder.styles_mut().intern_font(font.clone()));
    guide.font_id = u16::try_from(source_id).unwrap();
    let mut sheet = Worksheet::new("Readings");
    for column in 0..4 {
        sheet.set_cell(0, column, sample.text.clone());
    }
    builder.add_worksheet(sheet);
    let format = CellTextFormat {
        phonetic: Some(Arc::new(guide.clone())),
        ..Default::default()
    };
    let formats = CellTextFormats::from([
        ((0, 0, 1), format.clone()),
        (
            (0, 0, 2),
            CellTextFormat {
                show_phonetic: true,
                ..format.clone()
            },
        ),
        (
            (0, 0, 3),
            CellTextFormat {
                runs: Arc::from([SharedStringRun {
                    character_index: 1,
                    font_id: 0,
                }]),
                ..format
            },
        ),
    ]);
    let build = |builder: &mut Builder, formats| {
        builder.build_with_cell_text::<std::iter::Empty<_>>(|_| None, formats)
    };
    let bytes = build(&mut builder, formats.clone())
        .unwrap()
        .to_bytes()
        .unwrap();
    let package = Package::from_bytes(&bytes).unwrap();
    let result = package.workbook().unwrap();
    assert_eq!(result.shared_strings().len(), 3);
    assert_eq!(result.style_details().font(source_id).unwrap().charset, 128);
    assert_eq!(result.style_details().font(plain).unwrap().charset, 0);
    assert!(result.shared_strings()[0].phonetic.is_none());
    for item in &result.shared_strings()[1..] {
        assert_eq!(item.phonetic.as_ref(), Some(&guide));
    }
    assert_eq!(result.shared_strings()[2].runs[0].character_index, 1);
    let sheet = result.worksheet(0).unwrap();
    for (column, expected) in [(0, 0), (1, 1), (2, 1), (3, 2)] {
        let cell = sheet.get_cell(0, column).unwrap();
        assert_eq!(cell.shared_string_index(), Some(expected));
        assert_eq!(cell.show_phonetic(), column == 2);
    }
    for bad in 0..4 {
        let mut invalid = guide.clone();
        match bad {
            0 => invalid.font_id = u16::MAX,
            1 => invalid.runs[1].base_character_index = 0,
            2 => invalid.runs[1].base_character_count = 0,
            _ => invalid.text = "音🍁".into(),
        }
        let mut changed = formats.clone();
        changed.get_mut(&(0, 0, 2)).unwrap().phonetic = Some(Arc::new(invalid));
        assert!(build(&mut builder, changed).is_err());
        assert!(
            build(&mut builder, formats.clone())
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
    }
}

#[test]
fn native_merge_remove_create_overlap_refusal_and_inverse_preserve_cell_records() {
    let bytes = native("excel-values-formulas-chart.xlsb");
    let p = Package::from_bytes(&bytes).unwrap();
    let mut edit = p.edit().unwrap();
    assert_eq!(
        edit.unmerge_cells("Sheet2", MergedCell::new(0, 0, 0, 2))
            .unwrap(),
        Some(true)
    );
    assert_eq!(
        edit.merge_cells("Sheet2", MergedCell::new(9, 9, 0, 2))
            .unwrap(),
        Some(true)
    );
    assert!(
        matches!(edit.merge_cells("Sheet2",MergedCell::new(9,9,1,3)),Err(litchi_xlsb::package::PackageError::Refused(r)) if r.kind()==litchi_core::edit::RefusalKind::InvalidValue)
    );
    let commit = edit.commit().unwrap();
    let output = tempfile::NamedTempFile::with_suffix(".xlsb")
        .unwrap()
        .into_temp_path();
    commit.package().save(&output).unwrap();
    let after = std::fs::read(&output).unwrap();
    let read = Package::from_bytes(&after).unwrap();
    assert_eq!(
        read.workbook()
            .unwrap()
            .merged_cell_ranges_by_name("Sheet2")
            .unwrap(),
        [MergedCell::new(9, 9, 0, 2)]
    );
    let a = members(&bytes);
    let b = members(&after);
    let changed = a
        .iter()
        .filter(|(n, v)| b[*n] != **v)
        .map(|(n, _)| n.as_str())
        .collect::<Vec<_>>();
    assert_eq!(a.keys().collect::<Vec<_>>(), b.keys().collect::<Vec<_>>());
    assert_eq!(changed, ["xl/worksheets/sheet2.bin"]);
    let outside = |data: &[u8]| {
        litchi_xlsb::raw::Records::new(data, litchi_xlsb::raw::Limits::DEFAULT)
            .map(|r| r.unwrap())
            .filter(|r| r.kind().get() != 176)
            .map(|r| (r.kind().get(), r.payload().to_vec()))
            .collect::<Vec<_>>()
    };
    assert_eq!(
        outside(&a["xl/worksheets/sheet2.bin"]),
        outside(&b["xl/worksheets/sheet2.bin"])
    );
    assert!(
        read.apply(&commit.patch().inverse())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap()
            == bytes
    );
}
#[test]
fn native_rich_string_copy_preserves_run_fonts_and_other_parts() {
    use litchi_xlsb::cell_values::Reference;
    let bytes = native("excel-metadata.xlsb");
    let p = Package::from_bytes(&bytes).unwrap();
    let book = p.workbook().unwrap();
    let rich = book
        .shared_strings()
        .iter()
        .find(|s| s.text == "RICH_TEXT_015 bold italic")
        .unwrap()
        .clone();
    // This source cell is BrtCellIsst. The existing-cell setter owns only
    // BrtCellRString and must refuse a storage-family conversion atomically.
    let mut edit = p.edit_cell_values("Sheet1").unwrap();
    assert!(
        matches!(edit.set_rich_string(Reference::new(1, 0).unwrap(), rich.clone()),
        Err(litchi_xlsb::package::PackageError::Refused(r))
        if r.kind() == litchi_core::edit::RefusalKind::UnsupportedContent)
    );
    assert!(edit.commit().unwrap().package().to_bytes().unwrap() == bytes);
    let mut edit = p.edit().unwrap();
    edit.transfer_cell(
        book,
        0,
        Reference::new(1, 0).unwrap(),
        0,
        Reference::new(99, 25).unwrap(),
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    let output = tempfile::NamedTempFile::with_suffix(".xlsb")
        .unwrap()
        .into_temp_path();
    commit.package().save(&output).unwrap();
    let after = std::fs::read(&output).unwrap();
    let read = Package::from_bytes(&after).unwrap();
    let wb = read.workbook().unwrap();
    let sheet = wb.worksheet(0).unwrap();
    for (row, col) in [(1, 0), (99, 25)] {
        assert_eq!(
            sheet.get_cell(row, col).unwrap().value(),
            &CellValue::String(rich.text.clone())
        );
    }
    assert_eq!(wb.shared_strings(), book.shared_strings());
    assert_eq!(wb.styles().fonts, book.styles().fonts);
    let a = members(&bytes);
    let b = members(&after);
    assert_eq!(a.keys().collect::<Vec<_>>(), b.keys().collect::<Vec<_>>());
    let changed = a
        .iter()
        .filter(|(n, v)| b[*n] != **v)
        .map(|(n, _)| n.as_str())
        .collect::<Vec<_>>();
    assert_eq!(
        changed,
        [
            "xl/sharedStrings.bin",
            "xl/worksheets/binaryIndex1.bin",
            "xl/worksheets/sheet1.bin"
        ]
    );
    assert!(
        read.apply(&commit.patch().inverse())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap()
            == bytes
    );
    assert!(p.to_bytes().unwrap() == bytes);
}
