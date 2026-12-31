//! Worksheet insertions, deletions and shifts through the command channel.
#![cfg(feature = "xlsb")]

#[path = "xlsb_grid/groups.rs"]
mod groups;

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Code, File, ItemResult, Key, Props, props};

fn new() -> File {
    litchi_ops::create(FileFormat::Xlsb).unwrap()
}

fn add(
    kind: &'static str,
    index: Option<i32>,
    props: impl litchi_ops::IntoProps<'static>,
) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/Sheet1".into());
    item.kind = Some(kind.into());
    item.index = index;
    item.props = Some(Props::from_props(props).unwrap());
    item
}

fn read(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

fn text(file: &File, path: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .map(|s| s.into_owned())
}

#[test]
fn insert_both_axes_preserves_styles_formulas_and_history() {
    let seed = new()
        .set(
            "/Sheet1/B2",
            props! {Key::wire("value")=>"kept",Key::wire("font.bold")=>true},
        )
        .unwrap()
        .set("/Sheet1/C3", props! {Key::wire("formula")=>"$B2+B$2"})
        .unwrap()
        .set("/Sheet1/col[B]", props! {Key::wire("width")=>24})
        .unwrap();
    let before = seed.to_bytes().unwrap();
    let edit=seed.batch([
        add("row",Some(1),props!{Key::wire("cols")=>3,Key::wire("height")=>"21pt",Key::wire("hidden")=>true}),
        add("column",None,props!{Key::wire("hidden")=>true,Key::wire("width")=>14,Key::wire("name")=>"B"}),
    ],BatchMode::Atomic).unwrap();
    let file = litchi_ops::open_bytes(edit.file().to_bytes().unwrap()).unwrap();
    for (path, key, want) in [
        ("row[2]", "height", "21pt"),
        ("row[2]", "hidden", "true"),
        ("col[B]", "width", "14"),
        ("col[B]", "hidden", "true"),
        ("col[C]", "width", "24"),
        ("C3", "font.bold", "true"),
        ("D4", "formula", "($C3+C$3)"),
    ] {
        assert_eq!(
            read(&file, &format!("/Sheet1/{path}"), key).as_deref(),
            Some(want),
            "{path} {key}"
        );
    }
    assert_eq!(text(&file, "/Sheet1/C3").as_deref(), Some("kept"));
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
}

#[test]
fn repeated_and_adjacent_insertions_match_individual_edits() {
    for kind in ["row", "col"] {
        let key = if kind == "row" { "height" } else { "width" };
        for indices in [
            [None, None, None],
            [Some(1), Some(1), Some(1)],
            [Some(0), Some(1), Some(2)],
        ] {
            let seed = new()
                .set("/Sheet1/C4", props! {Key::wire("value")=>"end"})
                .unwrap();
            let items = indices
                .into_iter()
                .enumerate()
                .map(|(i, n)| add(kind, n, props! {Key::wire(key)=>15+i as i32}))
                .collect::<Vec<_>>();
            let individual = items.iter().fold(seed.clone(), |file, item| {
                file.apply(item.clone()).unwrap().file().clone()
            });
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let group = seed.batch(items.clone(), mode).unwrap();
                assert_eq!(group.diagnostics().commits(), 1);
                assert_eq!(
                    individual.to_bytes().unwrap(),
                    group.file().to_bytes().unwrap(),
                    "{kind} at {indices:?}"
                );
            }
        }
    }
}

#[test]
fn warning_skips_only_an_unsupported_property() {
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (name, v) in [("WiDtH", "2cm"), ("extraneous", "1")] {
        for props in [
            props! {Key::wire(name)=>v,Key::wire("hidden")=>true},
            props! {Key::wire("hidden")=>true,Key::wire(name)=>v},
        ] {
            let item = add("column", Some(1), props);
            let one = new().apply_with(item.clone(), &warn).unwrap();
            assert_eq!(one.value().warnings[0].property_wire(), Some(name));
            assert_eq!(
                read(one.file(), "/Sheet1/col[B]", "hidden").as_deref(),
                Some("true")
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = new()
                    .batch_with([item.clone(), item.clone()], &warn.mode(mode))
                    .unwrap();
                assert!(batch.value().iter().all(|r|matches!(r,ItemResult::Applied(a) if a.changed && a.warnings[0].property_wire()==Some(name))));
                assert_eq!(
                    read(batch.file(), "/Sheet1/col[C]", "hidden").as_deref(),
                    Some("true")
                );
            }
        }
    }
    let invalid = add(
        "row",
        Some(0),
        props! {Key::wire("height")=>-1,Key::wire("hidden")=>true},
    );
    assert_eq!(
        new().apply_with(invalid.clone(), &warn).unwrap_err().code(),
        Code::InvalidValue
    );
    let items = [add("row", Some(0), Props::new()), invalid];
    assert_eq!(
        new().batch_with(items.clone(), &warn).unwrap_err().item(),
        Some(1)
    );
    let best = new()
        .batch_with(items, &warn.mode(BatchMode::BestEffort))
        .unwrap();
    assert!(matches!(&best.value()[1],ItemResult::Failed(e) if e.code()==Code::InvalidValue));
    assert!(
        new()
            .apply(add("column", Some(1), props! {Key::wire("name")=>"C"}))
            .is_err()
    );
    assert!(
        new()
            .apply(add(
                "row",
                Some(1),
                props! {Key::wire("hidden")=>true,Key::wire("Hidden")=>false}
            ))
            .is_err()
    );
}

#[test]
fn tables_names_and_freeze_move_together_or_stay_put() {
    let seed = new().apply(add("table",None,props!{
        Key::wire("range")=>"B2:C5",Key::wire("name")=>"Sales",Key::wire("columns")=>"Price,Quantity"
    })).unwrap().file().set("/Sheet1",props!{Key::wire("printArea")=>"A1:F9",Key::wire("freeze")=>"B2"}).unwrap();
    let before = seed.to_bytes().unwrap();
    let inserted = seed
        .batch(
            [
                add("row", Some(0), Props::new()),
                add("col", Some(0), Props::new()),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    let file = inserted.file();
    assert_eq!(
        read(file, "/Sheet1/table[1]", "ref").as_deref(),
        Some("C3:D6")
    );
    assert_eq!(text(file, "/Sheet1/C3").as_deref(), Some("Price"));
    assert_eq!(read(file, "/Sheet1", "freeze").as_deref(), Some("C3"));
    assert_eq!(
        read(file, "/Sheet1", "printArea").as_deref(),
        Some("B2:G10")
    );
    let invalid = seed
        .batch(
            [
                add("row", Some(0), Props::new()),
                add("row", Some(3), Props::new()),
            ],
            BatchMode::Atomic,
        )
        .unwrap_err();
    assert_eq!(invalid.item(), Some(1));
    assert!(invalid.message().contains("split a table"), "{invalid}");
    assert_eq!(before, seed.to_bytes().unwrap());
}

#[test]
fn cross_sheet_references_and_formula_groups_move_without_touching_other_sheets() {
    use litchi_xlsb::builder::{Builder, Worksheet};
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_cell(1, 1, 5.);
    sheet.set_array_formula(3, 2, 4, 2, "$B$2").unwrap();
    sheet.set_shared_formula(4, 4, 5, 4, "$B$2").unwrap();
    let mut other = Worksheet::new("Other");
    other.set_cell_formula_binary(
        0,
        0,
        litchi_core::sheet::CellValue::Float(5.),
        litchi_xlsb::formula::ParsedFormula {
            rgce: litchi_xlsb::named_ranges::area3d_formula(0, 1, 2, 1, 1).unwrap(),
            rgcb: Vec::new(),
        },
        true,
        0,
    );
    let mut book = Builder::new();
    book.add_worksheet(sheet);
    book.add_worksheet(other);
    let seed = litchi_ops::open_bytes(book.build().unwrap().to_bytes().unwrap()).unwrap();
    let inserted = seed
        .batch(
            [
                add("row", Some(1), Props::new()),
                add("column", Some(1), Props::new()),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    let file = litchi_ops::open_bytes(inserted.file().to_bytes().unwrap()).unwrap();
    let formula = read(&file, "/Other/A1", "formula").unwrap();
    assert!(formula.contains("$C$3:$C$4"), "{formula}");
    for addr in ["D5", "F6", "F7"] {
        let formula = read(&file, &format!("/Sheet1/{addr}"), "formula").unwrap();
        assert!(formula.contains("$C$3"), "{addr}: {formula}");
    }
    assert!(seed.apply(add("row", Some(4), Props::new())).is_err());
}

#[test]
fn deleting_rows_and_columns_contracts_areas_and_invalidates_points() {
    let file = new()
        .set("/Sheet1/B2", props! {Key::wire("value")=>"gone"})
        .unwrap()
        .set("/Sheet1/D4", props! {Key::wire("value")=>"kept"})
        .unwrap()
        .set("/Sheet1/A1", props! {Key::wire("formula")=>"$B$2"})
        .unwrap()
        .set("/Sheet1/A2", props! {Key::wire("formula")=>"SUM(B1:D4)"})
        .unwrap();
    let cols = file.remove("/Sheet1/B:C").unwrap();
    assert_eq!(
        read(&cols, "/Sheet1/A1", "formula").as_deref(),
        Some("#REF!")
    );
    assert_eq!(
        read(&cols, "/Sheet1/A2", "formula").as_deref(),
        Some("SUM(B1:B4)")
    );
    let rows = cols.remove("/Sheet1/row[3]").unwrap();
    assert_eq!(text(&rows, "/Sheet1/B3").as_deref(), Some("kept"));
    assert_eq!(
        read(&rows, "/Sheet1/A2", "formula").as_deref(),
        Some("SUM(B1:B3)")
    );
    assert!(file.remove("/Sheet1/row[300]").is_err());
}

#[test]
fn moving_lines_reorders_records_and_preserves_their_targets() {
    let seed = new()
        .set("/Sheet1/A1", props! {Key::wire("value")=>"a"})
        .unwrap()
        .set("/Sheet1/B2", props! {Key::wire("value")=>"b"})
        .unwrap()
        .set("/Sheet1/C3", props! {Key::wire("value")=>"c"})
        .unwrap()
        .set("/Sheet1/D4", props! {Key::wire("formula")=>"B2"})
        .unwrap()
        .set("/Sheet1/row[2]", props! {Key::wire("height")=>"24pt"})
        .unwrap()
        .set("/Sheet1/col[B]", props! {Key::wire("width")=>15})
        .unwrap();
    for placement in [
        litchi_ops::Placement::End,
        litchi_ops::Placement::inside("/Sheet1").unwrap(),
        litchi_ops::Placement::inside_at("/sheet[1]", litchi_core::Position::new(3)).unwrap(),
    ] {
        let tail = seed.move_to("/Sheet1/row[2]", placement).unwrap();
        assert_eq!(text(&tail, "/Sheet1/B4").as_deref(), Some("b"));
    }
    let rows = seed.move_to("/Sheet1/row[2]", 2usize).unwrap();
    let file = rows
        .move_to("/Sheet1/col[B]", litchi_ops::Placement::Start)
        .unwrap();
    assert_eq!(text(&file, "/Sheet1/A3").as_deref(), Some("b"));
    assert_eq!(text(&file, "/Sheet1/B1").as_deref(), Some("a"));
    assert_eq!(text(&file, "/Sheet1/C2").as_deref(), Some("c"));
    assert_eq!(
        read(&file, "/Sheet1/row[3]", "height").as_deref(),
        Some("24pt")
    );
    assert_eq!(
        read(&file, "/Sheet1/col[A]", "width").as_deref(),
        Some("15")
    );
    assert_eq!(read(&file, "/Sheet1/D4", "formula").as_deref(), Some("A3"));
}

#[test]
fn empty_grid_has_no_movable_lines_or_phantom_used_range() {
    for (kind, step) in [("row", "row[1]"), ("column", "col[A]")] {
        let path = format!("/Sheet1/{step}");
        assert_eq!(
            new().move_to(path.as_str(), 1usize).unwrap_err().code(),
            Code::NotFound
        );
        let added = new().apply(add(kind, Some(0), Props::new())).unwrap();
        let absent = if kind == "row" {
            "/Sheet1/row[2]"
        } else {
            "/Sheet1/col[B]"
        };
        assert_eq!(
            added.file().remove(absent).unwrap_err().code(),
            Code::NotFound
        );
    }
}

fn patch_part(bytes: &[u8], part: &str, change: impl FnOnce(&[u8]) -> Vec<u8>) -> File {
    use litchi_opc::{OpcPackage, PackURI, PackageWriter};
    let mut opc = OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let part = opc.get_part_mut(&PackURI::new(part).unwrap()).unwrap();
    let new = change(part.blob());
    part.set_blob(new);
    litchi_ops::open_bytes(PackageWriter::to_bytes(&opc).unwrap()).unwrap()
}

#[test]
fn linked_drawings_on_other_sheets_block_all_grid_edits() {
    let bytes = include_bytes!("../../../test-data/poi/test-data/spreadsheet/WithTextBox.xlsb");
    let name = "/xl/drawings/drawing1.xml";
    for attr in ["textlink", "fmlaLink", "linkedCell", "listFillRange"] {
        let book = patch_part(bytes, name, |data| {
            String::from_utf8(data.to_vec())
                .unwrap()
                .replace("textlink=\"\"", &format!("{attr}=\"Sheet2!$B$2\""))
                .into_bytes()
        });
        let mut insert = add("row", Some(0), Props::new());
        insert.parent = Some("/Sheet2".into());
        for err in [
            book.apply(insert).unwrap_err(),
            book.remove("/Sheet2/row[2]").unwrap_err(),
            book.move_to("/Sheet2/row[2]", 2usize).unwrap_err(),
        ] {
            assert_eq!(err.code(), Code::UnsupportedCapability);
            assert!(err.message().contains(name), "{err}");
        }
    }
}

#[test]
fn shape_links_block_grid_edits_only_if_their_cells_move() {
    use litchi_opc::{OpcPackage, PackURI, PackageWriter};
    const LINK: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
    let bytes = include_bytes!("../../../test-data/poi/test-data/spreadsheet/WithTextBox.xlsb");
    let name = "/xl/drawings/drawing1.xml";
    for (target, moves) in [
        ("#Sheet2!B2", true),
        ("#Sheet1!B2", false),
        ("#Spot", false),
        ("https://example.com/#Sheet2!B2", false),
    ] {
        let mut opc = OpcPackage::from_bytes(bytes, Default::default()).unwrap();
        let rels = opc
            .get_part_mut(&PackURI::new(name).unwrap())
            .unwrap()
            .rels_mut();
        rels.get_or_add_ext_rel(LINK, target);
        let book = litchi_ops::open_bytes(PackageWriter::to_bytes(&opc).unwrap())
            .unwrap()
            .set("/Sheet2/B2", props! {Key::wire("value") => "here"})
            .unwrap();
        let mut insert = add("row", Some(0), Props::new());
        insert.parent = Some("/Sheet2".into());
        for result in [
            book.apply(insert).map(|_| ()),
            book.remove("/Sheet2/row[2]").map(|_| ()),
            book.move_to("/Sheet2/row[2]", 2usize).map(|_| ()),
        ] {
            if moves {
                let err = result.unwrap_err();
                assert_eq!(err.code(), Code::UnsupportedCapability);
                assert!(
                    err.message().contains(name) && err.message().contains(target),
                    "{err}"
                );
            } else {
                result.unwrap();
            }
        }
    }
}

#[test]
fn cell_links_block_grid_edits_only_if_their_cells_move() {
    let book = new()
        .set(
            "/Sheet1/A1",
            props! {Key::wire("value") => "go", Key::wire("link") => "#Sheet1!B5"},
        )
        .unwrap();
    book.apply(add("row", Some(5), Props::new())).unwrap();
    book.apply(add("column", Some(2), Props::new())).unwrap();
    let error = book
        .apply(add("row", Some(2), Props::new()))
        .map(|_| ())
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
    assert!(error.message().contains("Sheet1!B5"), "{error}");
}

#[cfg(feature = "eval")]
#[test]
fn deletion_updates_direct_and_indirect_results_even_without_calc_properties() {
    use litchi_core::sheet::CellValue;
    use litchi_xlsb::builder::{Builder, Worksheet};
    use litchi_xlsb::formula::ParsedFormula;
    use litchi_xlsb::raw::{Limits, Records, kind};
    let mut book = Builder::new();
    let mut data = Worksheet::new("Sheet1");
    data.set_cell(1, 1, 42.);
    book.add_worksheet(data);
    let mut other = Worksheet::new("Other");
    // PtgRef3d to Sheet1!B2, followed in another cell by a local reference to A1.
    for (row, tokens) in [
        vec![0x5a, 2, 0, 1, 0, 0, 0, 1, 0],
        vec![0x44, 0, 0, 0, 0, 0, 0],
    ]
    .into_iter()
    .enumerate()
    {
        other.set_cell_formula_binary(
            row as u32,
            0,
            CellValue::Float(42.),
            ParsedFormula {
                rgce: tokens,
                rgcb: vec![],
            },
            false,
            0,
        );
    }
    book.add_worksheet(other);
    let bytes = book.build().unwrap().to_bytes().unwrap();
    let part = "/xl/workbook.bin";
    for omit in [true, false] {
        let file = patch_part(&bytes, part, |raw| {
            let mut out = raw.to_vec();
            let mut records = Records::new(raw, Limits::DEFAULT);
            while let Some(r) = records.next() {
                let r = r.unwrap();
                if r.kind() == kind::CALC_PROP && omit {
                    out.drain(r.offset()..records.offset());
                }
            }
            out
        });
        let edited = file.remove("/Sheet1/row[2]").unwrap().to_bytes().unwrap();
        let after = litchi_ops::open_bytes(edited.clone()).unwrap();
        for path in ["/Other/A1", "/Other/A2"] {
            assert_eq!(read(&after, path, "cachedValue").as_deref(), Some("#REF!"));
            assert_eq!(
                after.evaluate(path, &Default::default()).unwrap().value(),
                &litchi_ops::calc::Value::Error(litchi_ops::calc::ErrorValue::Ref)
            );
        }
        let opc = litchi_opc::OpcPackage::from_bytes(&edited, Default::default()).unwrap();
        let part = opc
            .get_part(&litchi_opc::PackURI::new(part).unwrap())
            .unwrap();
        let calc = Records::new(part.blob(), Limits::DEFAULT)
            .flatten()
            .find(|r| r.kind() == kind::CALC_PROP)
            .unwrap();
        assert_ne!(calc.payload()[24] & 1, 0);
    }
}

#[test]
fn opaque_records_are_refused_in_every_grid_stream() {
    use litchi_xlsb::raw::{Encoder, Kind, Limits, Records, kind};
    let file = new()
        .set("/Sheet1/B2", props! {Key::wire("value")=>"kept"})
        .unwrap();
    let sheet = "/xl/worksheets/sheet1.bin";
    for (part, before, wrap) in [
        (sheet, kind::END_SHEET_DATA, None),
        (sheet, kind::END_SHEET, Some((kind::AC_BEGIN, kind::AC_END))),
        ("/xl/workbook.bin", kind::END_BOOK, None),
    ] {
        let file = patch_part(&file.to_bytes().unwrap(), part, |data| {
            let cut = Records::new(data, Limits::DEFAULT)
                .flatten()
                .find(|r| r.kind() == before)
                .unwrap()
                .offset();
            let mut out = data[..cut].to_vec();
            let mut writer = Encoder::new(&mut out, Limits::DEFAULT);
            if let Some((start, _)) = wrap {
                writer.write_record(start, &[1, 0, 2, 16, 0, 128]).unwrap();
            }
            writer
                .write_record(Kind::new(7000).unwrap(), &[2, 0, 0, 0, 1, 0, 0, 0])
                .unwrap();
            if let Some((_, end)) = wrap {
                writer.write_record(end, &[]).unwrap();
            }
            out.extend_from_slice(&data[cut..]);
            out
        });
        let error = file.apply(add("row", Some(0), Props::new())).unwrap_err();
        assert!(
            error.message().contains("7000") && error.message().contains(part),
            "{error}"
        );
    }
}

#[test]
fn excel_sparkline_identifier_is_preserved_when_the_destination_moves() {
    use litchi_xlsb::raw::{Encoder, Kind, Limits, Records, kind};
    let sheet = "/xl/worksheets/sheet1.bin";
    let file = new()
        .apply(add(
            "sparkline",
            None,
            props! {Key::wire("location")=>"D2",Key::wire("dataRange")=>"B2:B4"},
        ))
        .unwrap();
    let mut id = Vec::new();
    let mut writer = Encoder::new(&mut id, Limits::DEFAULT);
    writer
        .write_record(kind::AC_BEGIN, &[1, 0, 2, 16, 0, 128])
        .unwrap();
    writer
        .write_record(Kind::new(3072).unwrap(), &[7; 16])
        .unwrap();
    writer.write_record(kind::AC_END, &[]).unwrap();
    let seed = patch_part(&file.file().to_bytes().unwrap(), sheet, |data| {
        let at = Records::new(data, Limits::DEFAULT)
            .flatten()
            .find(|r| r.kind() == kind::BEGIN_SPARKLINE_GROUP)
            .unwrap()
            .offset();
        [&data[..at], &id, &data[at..]].concat()
    });
    let after = seed.apply(add("row", Some(0), Props::new())).unwrap();
    assert_eq!(
        read(after.file(), "/Sheet1/sparkline[1]", "location").as_deref(),
        Some("D3")
    );
    let opc =
        litchi_opc::OpcPackage::from_bytes(&after.file().to_bytes().unwrap(), Default::default())
            .unwrap();
    assert!(
        opc.get_part(&litchi_opc::PackURI::new(sheet).unwrap())
            .unwrap()
            .blob()
            .windows(id.len())
            .any(|b| b == id)
    );
}

#[test]
fn incompatible_insertions_preserve_both_adjacent_runs() {
    for kind in ["row", "column"] {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            for indices in [[0, 1, 2, 7, 8, 9], [0, 0, 0, 1, 1, 1]] {
                let items = indices.map(|i| add(kind, Some(i), Props::new()));
                let batch = new().batch(items, mode).unwrap();
                assert_eq!(batch.diagnostics().commits(), 2, "{kind} {indices:?}");
            }
            let items = (0..7).map(|i| {
                add(
                    kind,
                    Some(i),
                    if i == 3 {
                        Props::from_wire([("eXtra", 1)])
                    } else {
                        Props::new()
                    },
                )
            });
            let batch = new()
                .batch_with(
                    items,
                    &Options::new().unsupported(Unsupported::Warn).mode(mode),
                )
                .unwrap();
            assert_eq!(batch.diagnostics().commits(), 3);
            assert!(
                matches!(&batch.value()[3],ItemResult::Applied(a) if a.warnings[0].property_wire()==Some("eXtra"))
            );
        }
    }
}

#[test]
fn a_grid_overflow_keeps_the_valid_prefix_grouped() {
    let seed = new()
        .set("/Sheet1/XFB1", props! {Key::wire("value")=>"edge"})
        .unwrap();
    let items =
        [15, 16, 17].map(|width| add("column", Some(0), props! {Key::wire("width")=>width}));
    assert_eq!(
        seed.batch(items.clone(), BatchMode::Atomic)
            .unwrap_err()
            .item(),
        Some(2)
    );
    let best = seed.batch(items, BatchMode::BestEffort).unwrap();
    assert!(matches!(&best.value()[2], ItemResult::Failed(_)));
    assert_eq!(best.diagnostics().commits(), 1);
    assert_eq!(
        read(best.file(), "/Sheet1/col[A]", "width").as_deref(),
        Some("16")
    );
    assert_eq!(text(best.file(), "/Sheet1/XFD1").as_deref(), Some("edge"));
}

#[test]
fn named_column_obstacle_reports_table_and_can_skip_only_the_name() {
    let book=new().apply(add("table",None,props!{Key::wire("name")=>"Sales",Key::wire("range")=>"C3:D6",Key::wire("columns")=>"Price,Quantity"})).unwrap();
    for props in [
        props! {Key::wire("nAmE")=>"D",Key::wire("HiDdEn")=>true},
        props! {Key::wire("HiDdEn")=>true,Key::wire("nAmE")=>"D"},
    ] {
        let item = add("column", None, props);
        let err = book.file().apply(item.clone()).unwrap_err();
        assert_eq!(err.property_wire(), Some("nAmE"));
        for word in ["Sales", "C3:D6", "Sheet1"] {
            assert!(err.message().contains(word), "{err}");
        }
        let warn = Options::new().unsupported(Unsupported::Warn);
        let one = book.file().apply_with(item.clone(), &warn).unwrap();
        assert_eq!(
            read(one.file(), "/Sheet1/col[E]", "hidden").as_deref(),
            Some("true")
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = book
                .file()
                .batch_with([item.clone()], &warn.mode(mode))
                .unwrap();
            assert!(
                matches!(&result.value()[0],ItemResult::Applied(a) if a.warnings[0].property_wire()==Some("nAmE"))
            );
            assert_eq!(
                read(result.file(), "/Sheet1/col[E]", "hidden").as_deref(),
                Some("true")
            );
        }
        let mut conflict = item;
        conflict.index = Some(1);
        let err = book.file().apply_with(conflict, &warn).unwrap_err();
        assert_eq!(err.code(), Code::InvalidArgument);
        assert_eq!(err.property_wire(), Some("nAmE"));
    }
}

#[test]
fn move_refusal_names_the_filter_and_its_location() {
    let seed = new()
        .apply(add(
            "autofilter",
            None,
            props! {Key::wire("range")=>"C3:D4"},
        ))
        .unwrap();
    let err = seed.file().move_to("/Sheet1/row[2]", 2usize).unwrap_err();
    assert!(
        err.message()
            .contains("cannot split an auto-filter at Sheet1!C3:D4"),
        "{err}"
    );
}

#[test]
fn a_stored_getting_data_error_is_not_a_missing_result() {
    use litchi_core::sheet::CellValue;
    use litchi_xlsb::{
        builder::{Builder, Worksheet},
        formula::ParsedFormula,
    };
    let mut book = Builder::new();
    let mut sheet = Worksheet::new("Sheet1");
    sheet.set_cell_formula_binary(
        0,
        0,
        CellValue::Error("#GETTING_DATA".to_owned()),
        ParsedFormula {
            rgce: vec![0x1e, 23, 0],
            rgcb: vec![],
        },
        true,
        0,
    );
    book.add_worksheet(sheet);
    let file = litchi_ops::open_bytes(book.build().unwrap().to_bytes().unwrap()).unwrap();
    assert_eq!(
        read(&file, "/Sheet1/A1", "cachedValue").as_deref(),
        Some("#GETTING_DATA")
    );
    assert_eq!(
        read(&file, "/Sheet1/A1", "evaluated").as_deref(),
        Some("true")
    );
}

#[test]
fn pivot_tables_block_grid_edits_on_every_sheet() {
    let book = new();
    let book = book
        .edit(|tx| {
            for (at, value) in [("A1", "Region"), ("B1", "Amount"), ("A2", "West")] {
                tx.set(
                    format!("/Sheet1/{at}").as_str(),
                    props! {Key::wire("value") => value},
                )?;
            }
            tx.set("/Sheet1/B2", props! {Key::wire("value") => 10})?;
            tx.add(
                "/",
                litchi_ops::NewNode::wire("sheet").prop(Key::wire("name"), "Other"),
            )?;
            tx.set("/Other/A1", props! {Key::wire("value") => 1})?;
            tx.add(
                "/Sheet1",
                litchi_ops::NewNode::wire("pivottable")
                    .prop(Key::wire("name"), "RevenueWest")
                    .prop(Key::wire("source"), "A1:B2")
                    .prop(Key::wire("rows"), "Region")
                    .prop(Key::wire("values"), "Amount"),
            )?;
            Ok(())
        })
        .unwrap()
        .into_file();
    for sheet in ["Sheet1", "Other"] {
        let mut insert = add("row", Some(0), Props::new());
        insert.parent = Some(format!("/{sheet}").into());
        for err in [
            book.apply(insert).unwrap_err(),
            book.remove(format!("/{sheet}/row[1]").as_str())
                .unwrap_err(),
            book.move_to(format!("/{sheet}/row[1]").as_str(), 1usize)
                .unwrap_err(),
        ] {
            assert_eq!(err.code(), Code::UnsupportedCapability);
            for word in ["pivot table \"RevenueWest\"", "Sheet1"] {
                assert!(err.message().contains(word), "{err}");
            }
        }
    }
}

#[test]
fn deleting_lines_respects_whole_array_and_what_if_ranges() {
    use litchi_xlsb::builder::{Builder, Worksheet};
    let mut data = Worksheet::new("Data");
    data.set_array_formula(0, 9, 4, 10, "A1:A5*2").unwrap();
    data.set_cell(5, 11, 77.);
    let mut book = Builder::new();
    book.add_worksheet(data);
    let file = litchi_ops::open_bytes(book.build().unwrap().to_bytes().unwrap()).unwrap();
    for path in ["/Data/row[2]", "/Data/col[J]", "/Data/2:5", "/Data/K:L"] {
        let error = file.remove(path).unwrap_err();
        assert!(
            error.message().contains("edit the entire array J1:K5"),
            "{error}"
        );
    }
    for (path, moved) in [("/Data/1:5", "/Data/L1"), ("/Data/J:K", "/Data/J6")] {
        let edited = file.remove(path).unwrap();
        assert_eq!(text(&edited, moved).as_deref(), Some("77"));
    }
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/excel/excel-formula-owners.xlsb");
    let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let err = file.remove("/sheet[1]/col[N]").unwrap_err();
    assert!(
        err.message()
            .contains("edit the entire what-if table M4:P7"),
        "{err}"
    );
    let changed = file.remove("/sheet[1]/M:P").unwrap();
    // Deleting the table must not expand the unrelated shared column D.
    let worksheet = |data: &[u8]| {
        litchi_xlsb::Package::from_bytes(data)
            .unwrap()
            .workbook()
            .unwrap()
            .cell_values(0)
            .unwrap()
    };
    let old = worksheet(bytes);
    let new = worksheet(&changed.to_bytes().unwrap());
    for row in [4, 5, 67, 68, 102] {
        let at = litchi_xlsb::cell_values::Reference::new(row, 3).unwrap();
        assert_eq!(old.cell(at).unwrap(), new.cell(at).unwrap());
    }
    assert_eq!(text(&changed, "/sheet[1]/M4").as_deref(), Some("(empty)"));
    assert_eq!(text(&changed, "/sheet[1]/J5").as_deref(), Some("9"));
}

#[test]
fn a_deleted_band_can_cut_a_shared_group_larger_than_a_byte_count() {
    use litchi_xlsb::builder::{Builder, Worksheet};
    let mut sheet = Worksheet::new("Data");
    sheet.set_shared_formula(0, 1, 300, 1, "A1+1").unwrap();
    sheet.set_array_formula(0, 3, 300, 3, "A1:A301*2").unwrap();
    let mut book = Builder::new();
    book.add_worksheet(sheet);
    let file = litchi_ops::open_bytes(book.build().unwrap().to_bytes().unwrap()).unwrap();
    let first = file.remove("/Data/B1").unwrap();
    assert_eq!(
        read(&first, "/Data/B301", "formula").as_deref(),
        Some("(A301+1)")
    );
    let error = file.remove("/Data/D1:D256").unwrap_err();
    assert!(error.message().contains("D1:D301"));
    let without = file.remove("/Data/D1:D301").unwrap();
    let shifted = without.remove("/Data/1:2").unwrap();
    assert_eq!(
        read(&shifted, "/Data/B299", "formula").as_deref(),
        Some("(A299+1)")
    );
}
