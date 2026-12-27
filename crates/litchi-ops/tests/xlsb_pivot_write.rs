//! Saved worksheet results and reversible XLSB report edits.
#![cfg(feature = "xlsb")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, Key, NewNode, OpenOptions, SourceMode, batch, props};

fn source() -> File {
    let file = litchi_ops::create(FileFormat::Xlsb).unwrap();
    file.edit(|tx| {
        for (at, value) in [
            ("A1", "Region"),
            ("B1", "Year"),
            ("C1", "Amount"),
            ("D1", "Channel"),
            ("A2", "West"),
            ("A3", "East"),
            ("A4", "WEST"),
            ("D2", "Web"),
            ("D3", "Store"),
        ] {
            tx.set(
                format!("/Sheet1/{at}").as_str(),
                props! {Key::wire("value")=>value},
            )?;
        }
        for (at, value) in [
            ("B2", 2020),
            ("B3", 2021),
            ("B4", 2021),
            ("C2", 10),
            ("C3", 40),
            ("C4", 20),
        ] {
            tx.set(
                format!("/Sheet1/{at}").as_str(),
                props! {Key::wire("value")=>value},
            )?;
        }
        Ok(())
    })
    .unwrap()
    .into_file()
}

fn pivot() -> NewNode<'static> {
    NewNode::wire("pivottable")
        .prop(Key::wire("src"), "A1:D4")
        .prop(Key::wire("rowFields"), "Region")
        .prop(Key::wire("values"), "Amount")
}
fn prop(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap_or_else(|| panic!("missing {key} at {path}"))
        .value()
        .to_string()
}
const FIRST: &str = "/Sheet1/pivottable[1]";
const SECOND: &str = "/Sheet1/pivottable[2]";
fn reports() -> File {
    let file = source();
    let edit = file
        .edit(|tx| {
            tx.add(
                "/Sheet1",
                pivot()
                    .prop(Key::wire("col"), "Year")
                    .prop(Key::wire("filter"), "Channel"),
            )?;
            tx.add(
                "/Sheet1",
                pivot()
                    .prop(Key::wire("pos"), "F10")
                    .prop(Key::wire("aggregate"), "avg"),
            )?;
            Ok(())
        })
        .unwrap();
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    edit.into_file()
}

#[test]
fn saved_output_shares_cache_and_preserves_source() {
    let bytes = reports().to_bytes().unwrap();
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let f = litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
            .unwrap();
        assert_eq!(prop(&f, FIRST, "cacheId"), prop(&f, SECOND, "cacheId"));
        assert_eq!(prop(&f, FIRST, "location"), "F3:I7");
        assert_eq!(prop(&f, FIRST, "filters"), "Channel");
        assert_eq!(prop(&f, SECOND, "values"), "Amount:avg");
        for (at, value) in [
            ("A4", "WEST"),
            ("F1", "Channel"),
            ("G1", "(All)"),
            ("F5", "East"),
            ("I6", "30"),
            ("I7", "70"),
            ("G12", "15"),
        ] {
            assert_eq!(prop(&f, &format!("/Sheet1/{at}"), "display"), value, "{at}");
        }
    }
}

#[test]
fn unsupported_grouping_is_skippable_but_invalid_fields_fail() {
    let file = source();
    for options in [
        r#""values":"Amount,Amount:max","aggregate":"avg""#,
        r#""aggregate":"avg","values":"Amount,Amount:max""#,
    ] {
        let json = format!(
            r#"[{{"command":"add","parent":"/Sheet1","type":"pivot","props":{{"source":"A1:D4","row":"Region","CoLs":"Year:quarter",{options}}}}}]"#
        );
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let err = file.apply(&items[0]).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("CoLs"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = batch::Options::new()
                .mode(mode)
                .unsupported(batch::Unsupported::Warn);
            let commit = file.batch_with(&items, &options).unwrap();
            let litchi_ops::ItemResult::Applied(result) = &commit.value()[0] else {
                panic!("pivot failed")
            };
            assert_eq!(result.warnings[0].property_wire(), Some("CoLs"));
            assert_eq!(
                prop(commit.file(), FIRST, "values"),
                "Amount:avg,Amount:max"
            );
        }
    }
    for (key, value) in [("col", "Region"), ("pos", "A2"), ("col", "Missing")] {
        let e = file
            .add("/Sheet1", pivot().prop(Key::wire(key), value))
            .err()
            .unwrap();
        assert_eq!(e.code(), Code::InvalidValue);
        assert_eq!(e.property_wire(), Some(key));
    }
}

#[test]
fn remove_releases_only_the_last_cache_and_keeps_nearby_cells() {
    let file = reports()
        .set("/Sheet1/F2", props! {Key::wire("value")=>"keep"})
        .unwrap();
    let bytes = file.to_bytes().unwrap();
    let commit = file
        .edit(|tx| {
            tx.remove(FIRST)?;
            Ok(())
        })
        .unwrap();
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
    let left = commit.file();
    assert_eq!(prop(left, FIRST, "values"), "Amount:avg");
    assert_eq!(prop(left, "/Sheet1/G12", "display"), "15");
    let after = left.remove(FIRST).unwrap().to_bytes().unwrap();
    let pkg = litchi_opc::OpcPackage::from_bytes(&after, Default::default()).unwrap();
    assert!(
        !pkg.iter_parts()
            .any(|p| p.partname().as_str().contains("/pivot"))
    );
    let clear = litchi_ops::open_bytes(after).unwrap();
    assert_eq!(prop(&clear, "/Sheet1/C3", "display"), "40");
    assert_eq!(prop(&clear, "/Sheet1/F2", "display"), "keep");
    assert!(clear.query("pivot").unwrap().next().is_none());
    clear
        .add("/Sheet1", pivot().prop(Key::wire("pos"), "F10"))
        .unwrap();
}

#[test]
fn a_formula_depending_on_the_report_prevents_removal() {
    let file = reports()
        .set(
            "/Sheet1/M1",
            props! {Key::wire("formula")=>r#"GETPIVOTDATA("Amount",F3)"#},
        )
        .unwrap();
    let before = file.to_bytes().unwrap();
    let error = file.remove(FIRST).err().unwrap();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn named_and_table_sources_keep_integral_values_and_date_styles() {
    for (parent, kind, reference) in [
        ("/", "namedrange", "Sheet1!$A$1:$D$4"),
        ("/Sheet1", "table", "A1:D4"),
    ] {
        let file = source()
            .set("/Sheet1/C3", props! {Key::wire("value")=>4_294_967_296_i64})
            .unwrap()
            .set(
                "/Sheet1/B2",
                props! {Key::wire("value")=>45_200,Key::wire("numberformat")=>"yyyy-mm-dd"},
            )
            .unwrap()
            .add(
                parent,
                NewNode::wire(kind)
                    .prop(Key::wire("name"), "SalesData")
                    .prop(Key::wire("ref"), reference),
            )
            .unwrap()
            .file;
        let added = file
            .add(
                "/Sheet1",
                NewNode::wire("pivot")
                    .prop(Key::wire("source"), "salesdata")
                    .prop(Key::wire("rows"), "Year")
                    .prop(Key::wire("values"), "Amount"),
            )
            .unwrap();
        let reopened = litchi_ops::open_bytes(added.file.to_bytes().unwrap()).unwrap();
        assert_eq!(prop(&reopened, FIRST, "source"), "SalesData");
        assert_eq!(prop(&reopened, "/Sheet1/G4", "display"), "4294967326");
        let book = litchi_xlsb::Package::from_bytes(&added.file.to_bytes().unwrap()).unwrap();
        let grid = book.workbook().unwrap().grid(0usize).unwrap().unwrap();
        assert_ne!(grid.cell_at("F3").unwrap().unwrap().style_id(), 0);
    }
}

#[test]
fn empty_column_axis_has_no_member_index() {
    use litchi_xlsb::raw::{Limits, Records, kind};
    let bytes = source()
        .add("/Sheet1", pivot())
        .unwrap()
        .file
        .to_bytes()
        .unwrap();
    let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/xl/pivotTables/pivotTable1.bin".to_string()).unwrap();
    let data = package.get_part(&uri).unwrap().blob();
    let mut axis = Records::new(data, Limits::DEFAULT)
        .map(Result::unwrap)
        .skip_while(|r| r.kind() != kind::BEGIN_SXLI_COLS);
    assert_eq!(axis.next().unwrap().kind(), kind::BEGIN_SXLI_COLS);
    let line = axis.next().unwrap();
    assert_eq!(line.kind(), kind::BEGIN_SXLI);
    assert_eq!(line.payload(), [0; 12]);
    assert_eq!(axis.next().unwrap().kind(), kind::END_SXLI);
}

#[test]
fn renaming_the_source_updates_both_views_of_a_shared_cache() {
    let before = reports();
    let edit = before
        .edit(|tx| {
            tx.set("/Sheet1", props! {Key::wire("name")=>"New one's data"})?;
            Ok(())
        })
        .unwrap();
    let reopened = litchi_ops::open_bytes(edit.file().to_bytes().unwrap()).unwrap();
    for index in [1, 2] {
        let path = format!("/sheet[1]/pivottable[{index}]");
        assert_eq!(prop(&reopened, &path, "source"), "'New one''s data'!A1:D4");
    }
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before.to_bytes().unwrap()
    );
}

#[test]
fn set_recalculates_one_view_and_round_trips_every_key() {
    let file = reports();
    let before = file.to_bytes().unwrap();
    for key in [
        "name",
        "style",
        "showRowHeaders",
        "showColHeaders",
        "showRowStripes",
        "showColStripes",
        "showLastColumn",
        "rowGrandTotals",
        "colGrandTotals",
        "grandTotals",
        "grandTotalCaption",
        "layout",
        "subtotals",
        "blankRows",
        "repeatLabels",
        "source",
        "rows",
        "cols",
        "filters",
        "values",
    ] {
        let value = prop(&file, FIRST, key);
        let next = file
            .set(FIRST, props! {Key::wire(key)=>value.as_str()})
            .unwrap_or_else(|e| panic!("{key}: {e}"));
        assert!(next.to_bytes().unwrap() == before, "{key}={value}");
    }
    for args in [
        props! {Key::wire("pos")=>"L1",Key::wire("rows")=>"Year",Key::wire("cols")=>"",Key::wire("valueFields")=>"Amount:avg",Key::wire("layout")=>"tabular"},
        props! {Key::wire("layout")=>"tabular",Key::wire("valueFields")=>"Amount:avg",Key::wire("cols")=>"",Key::wire("rows")=>"Year",Key::wire("pos")=>"L1"},
    ] {
        let edit = file.edit(|tx| tx.set(FIRST, args)).unwrap();
        let next = edit.file();
        assert_eq!(prop(next, FIRST, "rows"), "Year");
        assert_eq!(prop(next, FIRST, "layout"), "tabular");
        assert_eq!(prop(next, "/Sheet1/M5", "display"), "30");
        assert_eq!(prop(next, "/Sheet1/G12", "display"), "15");
        assert_eq!(prop(next, FIRST, "cacheId"), prop(next, SECOND, "cacheId"));
        assert!(
            edit.patch()
                .inverse()
                .apply(next)
                .unwrap()
                .to_bytes()
                .unwrap()
                == before
        );
    }
}

#[test]
fn source_replacement_and_presentation_are_staged_per_report() {
    let file = reports();
    let first = prop(&file, FIRST, "cacheId");
    let changed = file
        .set(SECOND, props! {Key::wire("src")=>"A1:C3"})
        .unwrap();
    assert_ne!(prop(&changed, SECOND, "cacheId"), first);
    assert_eq!(prop(&changed, FIRST, "cacheId"), first);
    let back = changed
        .set(SECOND, props! {Key::wire("src")=>"A1:D4"})
        .unwrap();
    assert_eq!(prop(&back, SECOND, "cacheId"), first);
    let set = || props! {Key::wire("name")=>"Sales",Key::wire("style")=>"PivotStyleMedium9",Key::wire("bandedRows")=>true,Key::wire("repeatLabels")=>true,Key::wire("blankRows")=>true,Key::wire("subtotals")=>"off",Key::wire("grandTotals")=>"cols",Key::wire("grandTotalCaption")=>"Overall"};
    let changed = back.set(FIRST, set()).unwrap();
    let bytes = changed.to_bytes().unwrap();
    let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
    for (key, value) in [
        ("name", "Sales"),
        ("style", "PivotStyleMedium9"),
        ("showRowStripes", "true"),
        ("repeatLabels", "true"),
        ("blankRows", "true"),
        ("subtotals", "off"),
        ("grandTotals", "cols"),
        ("grandTotalCaption", "Overall"),
        ("refreshOnLoad", "true"),
    ] {
        assert_eq!(prop(&reopened, FIRST, key), value, "{key}");
    }
    assert_eq!(prop(&reopened, SECOND, "grandTotals"), "both");
    assert!(reopened.set(FIRST, set()).unwrap().to_bytes().unwrap() == bytes);
    let next = reopened
        .set(
            FIRST,
            props! {Key::wire("repeatLabels")=>false,Key::wire("subtotals")=>"on"},
        )
        .unwrap();
    assert_eq!(prop(&next, FIRST, "repeatLabels"), "false");
    assert_eq!(prop(&next, FIRST, "subtotals"), "on");
}
#[test]
fn truncated_view_tail_does_not_hide_the_reserved_area() {
    let file = reports()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .unwrap()
        .file;
    let mut pkg =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/xl/pivotTables/pivotTable1.bin").unwrap();
    let view = pkg.get_part_mut(&uri).unwrap();
    let tail = view.blob()[..view.blob().len() - 20].to_vec();
    view.set_blob(tail.clone());
    let file = litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&pkg).unwrap()).unwrap();
    for (sheet, pos) in [("/Other", "A1"), ("/Sheet1", "F25")] {
        let added = file
            .add(
                sheet,
                NewNode::wire("pivot")
                    .prop(Key::wire("source"), "Sheet1!A1:D4")
                    .prop(Key::wire("values"), "Amount")
                    .prop(Key::wire("position"), pos),
            )
            .unwrap()
            .file;
        let output =
            litchi_opc::OpcPackage::from_bytes(&added.to_bytes().unwrap(), Default::default())
                .unwrap();
        assert_eq!(output.get_part(&uri).unwrap().blob(), tail);
    }
    assert!(
        file.add("/Sheet1", pivot().prop(Key::wire("pos"), "F1"))
            .is_err()
    );
}

#[test]
fn warning_skips_only_the_unsupported_field_setting() {
    let file = source()
        .add(
            "/Sheet1",
            NewNode::wire("pivot")
                .prop(Key::wire("src"), "A1:D4")
                .prop(Key::wire("values"), "Amount"),
        )
        .unwrap()
        .file;
    for key in ["bLankRows", "RepEatlabels", "defaultSubtotal"] {
        for pair in [
            format!(r#""showRowStripes":true,"{key}":true"#),
            format!(r#""{key}":true,"showRowStripes":true"#),
        ] {
            let commands = format!(r#"[{{"command":"set","path":"{FIRST}","props":{{{pair}}}}}]"#);
            let items =
                batch::from_bytes(commands.as_bytes(), &batch::SourceLimits::default()).unwrap();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let options = batch::Options::new()
                    .mode(mode)
                    .unsupported(batch::Unsupported::Warn);
                let edit = file.batch_with(&items, &options).unwrap();
                let litchi_ops::ItemResult::Applied(result) = &edit.value()[0] else {
                    panic!("edit failed")
                };
                assert_eq!(result.warnings.len(), 1);
                assert_eq!(result.warnings[0].property_wire(), Some(key));
                assert_eq!(prop(edit.file(), FIRST, "showRowStripes"), "true");
            }
        }
    }
}

#[test]
fn presentation_does_not_normalize_a_custom_measure_or_a_partial_view() {
    use litchi_xlsb::raw::{Encoder, Limits, Records, kind};
    let bytes = reports().to_bytes().unwrap();
    for partial in [false, true] {
        let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
        let uri = litchi_opc::PackURI::new("/xl/pivotTables/pivotTable1.bin").unwrap();
        let part = package.get_part_mut(&uri).unwrap();
        let mut out = Encoder::new(Vec::new(), Limits::DEFAULT);
        for record in Records::new(part.blob(), Limits::DEFAULT) {
            let r = record.unwrap();
            let mut b = r.payload().to_vec();
            if partial && r.kind() == kind::BEGIN_SXVD {
                b.clear();
            }
            if !partial && r.kind() == kind::BEGIN_SXDI {
                b[4..8].copy_from_slice(&99u32.to_le_bytes());
            }
            out.write_record(r.kind(), &b).unwrap();
        }
        part.set_blob(out.finish());
        let bytes = litchi_opc::PackageWriter::to_bytes(&package).unwrap();
        let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
        let name = prop(&file, FIRST, "name");
        let same = file
            .set(FIRST, props! {Key::wire("name")=>name.as_str()})
            .unwrap();
        assert!(same.to_bytes().unwrap() == bytes);
        if !partial {
            let next = file
                .set(FIRST, props! {Key::wire("style")=>"PivotStyleMedium3"})
                .unwrap();
            assert_eq!(prop(&next, FIRST, "style"), "PivotStyleMedium3");
            assert_eq!(prop(&next, FIRST, "values"), "Amount:custom");
        }
    }
}

#[test]
fn cache_bound_controls_keep_their_last_report() {
    use litchi_opc::{BlobPart, OpcPackage, PackURI, PackageWriter};
    let file = reports().remove(FIRST).unwrap();
    let id = prop(&file, FIRST, "cacheId");
    let mut package =
        OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    package.add_part(Box::new(BlobPart::new(
        PackURI::new("/xl/timelineCaches/timelineCache1.xml").unwrap(),
        "application/vnd.ms-excel.timelineCache+xml".into(),
        format!(
            r#"<timelineCacheDefinition><state pivotCacheId="{id}"/></timelineCacheDefinition>"#
        )
        .into_bytes(),
    )));
    let bytes = PackageWriter::to_bytes(&package).unwrap();
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    for result in [
        file.remove(FIRST),
        file.set(FIRST, props! {Key::wire("src")=>"A1:C3"}),
    ] {
        let error = result.err().unwrap();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert!(
            error.message().contains("timeline"),
            "{} {error:?}",
            error.message()
        );
    }
    assert!(file.to_bytes().unwrap() == bytes);
}

#[path = "xlsb_pivot_write/lines.rs"]
mod lines;
#[path = "xlsb_pivot_write/rebuild.rs"]
mod rebuild;
#[path = "xlsb_pivot_write/saved.rs"]
mod saved;
#[path = "xlsb_pivot_write/strings.rs"]
mod strings;

#[test]
fn options_without_a_binary_form_are_named_and_skippable() {
    let file = source();
    for (key, value) in [
        ("SoRt", "asc"),
        ("topN", "1"),
        ("labelFilter", "Region:equals:West"),
        ("ShowDataAs", "percentOfTotal"),
        ("repeatItemLabels", "true"),
        ("mergeLabels", "true"),
        ("blankLine", "true"),
        ("VALUES", "Amount:sum:percentOfTotal"),
    ] {
        let values = if key == "VALUES" {
            ""
        } else {
            r#","values":"Amount""#
        };
        let json = format!(
            r#"[{{"command":"add","parent":"/Sheet1","type":"pivot","props":{{"source":"A1:D4","rows":"Region","{key}":"{value}"{values}}}}}]"#
        );
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let err = file.apply(&items[0]).unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::UnsupportedProperty, Some(key))
        );
        if key == "VALUES" {
            continue;
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = batch::Options::new()
                .mode(mode)
                .unsupported(batch::Unsupported::Warn);
            let commit = file.batch_with(&items, &options).unwrap();
            let litchi_ops::ItemResult::Applied(result) = &commit.value()[0] else {
                panic!("pivot failed")
            };
            assert_eq!(result.warnings[0].property_wire(), Some(key));
            assert_eq!(prop(commit.file(), FIRST, "rows"), "Region");
        }
    }
}
