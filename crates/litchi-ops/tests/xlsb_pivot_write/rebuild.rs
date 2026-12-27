use super::*;
#[test]
fn presentation_then_rebuild_uses_the_current_source_and_keeps_shared_reports() {
    for (key, value) in [
        ("layout", "tabular"),
        ("layout", "outline"),
        ("subtotals", "off"),
        ("defaultSubtotal", "false"),
        ("grandTotals", "none"),
        ("grandTotalCaption", "Overall"),
        ("blankRows", "true"),
        ("repeatLabels", "true"),
    ] {
        for path in [FIRST, SECOND] {
            let file = reports();
            let next = file.set(FIRST, props! {Key::wire(key)=>value}).unwrap();
            if path == FIRST && matches!(key, "blankRows" | "repeatLabels") {
                let err = next
                    .set(path, props! {Key::wire("values")=>"Amount:max"})
                    .err()
                    .unwrap();
                assert!(err.message().contains(key), "{err}");
            }
            let mut operations = vec![format!(
                r#"{{"command":"set","path":"{FIRST}","props":{{"{key}":"{value}"}}}}"#
            )];
            let next = if path == FIRST && matches!(key, "blankRows" | "repeatLabels") {
                operations.push(format!(
                    r#"{{"command":"set","path":"{FIRST}","props":{{"{key}":false}}}}"#
                ));
                next.set(FIRST, props! {Key::wire(key)=>false}).unwrap()
            } else {
                next
            };
            let after = next
                .set(path, props! {Key::wire("values")=>"Amount:max"})
                .unwrap_or_else(|e| panic!("{key}, {path}: {e}"));
            assert_eq!(prop(&after, path, "values"), "Amount:max");
            assert_eq!(
                prop(&after, FIRST, "cacheId"),
                prop(&after, SECOND, "cacheId")
            );
            assert_eq!(prop(&after, FIRST, "refreshOnLoad"), "true");
            operations.push(format!(
                r#"{{"command":"set","path":"{path}","props":{{"values":"Amount:max"}}}}"#
            ));
            let script = format!("[{}]", operations.join(","));
            let items =
                batch::from_bytes(script.as_bytes(), &batch::SourceLimits::default()).unwrap();
            let combined = file.batch(items, BatchMode::Atomic).unwrap();
            assert!(
                combined.file().to_bytes().unwrap() == after.to_bytes().unwrap(),
                "{key} {path}"
            );
        }
    }
}

#[test]
fn edited_source_cells_can_be_reaggregated_or_replaced() {
    let file = reports()
        .set("/Sheet1/C3", props! {Key::wire("value")=>110})
        .unwrap()
        .set("/Sheet1/A4", props! {Key::wire("value")=>"North"})
        .unwrap();
    for (key, value, want) in [
        ("values", "Amount:max", "110"),
        ("source", "Sheet1!A1:C3", "60"),
    ] {
        let edited = file.set(SECOND, props! {Key::wire(key)=>value}).unwrap();
        let total = if key == "values" {
            "/Sheet1/G14"
        } else {
            "/Sheet1/G13"
        };
        assert_eq!(prop(&edited, total, "display"), want);
        assert_ne!(
            prop(&edited, FIRST, "cacheId"),
            prop(&edited, SECOND, "cacheId")
        );
        assert_eq!(prop(&edited, "/Sheet1/I7", "display"), "70");
    }
}

#[test]
fn removal_and_replacement_take_only_the_reports_merged_labels() {
    use litchi_xlsb::{Package, merged_cells::MergedCell};
    let file = reports();
    let merged = |label| {
        let book = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let mut edit = book.edit_merged_cells().unwrap();
        edit.set_merged_cell_ranges(0, &[label, MergedCell::new(2, 3, 12, 12)])
            .unwrap();
        litchi_ops::open_bytes(edit.commit().unwrap().package().to_bytes().unwrap()).unwrap()
    };
    let book = merged(MergedCell::new(4, 5, 5, 5));
    for after in [
        book.remove(FIRST),
        book.set(FIRST, props! {Key::wire("values")=>"Amount:max"}),
    ] {
        let package = Package::from_bytes(&after.unwrap().to_bytes().unwrap()).unwrap();
        assert_eq!(
            package.workbook().unwrap().merged_cell_ranges(0).unwrap(),
            [MergedCell::new(2, 3, 12, 12)]
        );
    }
    let crossing = merged(MergedCell::new(4, 5, 4, 5));
    let err = crossing.remove(FIRST).err().unwrap();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert!(err.message().contains("merge"));
}

#[test]
fn equal_layout_and_subtotals_keep_mixed_excel_fields() {
    use litchi_xlsb::raw::{Encoder, Limits, Records, kind};
    let mut pkg =
        litchi_opc::OpcPackage::from_bytes(&reports().to_bytes().unwrap(), Default::default())
            .unwrap();
    let uri = litchi_opc::PackURI::new("/xl/pivotTables/pivotTable1.bin").unwrap();
    let part = pkg.get_part_mut(&uri).unwrap();
    let mut out = Encoder::new(Vec::new(), Limits::DEFAULT);
    for record in Records::new(part.blob(), Limits::DEFAULT) {
        let r = record.unwrap();
        let mut b = r.payload().to_vec();
        if r.kind() == kind::BEGIN_SX_VIEW {
            b[8] &= !16;
        }
        if r.kind() == kind::BEGIN_SXVD && b[0] == 2 {
            b[1] = 0;
        }
        out.write_record(r.kind(), &b).unwrap();
    }
    part.set_blob(out.finish());
    let bytes = litchi_opc::PackageWriter::to_bytes(&pkg).unwrap();
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    for (key, val) in [("subtotals", "on"), ("layout", "classic")] {
        assert_eq!(prop(&file, FIRST, key), val);
        assert!(
            file.set(FIRST, props! {Key::wire(key)=>val})
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes,
            "{key}"
        );
        let style = file
            .set(FIRST, props! {Key::wire("style")=>"PivotStyleMedium9"})
            .unwrap()
            .to_bytes()
            .unwrap();
        for props in [
            props! {Key::wire(key)=>val,Key::wire("style")=>"PivotStyleMedium9"},
            props! {Key::wire("style")=>"PivotStyleMedium9",Key::wire(key)=>val},
        ] {
            assert!(file.set(FIRST, props).unwrap().to_bytes().unwrap() == style);
        }
    }
}

#[test]
fn unrelated_pivots_survive_getpivotdata_and_renames() {
    let file = reports()
        .set(
            "/Sheet1/M1",
            props! {Key::wire("formula")=>r#"GETPIVOTDATA("Amount",$F$3)"#},
        )
        .unwrap();
    file.remove(SECOND).unwrap();
    file.set(SECOND, props! {Key::wire("values")=>"Amount:max"})
        .unwrap();
    file.set(FIRST, props! {Key::wire("name")=>"New name"})
        .unwrap();
    let err = file.remove(FIRST).err().unwrap();
    assert!(err.message().contains("M1"), "{}", err.message());
}

#[test]
fn pivot_chart_uses_the_exact_sheet_and_report() {
    let file = reports()
        .set(FIRST, props! {Key::wire("name")=>"PV1"})
        .unwrap()
        .set(SECOND, props! {Key::wire("name")=>"PV10"})
        .unwrap();
    for sheet in ["Sheet1", "Another"] {
        let mut pkg =
            litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default())
                .unwrap();
        pkg.add_part(Box::new(litchi_opc::BlobPart::new(
            litchi_opc::PackURI::new("/xl/charts/chart1.xml").unwrap(),
            litchi_opc::constants::content_type::DML_CHART.into(),
            format!("<chartSpace><pivotSource><name>'[Work.xlsb]{sheet}'!PV10</name></pivotSource><title>PV1</title></chartSpace>").into_bytes(),
        )));
        let file =
            litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&pkg).unwrap()).unwrap();
        file.remove(FIRST).unwrap();
        if sheet == "Sheet1" {
            let err = file.remove(SECOND).err().unwrap();
            assert!(err.message().contains("chart1.xml"), "{}", err.message());
        } else {
            file.remove(SECOND).unwrap();
        }
    }
}

#[test]
fn moving_or_removing_a_report_requests_full_calculation() {
    let file = reports()
        .set("/Sheet1/M1", props! {Key::wire("formula")=>"G12+1"})
        .unwrap();
    for after in [
        file.remove(SECOND),
        file.set(SECOND, props! {Key::wire("pos")=>"K12"}),
    ] {
        let pkg = litchi_xlsb::Package::from_bytes(&after.unwrap().to_bytes().unwrap()).unwrap();
        assert!(
            pkg.workbook()
                .unwrap()
                .calc()
                .opts()
                .contains(litchi_xlsb::calc::Opts::FULL_ON_LOAD)
        );
    }
}

#[test]
fn a_protected_sheet_allows_pivot_style_edits_but_no_cell_changes() {
    let file = reports()
        .set("/Sheet1", props! {Key::wire("protect")=>true})
        .unwrap();
    let changed = file
        .set(FIRST, props! {Key::wire("style")=>"PivotStyleMedium9"})
        .unwrap();
    assert_eq!(prop(&changed, FIRST, "style"), "PivotStyleMedium9");
    assert!(changed.remove(FIRST).is_err());
    assert!(changed.set(FIRST, props! {Key::wire("pos")=>"L1"}).is_err());
}

#[test]
fn unreadable_fields_do_not_hide_the_reason_for_an_unsupported_rebuild() {
    use litchi_xlsb::raw::{Encoder, Limits, Records, kind};
    let mut pkg =
        litchi_opc::OpcPackage::from_bytes(&reports().to_bytes().unwrap(), Default::default())
            .unwrap();
    let uri = litchi_opc::PackURI::new("/xl/pivotTables/pivotTable1.bin").unwrap();
    let part = pkg.get_part_mut(&uri).unwrap();
    let mut out = Encoder::new(Vec::new(), Limits::DEFAULT);
    for record in Records::new(part.blob(), Limits::DEFAULT) {
        let r = record.unwrap();
        let payload = if r.kind() == kind::BEGIN_SXVD {
            &[][..]
        } else {
            r.payload()
        };
        out.write_record(r.kind(), payload).unwrap();
    }
    part.set_blob(out.finish());
    let file = litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&pkg).unwrap()).unwrap();
    let err = file
        .set(FIRST, props! {Key::wire("Rows")=>"Year"})
        .err()
        .unwrap();
    assert_eq!(err.property_wire(), Some("Rows"));
    assert!(err.message().contains("field"), "{}", err.message());
    let changed = file
        .set(FIRST, props! {Key::wire("style")=>"PivotStyleMedium9"})
        .unwrap();
    let after =
        litchi_opc::OpcPackage::from_bytes(&changed.to_bytes().unwrap(), Default::default())
            .unwrap();
    let unchanged = |package: &litchi_opc::OpcPackage| {
        Records::new(package.get_part(&uri).unwrap().blob(), Limits::DEFAULT)
            .map(Result::unwrap)
            .filter(|r| r.kind() != kind::TABLE_STYLE_CLIENT)
            .map(|r| (r.kind(), r.payload().to_vec()))
            .collect::<Vec<_>>()
    };
    assert_eq!(unchanged(&pkg), unchanged(&after));
    assert_ne!(
        pkg.get_part(&uri).unwrap().blob(),
        after.get_part(&uri).unwrap().blob()
    );
}

#[test]
fn xlsx_options_are_not_silently_accepted_on_xlsb_changes() {
    let file = reports();
    for (key, value) in [
        ("SoRT", "asc"),
        ("ToPn", ""),
        ("labelFilter", "Region:equals:West"),
        ("ShowDataAs", "percentOfTotal"),
        ("mergeLabels", "true"),
        ("VALUES", "Amount:max:percentOfTotal"),
    ] {
        let error = file
            .set(FIRST, props! {Key::wire(key)=>value})
            .err()
            .unwrap_or_else(|| panic!("accepted {key}"));
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some(key));
    }
}
