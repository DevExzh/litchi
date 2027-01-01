//! Parts deleted with a sheet or retained by another owner.

use super::{BlobPart, PackURI, Package, TargetMode, sheet_part, worksheets};

#[test]
fn shared_printer_settings_survive_until_the_last_owner_is_removed() {
    let source = worksheets(&["A", "B", "C"]);
    let uri = PackURI::new("/xl/printerSettings/printerSettings1.bin").unwrap();
    let mut opc = source.opc_package().clone();
    opc.try_add_part(Box::new(BlobPart::new(
        uri.clone(),
        "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings".into(),
        b"shared settings".to_vec(),
    )))
    .unwrap();
    for name in ["A", "B"] {
        let sheet = sheet_part(&source, name);
        opc.get_part_mut(&sheet).unwrap().rels_mut().try_add_relationship(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings".into(),
            uri.relative_ref(sheet.base_uri()),
            "rIdPrinter".into(),
            TargetMode::Internal,
        ).unwrap();
    }
    let source = Package::from_opc(opc).unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_sheet("A").unwrap();
    let first = edit.commit().unwrap();
    assert_eq!(
        first.package().opc_package().get_part(&uri).unwrap().blob(),
        b"shared settings"
    );
    let mut edit = first.package().edit().unwrap();
    edit.remove_sheet("B").unwrap();
    let last = edit.commit().unwrap();
    assert!(last.package().opc_package().part_metadata(&uri).is_none());
    let undo = last.package().apply(&last.patch().inverse()).unwrap();
    let undo = undo.package().apply(&first.patch().inverse()).unwrap();
    assert_eq!(
        undo.package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
}

#[test]
fn connections_without_sheet_parameters_stay_byte_identical() {
    let source = super::package_with_connections();
    let uri = PackURI::new("/xl/connections.bin").unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_sheet("B").unwrap();
    let commit = edit.commit().unwrap();
    assert_eq!(
        commit
            .package()
            .opc_package()
            .get_part(&uri)
            .unwrap()
            .blob(),
        source.opc_package().get_part(&uri).unwrap().blob()
    );
    let undo = commit.package().apply(&commit.patch().inverse()).unwrap();
    assert_eq!(
        undo.package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
}

fn wide_xml(source: &Package, part: &str, little: bool) -> Package {
    use soapberry_zip::office::{ArchiveReader, StreamingArchiveWriter};
    let bytes = source.to_bytes().unwrap();
    let archive = ArchiveReader::new(&bytes, Default::default()).unwrap();
    let mut writer = StreamingArchiveWriter::new(Default::default());
    for name in archive.file_names() {
        let mut bytes = archive.read(name).unwrap();
        if name == part {
            let xml = std::str::from_utf8(&bytes)
                .unwrap()
                .replace("UTF-8", "UTF-16");
            bytes = std::iter::once(0xfeff)
                .chain(xml.encode_utf16())
                .flat_map(if little {
                    u16::to_le_bytes
                } else {
                    u16::to_be_bytes
                })
                .collect();
        }
        writer.write_stored(name, &bytes).unwrap();
    }
    Package::from_bytes(&writer.finish_to_bytes().unwrap()).unwrap()
}

#[test]
fn utf16_xml_still_blocks_deleting_a_referenced_sheet() {
    let source = super::package_with_retained_xml_reference();
    for little_endian in [true, false] {
        let source = wide_xml(&source, "custom/retained.xml", little_endian);
        let mut edit = source.edit().unwrap();
        let result = edit.remove_sheet("A");
        assert!(
            matches!(result, Err(super::PackageError::Refused(_))),
            "{little_endian} {result:?}"
        );
        assert!(edit.commit().unwrap().patch().is_noop());
    }
}

#[test]
fn surviving_table_formulas_follow_the_sheet_and_name_indexes() {
    use litchi_xlsb::package::table::{Column, Formula, Range, Table, TotalsRowFunction};
    let mut builder = super::Builder::new();
    builder.add_worksheet(super::builder::Worksheet::new("Old"));
    let mut keep = super::builder::Worksheet::new("Keep");
    let formula = |tokens| Formula {
        tokens,
        ..Formula::default()
    };
    // A reference to Old!$A$1 and a reference to the second defined name.
    let address = vec![0x5a, 2, 0, 0, 0, 0, 0, 0, 0];
    keep.add_table(Table {
        id: 1,
        display_name: Some("Sales".into()),
        range: Range {
            last_row: 2,
            ..Range::default()
        },
        header_row_count: 1,
        totals_row_count: 1,
        columns: vec![Column {
            id: 1,
            caption: Some("Total".into()),
            calculated_column_formula: Some(formula(address.clone())),
            totals_row_function: TotalsRowFunction::Custom,
            totals_row_formula: Some(formula(vec![0x43, 2, 0, 0, 0])),
            ..Column::default()
        }],
        ..Table::default()
    })
    .unwrap();
    builder.add_worksheet(keep);
    for (name, scope) in [("Unused", Some(0)), ("Rate", None)] {
        builder.add_named_range(
            super::NamedRange::new(name.into(), scope).with_formula(vec![0x1e, 24, 0]),
        );
    }
    let source = builder.build().unwrap();
    let mut opaque = source.opc_package().clone();
    let table = opaque
        .get_part_mut(&PackURI::new("/xl/tables/table1.bin").unwrap())
        .unwrap();
    let mut raw = table.blob().to_vec();
    let at = raw
        .windows(address.len())
        .position(|w| w == address)
        .unwrap();
    raw[at] = 0x7f;
    table.set_blob(raw);
    let opaque = Package::from_opc(opaque).unwrap();
    let mut edit = opaque.edit().unwrap();
    assert!(matches!(
        edit.remove_sheet("Old"),
        Err(super::PackageError::Refused(_))
    ));
    assert!(edit.commit().unwrap().patch().is_noop());

    let mut edit = source.edit().unwrap();
    edit.remove_sheet("Old").unwrap();
    let commit = edit.commit().unwrap();
    let book = commit.package().workbook().unwrap();
    let column = &book.structured_tables()[0].1.columns[0];
    assert_eq!(
        column.calculated_column_formula.as_ref().unwrap().tokens,
        address
    );
    assert_eq!(
        column.totals_row_formula.as_ref().unwrap().tokens,
        [0x43, 1, 0, 0, 0]
    );
    let part = commit.package().opc_package().main_document_part().unwrap();
    let xti = super::Records::new(part.blob(), Default::default())
        .map(Result::unwrap)
        .find(|r| r.kind() == super::kind::EXTERN_SHEET)
        .unwrap();
    assert_eq!(&xti.payload()[32..40], &[0xff; 8]);
    let undo = commit.package().apply(&commit.patch().inverse()).unwrap();
    assert_eq!(
        undo.package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
}

pub(super) fn check_broken_chart(package: &Package) {
    let uri = PackURI::new("/xl/charts/chart1.xml").unwrap();
    let chart = package.opc_package().get_part(&uri).unwrap();
    let xml = std::str::from_utf8(chart.blob()).unwrap();
    assert!(
        xml.contains("<c:strRef><c:f>#REF!</c:f></c:strRef>"),
        "{xml}"
    );
    assert!(xml.contains(r#"<c:numRef><c:f>#REF!</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef>"#));
    assert!(!xml.contains("North"));
}

fn imports() -> Package {
    Package::from_bytes(include_bytes!(
        "../../../../test-data/microsoft-office/excel/excel-connections.xlsb"
    ))
    .unwrap()
}

#[test]
fn xml_map_bindings_keep_and_follow_connections() {
    use litchi_ooxml_common::spreadsheet_xml_maps as maps;
    let uri = PackURI::new("/xl/custom-map.xml").unwrap();
    for (id, count) in [(2, 1), (1, 2)] {
        let mut opc = imports().opc_package().clone();
        let xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8"?><m:MapInfo xmlns:m="{}" SelectionNamespaces=""><m:Schema ID="s"><other ConnectionID="2"/></m:Schema><m:Map ID="7" Name="Orders" RootElement="a" SchemaID="s" ShowImportExportValidationErrors="false" AutoFit="true" Append="false" PreserveSortAFLayout="true" PreserveFormat="true"><m:DataBinding FileBinding="true" ConnectionID = '{id}' DataBindingLoadMode="1"/></m:Map></m:MapInfo>"#,
            maps::NS_TEXT
        );
        opc.try_add_part(Box::new(BlobPart::new(
            uri.clone(),
            maps::CONTENT_TYPE.into(),
            xml.as_bytes().to_vec(),
        )))
        .unwrap();
        let book = opc.main_document_part().unwrap().partname().clone();
        opc.get_part_mut(&book)
            .unwrap()
            .rels_mut()
            .try_add_relationship(
                maps::REL.into(),
                uri.relative_ref(book.base_uri()),
                "rIdMap".into(),
                TargetMode::Internal,
            )
            .unwrap();
        let source = Package::from_opc(opc).unwrap();
        for little in [true, false] {
            let wide = wide_xml(&source, "xl/custom-map.xml", little);
            let mut edit = wide.edit().unwrap();
            edit.remove_sheet("Sheet1").unwrap();
            let commit = edit.commit().unwrap();
            let expected = if id == 1 {
                wide.opc_package().get_part(&uri).unwrap().blob().to_vec()
            } else {
                xml.replace("= '2'", "= '1'").into_bytes()
            };
            assert_eq!(
                commit
                    .package()
                    .opc_package()
                    .get_part(&uri)
                    .unwrap()
                    .blob(),
                expected
            );
            assert_eq!(
                commit
                    .package()
                    .apply(&commit.patch().inverse())
                    .unwrap()
                    .package()
                    .to_bytes()
                    .unwrap(),
                wide.to_bytes().unwrap()
            );
        }
        let mut edit = source.edit().unwrap();
        edit.remove_sheet("Sheet1").unwrap();
        let commit = edit.commit().unwrap();
        let result = commit.package();
        let actual = result.opc_package().get_part(&uri).unwrap().blob();
        assert_eq!(
            std::str::from_utf8(actual).unwrap(),
            xml.replace("= '2'", "= '1'")
        );
        assert_eq!(
            result
                .workbook()
                .unwrap()
                .connections()
                .unwrap()
                .connections
                .len(),
            count
        );
        assert_eq!(
            result
                .apply(&commit.patch().inverse())
                .unwrap()
                .package()
                .to_bytes()
                .unwrap(),
            source.to_bytes().unwrap()
        );
    }
}

#[test]
fn every_single_cell_list_follows_its_own_connection() {
    use super::{Encoder, kind};
    fn lists(id: u32) -> Vec<u8> {
        let mut data = Vec::new();
        let mut writer = Encoder::new(&mut data, Default::default());
        writer.write_record(kind::BEGIN_SINGLE_CELLS, &[]).unwrap();
        for connection in [0, id, id] {
            let mut list = [0; 88];
            list[60..64].copy_from_slice(&connection.to_le_bytes());
            writer.write_record(kind::BEGIN_LIST, &list).unwrap();
            writer.write_record(kind::END_LIST, &[]).unwrap();
        }
        writer.write_record(kind::END_SINGLE_CELLS, &[]).unwrap();
        data
    }
    let uri = PackURI::new("/xl/tables/tableSingleCells1.bin").unwrap();
    let mut opc = imports().into_opc();
    opc.try_add_part(Box::new(BlobPart::new(
        uri.clone(),
        "application/vnd.ms-excel.tableSingleCells".into(),
        lists(2),
    )))
    .unwrap();
    let source = Package::from_opc(opc).unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_sheet("Sheet1").unwrap();
    let result = edit.commit().unwrap();
    assert_eq!(
        result
            .package()
            .opc_package()
            .get_part(&uri)
            .unwrap()
            .blob(),
        lists(1)
    );
}

#[test]
fn a_removed_table_drops_an_ordinary_import_but_not_power_query() {
    let source = imports();
    let mut opc = source.opc_package().clone();
    let connections = PackURI::new("/xl/connections.bin").unwrap();
    let part = opc.get_part_mut(&connections).unwrap();
    let mut bytes = part.blob().to_vec();
    let provider: Vec<_> = "Microsoft.Mashup.OleDb.1"
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect();
    let at = bytes
        .windows(provider.len())
        .position(|w| w == provider)
        .unwrap();
    bytes[at] = b'N';
    part.set_blob(bytes);

    for (book, count) in [(source, 2), (Package::from_opc(opc).unwrap(), 1)] {
        let mut edit = book.edit().unwrap();
        edit.remove_sheet("native-query-010").unwrap();
        let commit = edit.commit().unwrap();
        let result = commit.package();
        let remaining = result.workbook().unwrap().connections().unwrap();
        assert_eq!(remaining.connections.len(), count);
        assert_eq!(remaining.by_id(1).unwrap().name, "native-query-010");
        assert_eq!(
            result
                .apply(&commit.patch().inverse())
                .unwrap()
                .package()
                .to_bytes()
                .unwrap(),
            book.to_bytes().unwrap()
        );
    }
}

#[test]
fn deleting_texts_recounts_shared_uses_and_rebases_later_strings() {
    use super::{Builder, builder};
    use litchi_xlsb::cell_values::Reference;
    let mut builder = Builder::new();
    let mut old = builder::Worksheet::new("Old");
    old.set_cell(0, 0, "private");
    old.set_cell(1, 0, "common");
    builder.add_worksheet(old);
    let mut keep = builder::Worksheet::new("Keep");
    for (row, value) in (0..).zip(["common", "common", "later"]) {
        keep.set_cell(row, 0, value);
    }
    builder.add_worksheet(keep);
    let source = builder.build().unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_sheet("Old").unwrap();
    let commit = edit.commit().unwrap();
    let saved = commit.package().to_bytes().unwrap();
    let after = Package::from_bytes(&saved).unwrap();
    let mut cells = after
        .edit_cell_values(0)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    assert!(cells.remove(Reference::new(0, 0).unwrap()).unwrap());
    assert!(!cells.commit().unwrap().patch().is_noop());
    let strings = after.workbook().unwrap().shared_strings();
    assert_eq!(strings.len(), 2);
    assert_eq!(strings[0].text, "common");
    assert_eq!(strings[1].text, "later");
    let wire = commit
        .patch()
        .to_bytes(super::TransferLimits::DEFAULT)
        .unwrap();
    let patch = super::Patch::from_bytes(&wire, super::TransferLimits::DEFAULT, Default::default())
        .unwrap();
    assert_eq!(
        source.apply(&patch).unwrap().package().to_bytes().unwrap(),
        saved
    );
    let mut cells = after
        .edit_cell_values(0)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    assert!(
        cells
            .set_scalar(
                Reference::new(2, 0).unwrap(),
                litchi_xlsb::cell_values::Scalar::Text("edited".into())
            )
            .unwrap()
    );
    assert!(!cells.commit().unwrap().patch().is_noop());
    assert_eq!(
        after
            .apply(&commit.patch().inverse())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
}

#[test]
fn a_cube_topic_uses_a_connection_by_name_but_an_rtd_server_does_not() {
    use super::{Dependencies, DependencyKind, MainTopic, VolatileType};
    for (kind, count) in [(DependencyKind::Cube, 2), (DependencyKind::Rtd, 1)] {
        let mut edit = imports().edit_volatile_dependencies().unwrap();
        edit.set_dependencies(Dependencies::new(vec![VolatileType {
            kind,
            mains: vec![MainTopic {
                first: "native-query-010".into(),
                topics: vec![],
            }],
        }]))
        .unwrap();
        let source = edit.commit().unwrap().into_package();
        let mut edit = source.edit().unwrap();
        edit.remove_sheet("Sheet1").unwrap();
        let result = edit.commit().unwrap();
        let sources = result.package().workbook().unwrap().connections().unwrap();
        assert_eq!(sources.connections.len(), count);
    }
}

#[test]
fn a_surviving_extended_validation_tracks_a_deleted_sheet_without_changing_its_record() {
    use super::{kind, rewrite_records};
    let source = worksheets(&["Keep", "Data"]);
    let uri = sheet_part(&source, "Keep");
    let mut opc = source.into_opc();
    let bytes = rewrite_records(opc.get_part(&uri).unwrap().blob(), |k, data, out| {
        if k == kind::END_SHEET {
            // B1:B3 must be less than Data!$A$1.
            let mut rule: Vec<_> = [6u32, 1, 2, 1, 0, 2, 1, 1, 1, 2, 9, 0]
                .into_iter()
                .flat_map(u32::to_le_bytes)
                .collect();
            rule.extend([0x5a, 3, 0, 0, 0, 0, 0, 0, 0]);
            rule.extend(0x0150_0101u32.to_le_bytes());
            rule.extend([0xff; 16]);
            out.write_record(kind::FRT_BEGIN, &[2, 14, 0, 0]).unwrap();
            out.write_record(
                kind::BEGIN_D_VALS14,
                &[vec![0; 18], 1u32.to_le_bytes().to_vec()].concat(),
            )
            .unwrap();
            out.write_record(kind::D_VAL14, &rule).unwrap();
            out.write_record(kind::END_D_VALS14, &[]).unwrap();
            out.write_record(kind::FRT_END, &[]).unwrap();
        }
        out.write_record(k, data).unwrap();
    });
    opc.replace_part_payloads(vec![(uri.clone(), bytes.clone())])
        .unwrap();
    let p = Package::from_opc(opc).unwrap();
    let mut edit = p.edit().unwrap();
    edit.remove_sheet("Data").unwrap();
    let commit = edit.commit().unwrap();
    assert_eq!(
        super::extern_sheet_entries(commit.package())[3],
        (0, -1, -1)
    );
    assert_eq!(
        commit
            .package()
            .opc_package()
            .get_part(&uri)
            .unwrap()
            .blob(),
        bytes
    );
    assert_eq!(
        commit
            .package()
            .apply(&commit.patch().inverse())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap(),
        p.to_bytes().unwrap()
    );
}

#[test]
fn group_definitions_keep_their_local_name_and_follow_renumbering() {
    use litchi_core::sheet::WorkbookTrait as _;
    use litchi_xlsb::formula::{Group, GroupKind, ParsedFormula, Range};
    let mut builder = super::Builder::new();
    builder.add_worksheet(super::builder::Worksheet::new("Drop"));
    let mut keep = super::builder::Worksheet::new("Keep");
    for (col, kind) in [(0, GroupKind::Shared), (1, GroupKind::Array)] {
        keep.set_formula_group_binary(Group {
            kind,
            range: Range::new(0, 2, col, col).unwrap(),
            formula: ParsedFormula {
                rgce: vec![0x43, 2, 0, 0, 0],
                rgcb: vec![],
            },
            always_calculate: false,
            unused_flags: 0,
        })
        .unwrap();
    }
    builder.add_worksheet(keep);
    for name in ["Unused", "Amount"] {
        builder.add_named_range(
            super::NamedRange::new(name.into(), Some(0)).with_formula(vec![0x1e, 42, 0]),
        );
    }
    let book = builder.build().unwrap();
    let mut edit = book.edit().unwrap();
    edit.remove_sheet("Drop").unwrap();
    let commit = edit.commit().unwrap();
    let after = commit.package();
    assert_eq!(
        super::named_range_scopes(after),
        [("Amount".to_string(), u32::MAX)]
    );
    let sheet = after.workbook().unwrap().worksheet_by_index(0).unwrap();
    for row in 0..3 {
        for col in 0..2 {
            let cell = sheet.get_cell(row, col).unwrap();
            assert_eq!(cell.is_shared_formula(), col == 0);
            assert_eq!(
                cell.formula_definition_bytes(),
                Some(&[0x43, 1, 0, 0, 0][..])
            );
        }
    }
    let undo = after.apply(&commit.patch().inverse()).unwrap();
    assert_eq!(undo.package().to_bytes().unwrap(), book.to_bytes().unwrap());
}

#[test]
fn multiple_blocking_formulas_report_the_same_worksheet_on_reopen() {
    use litchi_xlsb::builder::{Builder, Worksheet};
    use litchi_xlsb::formula::{Group, GroupKind, ParsedFormula, Range};
    let mut builder = Builder::new();
    for id in 1..=3 {
        let mut sheet = Worksheet::new(format!("Source{id}"));
        sheet
            .set_formula_group_binary(Group {
                kind: GroupKind::Shared,
                range: Range::new(0, 1, 0, 0).unwrap(),
                formula: ParsedFormula {
                    rgce: vec![0x3a, 99, 0, 0, 0, 0, 0, 0, 0],
                    rgcb: Vec::new(),
                },
                always_calculate: false,
                unused_flags: 0,
            })
            .unwrap();
        builder.add_worksheet(sheet);
    }
    builder.add_worksheet(Worksheet::new("Drop"));
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    for _ in 0..8 {
        let book = Package::from_bytes(&bytes).unwrap();
        let mut edit = book.edit().unwrap();
        let message = edit.remove_sheet("Drop").unwrap_err().to_string();
        assert!(message.contains("shared formula on /sheet[1]"), "{message}");
        assert!(edit.commit().unwrap().patch().is_noop());
    }
}

#[test]
fn deleting_a_mapped_sheet_keeps_the_xml_map_in_its_source_encoding() {
    use litchi_xlsb::xml_maps::{self, CellReference, SingleCellBinding, XPath, XmlDataType};
    let info = xml_maps::parse_xml_map_info(
        br#"<MapInfo xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" SelectionNamespaces=""><Schema ID="s"/><Map ID="7" Name="Orders" RootElement="a" SchemaID="s" ShowImportExportValidationErrors="false" AutoFit="true" Append="false" PreserveSortAFLayout="true" PreserveFormat="true"/></MapInfo>"#,
        &xml_maps::XmlMapLimits::DEFAULT,
    ).unwrap();
    let mut builder = super::Builder::new();
    builder.set_xml_maps(info).unwrap();
    let mut mapped = super::builder::Worksheet::new("Mapped");
    mapped
        .set_single_cell_mapping(
            SingleCellBinding::new(
                1,
                1,
                CellReference::new(0, 0).unwrap(),
                7,
                XmlDataType::new(1).unwrap(),
                XPath::new("/a").unwrap(),
            )
            .unwrap(),
        )
        .unwrap();
    builder.add_worksheet(mapped);
    builder.add_worksheet(super::builder::Worksheet::new("Keep"));
    let book = builder.build().unwrap();
    let uri = PackURI::new("/xl/xmlMaps.xml").unwrap();
    for little in [true, false] {
        let source = wide_xml(&book, "xl/xmlMaps.xml", little);
        assert_eq!(source.xml_maps().unwrap().single_cell_tables().len(), 1);
        let mut edit = source.edit().unwrap();
        edit.remove_sheet("Mapped").unwrap();
        let result = edit.commit().unwrap();
        let saved = Package::from_bytes(&result.package().to_bytes().unwrap()).unwrap();
        let maps = saved.xml_maps().unwrap();
        assert_eq!(maps.maps().len(), 1);
        assert!(maps.single_cell_tables().is_empty());
        assert_eq!(
            saved.opc_package().get_part(&uri).unwrap().blob(),
            source.opc_package().get_part(&uri).unwrap().blob()
        );
        assert_eq!(
            result
                .package()
                .apply(&result.patch().inverse())
                .unwrap()
                .package()
                .to_bytes()
                .unwrap(),
            source.to_bytes().unwrap()
        );
    }
}

#[test]
fn a_chart_inside_a_three_dimensional_range_never_becomes_its_endpoint() {
    use super::{Position, extern_sheet_entries, kind, replace_workbook, rewrite_records};
    let source = super::chart_first_package();
    let mut edit = source.edit().unwrap();
    edit.move_sheet(Position::new(0), Position::new(1)).unwrap();
    let source = replace_workbook(edit.commit().unwrap().package(), |source, output| {
        *output = rewrite_records(source, |k, payload, writer| {
            let mut bytes = payload.to_vec();
            if k == kind::EXTERN_SHEET {
                let count = u32::from_le_bytes(bytes[..4].try_into().unwrap());
                bytes[..4].copy_from_slice(&(count + 1).to_le_bytes());
                bytes.extend([0i32, 0, 2].into_iter().flat_map(i32::to_le_bytes));
            }
            writer.write_record(k, &bytes).unwrap();
        });
    });
    for (from, to, expected) in [
        (0, None, (0, 1, 1)),
        (2, None, (0, 0, 0)),
        (0, Some(2), (0, 1, 1)),
        (2, Some(0), (0, 1, 1)),
    ] {
        let mut edit = source.edit().unwrap();
        if let Some(to) = to {
            edit.move_sheet(Position::new(from), Position::new(to))
                .unwrap();
        } else {
            edit.remove_sheet(from).unwrap();
        }
        assert_eq!(
            extern_sheet_entries(edit.commit().unwrap().package()).last(),
            Some(&expected)
        );
    }
}
