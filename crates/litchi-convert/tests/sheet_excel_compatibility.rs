//! Excel interoperability of formulas and styles converted from XLS.
#![cfg(feature = "sheet")]

use litchi_convert::{FileFormat, Options, convert};

fn xlsx(source: &[u8]) -> litchi_xlsx::Package {
    let result = convert(source, FileFormat::Xlsx, &Options::new()).unwrap();
    litchi_xlsx::Package::from_bytes(&result.output).unwrap()
}

#[test]
fn deleted_sheet_discards_the_cell_area_or_error_but_a_live_sheet_keeps_its_name() {
    let source = include_bytes!("../../../test-data/poi/test-data/spreadsheet/external_name.xls");
    let book = xlsx(source);
    let names = book.workbook_ref().defined_names();
    for (name, expected) in [
        ("CatCell", "#REF!"),
        ("Fixed", "#REF!"),
        ("WorkoutColumn", "#REF!"),
        ("NewWOCell", "#REF!"),
        ("FixedStart", "'Example YTP 1'!#REF!"),
        ("CatalogueSize", "'[1]Values Sheet'!$G$2"),
    ] {
        let item = names.iter().find(|n| n.name == name).unwrap();
        assert_eq!(item.reference, expected, "{name}");
    }
}

#[test]
fn a_deleted_sheet_in_a_cell_remains_an_error_formula_across_formats() {
    let source = include_bytes!("../../../test-data/poi/test-data/spreadsheet/50939.xls");
    let book = xlsx(source);
    let check = |book: &litchi_xlsx::Package| {
        let sheet = book.workbook_ref().sheets().nth(1).unwrap();
        assert!(matches!(
            sheet.cell("E2").unwrap(),
            litchi_xlsx::cell::View::Stored(litchi_xlsx::Cell::Formula(f)) if f.text() == "#REF!"
        ));
    };
    check(&book);
    for format in [FileFormat::Xls, FileFormat::Xlsb] {
        let binary = convert(&book.to_bytes().unwrap(), format, &Options::new()).unwrap();
        check(&xlsx(&binary.output));
    }
    let binary = convert(source, FileFormat::Xlsb, &Options::new()).unwrap();
    check(&xlsx(&binary.output));
}

#[test]
fn missing_external_sheet_is_not_a_workbook_qualified_cell() {
    let source = include_bytes!("../../../test-data/govdocs1/xls/728515.xls");
    let limits = litchi_xls::ExternalLinkLimits::new()
        .with_max_external_sheets(342)
        .unwrap();
    let result = convert(
        source,
        FileFormat::Xlsx,
        &Options::new().xls_external_link_limits(limits),
    )
    .unwrap();
    let book = litchi_xlsx::Package::from_bytes(&result.output).unwrap();
    let names = book.workbook_ref().defined_names();
    let area = names
        .iter()
        .find(|n| n.name == "_xlnm.Print_Area" && n.local_sheet_id.is_none())
        .unwrap();
    assert_eq!(area.reference, "#REF!");
}

#[test]
fn an_unnamed_font_omits_its_optional_name() {
    let source =
        include_bytes!("../../../test-data/libreoffice-core/sc/qa/unit/data/xls/tdf170189.xls");
    let result = convert(source, FileFormat::Xlsx, &Options::new()).unwrap();
    let archive = litchi_opc::OpcPackage::from_bytes(&result.output, Default::default()).unwrap();
    let part = archive
        .get_part(&litchi_opc::PackURI::new("/xl/styles.xml").unwrap())
        .unwrap();
    let styles = std::str::from_utf8(part.blob()).unwrap();
    assert!(styles.contains(r#"<name val="Arial"/>"#));
    assert!(!styles.contains(r#"<name val=""/>"#));
}

#[test]
fn a_sheetless_print_title_is_unavailable_but_the_local_title_is_preserved() {
    let source = include_bytes!("../../../test-data/poi/test-data/spreadsheet/41139.xls");
    let book = xlsx(source);
    let titles: Vec<_> = book
        .workbook_ref()
        .defined_names()
        .iter()
        .filter(|n| n.name == "_xlnm.Print_Titles")
        .map(|n| n.reference.as_str())
        .collect();
    assert_eq!(titles, ["ts!$1:$6", "#N/A"]);
}

#[test]
fn external_name_errors_leave_other_link_definitions_in_place() {
    let mut source =
        include_bytes!("../../../test-data/poi/test-data/spreadsheet/XRefCalc.xls").to_vec();
    // Keep the size of the ExternName record when changing the area to
    // ExtPtgAreaErr3D. Excel ignores its trailing coordinates.
    let area = [0x3b, 1, 0, 1, 0, 1, 0, 2, 0, 0, 0, 1, 0];
    let offset = source.windows(area.len()).position(|v| v == area).unwrap();
    source[offset] = 0x3d;
    let book = xlsx(&source);
    let mut links = book.edit_external_links().unwrap();
    let entries = links.entries().unwrap();
    let litchi_xlsx::external_links::Link::Workbook(link) = &entries[0].link else {
        panic!("expected a linked workbook");
    };
    assert_eq!(link.defined_names[0].refers_to.as_deref(), Some("#REF!"));
    assert_eq!(
        link.defined_names[1].refers_to.as_deref(),
        Some("MarkupSheet!$B$1")
    );

    let result = convert(&book.to_bytes().unwrap(), FileFormat::Xls, &Options::new()).unwrap();
    let binary = litchi_xls::Package::from_bytes(&result.output).unwrap();
    let links = binary.reader_ref().unwrap().external_links();
    let litchi_xls::NameBody::ExternalDefinedName { formula_bytes, .. } =
        links.external_names()[0].body()
    else {
        panic!("expected an external name");
    };
    assert_eq!(formula_bytes, &[0x1c, 0x17]);
}

#[test]
fn built_in_and_user_names_still_select_their_own_declarations() {
    let source = include_bytes!("../../../test-data/biff8/builtin-and-user-name.xls");
    let binary = convert(source, FileFormat::Xlsb, &Options::new()).unwrap();
    let book = xlsx(source);
    let names = book.workbook_ref().defined_names();
    let user = names.iter().find(|name| name.reference == "30").unwrap();
    assert!(!user.name.eq_ignore_ascii_case("Criteria"));
    let data = book.workbook_ref().sheets().next().unwrap();
    for (at, name) in [("A1", "_xlnm.Criteria"), ("C1", user.name.as_str())] {
        let Some(litchi_xlsx::Cell::Formula(f)) = data.cell(at).unwrap().stored() else {
            panic!("expected a formula at {at}");
        };
        assert_eq!(f.text(), format!("Data!{name}+1"));
    }

    // XLSB preserves the two declarations but reports that formulas
    // consuming sheet-local names keep their cached values only.
    let restored = xlsx(&binary.output);
    let restored_names = restored.workbook_ref().defined_names();
    assert_eq!(names.len(), restored_names.len());
    for (a, b) in names.iter().zip(restored_names) {
        assert_eq!((&a.name, &a.reference), (&b.name, &b.reference));
    }
    assert_eq!(
        binary
            .report
            .findings_in(litchi_convert::Category::Formulas)
            .filter(|f| f.reason == litchi_convert::Reason::CachedValueOnly)
            .count(),
        2
    );
}
