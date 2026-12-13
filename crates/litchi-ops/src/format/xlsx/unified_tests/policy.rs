//! Source freshness and identity policy at the unified XLSX boundary.
use super::{REL, SML, SheetPart, both, data_sheet, get, kitchen, small_sheet, styles, workbook};
use crate::{Code, File, OpenOptions};
use litchi_core::{ReadAt, SourceVersion};
use std::io;
use std::sync::{
    Arc,
    atomic::{AtomicU64, Ordering},
};

struct Source {
    bytes: Vec<u8>,
    revision: AtomicU64,
}
impl ReadAt for Source {
    fn len(&self) -> io::Result<u64> {
        Ok(self.bytes.len() as u64)
    }
    fn read_at(&self, offset: u64, out: &mut [u8]) -> io::Result<usize> {
        let start = usize::try_from(offset).unwrap_or(usize::MAX);
        let data = self.bytes.get(start..).unwrap_or_default();
        let count = out.len().min(data.len());
        out[..count].copy_from_slice(&data[..count]);
        Ok(count)
    }
    fn version(&self) -> io::Result<SourceVersion> {
        Ok(SourceVersion::new(56, self.revision.load(Ordering::SeqCst)))
    }
}

#[test]
fn retained_nodes_and_lazy_reads_refuse_changed_sources() {
    let source = Arc::new(Source {
        bytes: kitchen(),
        revision: AtomicU64::new(0),
    });
    let package = litchi_opc::SourceBackedPackage::from_read_at(
        source.clone(),
        litchi_opc::SourceLimits::default(),
        litchi_opc::SourceCacheLimits::default(),
        litchi_opc::SourceReadPolicy::exact(),
        None,
    )
    .unwrap();
    let handle = super::Xlsx::from_source_package(package, &OpenOptions::default()).unwrap();
    let file = File::Xlsx(handle);
    let sheet = file.get("/Data").unwrap();
    let cell = file.get("/Data/B2").unwrap();
    let _warm = cell.view().format().unwrap();
    assert!(cell.as_xlsx().unwrap().cell_format().unwrap().is_some());
    let mut children = sheet.children();
    assert!(children.next().unwrap().is_ok());
    let mut matches = file.query("cell").unwrap();
    assert!(matches.next().unwrap().is_ok());
    source.revision.store(1, Ordering::SeqCst);
    assert_eq!(file.root().unwrap_err().code(), Code::IoError);
    assert_eq!(cell.view().text().unwrap_err().code(), Code::IoError);
    assert_eq!(cell.view().format().unwrap_err().code(), Code::IoError);
    assert_eq!(
        cell.as_xlsx().unwrap().cell_format().unwrap_err().code(),
        Code::IoError
    );
    assert_eq!(
        sheet.as_xlsx().unwrap().sheet_name().unwrap_err().code(),
        Code::IoError
    );
    assert_eq!(children.next().unwrap().unwrap_err().code(), Code::IoError);
    assert!(children.next().is_none());
    assert_eq!(matches.next().unwrap().unwrap_err().code(), Code::IoError);
    assert!(matches.next().is_none());
    assert_eq!(
        file.view(crate::view::Mode::Text).unwrap_err().code(),
        Code::IoError
    );
    assert_eq!(
        file.view_json(crate::view::Mode::Stats).unwrap_err().code(),
        Code::IoError
    );
}

#[test]
fn typed_cell_format_preserves_gradient_geometry_and_all_color_kinds() {
    use litchi_xlsx::style::cell_format::{Color, GradientKind, Tint};

    let styles = styles().replace(
        r#"<patternFill patternType="lightGray"><fgColor theme="4" tint="0.4"/><bgColor rgb="FF0000FF"/></patternFill>"#,
        r#"<gradientFill type="path" degree="45.5" left="0.1" right="0.2" top="0.3" bottom="0.4"><stop position="0"><color rgb="80112233" tint="-0.25"/></stop><stop position="0.2"><color theme="4" tint="0.5"/></stop><stop position="0.65"><color indexed="12"/></stop><stop position="0.9"><color auto="0"/></stop><stop position="1"><color tint="0.1"/></stop></gradientFill>"#,
    );
    let bytes = workbook(
        &[small_sheet(
            "One",
            r#"<row r="1"><c r="A1" s="4"><v>1</v></c><c r="B1"><v>2</v></c><c r="D1" s="0"><v>3</v></c></row>"#,
        )],
        "",
        &[],
        &styles,
    );
    for handle in both(&bytes) {
        let file = File::Xlsx(handle);
        let cell = file.get("/One/A1").unwrap();
        let node = cell.as_xlsx().unwrap();
        let format = node.cell_format().unwrap().unwrap();
        assert!(std::ptr::eq(format, node.cell_format().unwrap().unwrap()));
        let gradient = format.fill().unwrap().gradient().unwrap();
        assert_eq!(gradient.kind(), GradientKind::Path);
        assert_eq!(gradient.degree(), 45.5);
        assert_eq!(gradient.left(), 0.1);
        assert_eq!(gradient.right(), 0.2);
        assert_eq!(gradient.top(), 0.3);
        assert_eq!(gradient.bottom(), 0.4);
        let stops = gradient.stops();
        assert_eq!(stops.len(), 5);
        for (stop, position) in stops.iter().zip([0.0, 0.2, 0.65, 0.9, 1.0]) {
            assert_eq!(stop.position(), position);
        }
        assert_eq!(
            stops[0].color(),
            Color::argb(0x80, 0x11, 0x22, 0x33).with_tint(Tint::new(-0.25).unwrap())
        );
        assert_eq!(
            stops[1].color(),
            Color::theme(4).with_tint(Tint::new(0.5).unwrap())
        );
        assert_eq!(stops[2].color(), Color::indexed(12));
        assert_eq!(stops[3].color(), Color::auto_value(false));
        assert_eq!(
            stops[4].color(),
            Color::default_base().with_tint(Tint::new(0.1).unwrap())
        );
        assert!(
            file.get("/One/D1")
                .unwrap()
                .as_xlsx()
                .unwrap()
                .cell_format()
                .unwrap()
                .unwrap()
                .is_base()
        );
        for path in ["/One", "/One/B1", "/One/C1"] {
            assert!(
                file.get(path)
                    .unwrap()
                    .as_xlsx()
                    .unwrap()
                    .cell_format()
                    .unwrap()
                    .is_none()
            );
        }
    }
}

#[test]
fn scoped_defined_names_require_unambiguous_selection() {
    let bytes = workbook(
        &[small_sheet("One", ""), small_sheet("Two", "")],
        r#"<definedNames><definedName name="Shared" localSheetId="0">One!$A$1</definedName><definedName name="SHARED" localSheetId="1">Two!$A$1</definedName></definedNames>"#,
        &[],
        &styles(),
    );
    for file in both(&bytes) {
        assert_eq!(
            get(&file, "/namedrange[shared]").unwrap_err().code(),
            Code::InvalidPath
        );
        assert_eq!(
            get(&file, "/namedrange[1]").unwrap().path().to_string(),
            "/namedrange[1]"
        );
        assert_eq!(
            get(&file, "/namedrange[2]").unwrap().path().to_string(),
            "/namedrange[2]"
        );
    }
}

#[test]
fn duplicate_table_names_do_not_select_the_first_match() {
    let mut first = data_sheet();
    let mut second = data_sheet();
    first.name = "One";
    second.name = "Two";
    let bytes = workbook(&[first, second], "", super::STRINGS, &styles());
    for file in both(&bytes) {
        let error = get(&file, "/table[@name=Sales]").unwrap_err();
        assert_eq!(error.code(), Code::InvalidPath);
        assert!(!format!("{error:?}").contains("Sales"));
        assert!(!error.to_string().contains("Sales"));
    }
}

#[test]
fn native_format_ids_require_explicit_raw_query() {
    for handle in both(&kitchen()) {
        let file = File::Xlsx(handle);
        let error = file.query("cell[numFmtId=164]").unwrap_err();
        assert_eq!(error.code(), Code::InvalidSelector);
        let raw = crate::query::raw::query("cell[numFmtId=164]").unwrap();
        let paths: Vec<_> = file
            .query(raw)
            .unwrap()
            .map(|node| node.unwrap().path().to_string())
            .collect();
        assert_eq!(paths, ["/sheet[1]/B2", "/sheet[1]/D2"]);
        let semantic: Vec<_> = file
            .query("cell[numberformat='0.00%']")
            .unwrap()
            .map(|node| node.unwrap().path().to_string())
            .collect();
        assert_eq!(semantic, paths);
        let node = file.get("/Data/B2").unwrap();
        assert!(
            node.view()
                .format()
                .unwrap()
                .all(|prop| prop.key() != "numFmtId")
        );
        assert!(
            !serde_json::to_string(&file.capabilities())
                .unwrap()
                .contains("numFmtId")
        );
    }
}

#[test]
fn malformed_table_bands_are_not_silently_empty_header_candidates() {
    let mut sheet = data_sheet();
    sheet.table = sheet.table.map(|xml| {
        xml.replace(
            "totalsRowShown=\"0\"",
            "totalsRowShown=\"1\" totalsRowCount=\"100\"",
        )
    });
    let bytes = workbook(&[sheet], "", super::STRINGS, &styles());
    for handle in both(&bytes) {
        let file = File::Xlsx(handle);
        let result = file
            .query("row[Sales>0]")
            .unwrap()
            .collect::<crate::Result<Vec<_>>>();
        assert_eq!(result.unwrap_err().code(), Code::CorruptFile);
    }
}

#[test]
fn unmodeled_cells_are_not_misclassified_as_numbers() {
    let bytes = workbook(
        &[small_sheet(
            "Data",
            r#"<row r="1"><c r="A1" t="vendor"><v>7</v></c></row>"#,
        )],
        "",
        &[],
        &styles(),
    );
    for handle in both(&bytes) {
        let file = File::Xlsx(handle);
        let node = file.get("/sheet[1]/A1").unwrap();
        let props: Vec<_> = node.view().format().unwrap().collect();
        assert_eq!(
            props
                .iter()
                .find(|prop| prop.key() == "type")
                .unwrap()
                .value()
                .as_str(),
            Some("Unknown")
        );
        assert_eq!(file.query("cell[type=Unknown]").unwrap().count(), 1);
    }
}

/// A source that counts its version observations and can be changed.
struct Counted {
    bytes: Vec<u8>,
    revision: AtomicU64,
    versions: AtomicU64,
}
impl ReadAt for Counted {
    fn len(&self) -> io::Result<u64> {
        Ok(self.bytes.len() as u64)
    }
    fn read_at(&self, offset: u64, out: &mut [u8]) -> io::Result<usize> {
        let start = usize::try_from(offset).unwrap_or(usize::MAX);
        let data = self.bytes.get(start..).unwrap_or_default();
        let count = out.len().min(data.len());
        out[..count].copy_from_slice(&data[..count]);
        Ok(count)
    }
    fn version(&self) -> io::Result<SourceVersion> {
        self.versions.fetch_add(1, Ordering::SeqCst);
        Ok(SourceVersion::new(57, self.revision.load(Ordering::SeqCst)))
    }
}

/// Observations of a header-row query's second full run over a `Data`
/// sheet with a `Sales` header and `rows` rows of 10, and its match count.
fn observed_header_query(rows: u32) -> (usize, u64) {
    let last = rows + 1;
    let mut xml = format!(
        r#"<worksheet xmlns="{SML}" xmlns:r="{REL}"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>"#
    );
    for row in 2..=last {
        xml.push_str(&format!(
            r#"<row r="{row}"><c r="A{row}" t="s"><v>2</v></c><c r="B{row}"><v>10</v></c></row>"#
        ));
    }
    xml.push_str(
        r#"</sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>"#,
    );
    let table = format!(
        r#"<table xmlns="{SML}" id="1" name="Sales" displayName="Sales" ref="A1:B{last}" totalsRowShown="0"><autoFilter ref="A1:B{last}"/><tableColumns count="2"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Sales"/></tableColumns></table>"#
    );
    let sheet = SheetPart {
        name: "Data",
        state: None,
        xml,
        table: Some(table),
    };
    let source = Arc::new(Counted {
        bytes: workbook(&[sheet], "", &["Region", "Sales", "East"], &styles()),
        revision: AtomicU64::new(0),
        versions: AtomicU64::new(0),
    });
    let package = litchi_opc::SourceBackedPackage::from_read_at(
        source.clone(),
        litchi_opc::SourceLimits::default(),
        litchi_opc::SourceCacheLimits::default(),
        litchi_opc::SourceReadPolicy::exact(),
        None,
    )
    .unwrap();
    let handle = super::Xlsx::from_source_package(package, &OpenOptions::default()).unwrap();
    let file = File::Xlsx(handle);
    let matches = file.query("row[Sales>5]").unwrap().count();
    let before = source.versions.load(Ordering::SeqCst);
    assert_eq!(file.query("row[Sales>5]").unwrap().count(), matches);
    (matches, source.versions.load(Ordering::SeqCst) - before)
}

/// A header-row query probes each row of the bound block
/// through the sheet's cached grid. Inside the query step those probes
/// share the step's closing check instead of re-entering the leaf's fenced
/// grid read, so each further matching row costs its one per-match check
/// and nothing more. A change between two
/// pulls still fails the next pull.
#[test]
fn header_row_probes_share_the_step_check() {
    let (small_matches, small) = observed_header_query(10);
    let (large_matches, large) = observed_header_query(20);
    assert_eq!((small_matches, large_matches), (10, 20));
    assert_eq!(large - small, 10, "{small} -> {large}");

    let source = Arc::new(Counted {
        bytes: kitchen(),
        revision: AtomicU64::new(0),
        versions: AtomicU64::new(0),
    });
    let package = litchi_opc::SourceBackedPackage::from_read_at(
        source.clone(),
        litchi_opc::SourceLimits::default(),
        litchi_opc::SourceCacheLimits::default(),
        litchi_opc::SourceReadPolicy::exact(),
        None,
    )
    .unwrap();
    let handle = super::Xlsx::from_source_package(package, &OpenOptions::default()).unwrap();
    let file = File::Xlsx(handle);
    let paths = file
        .query("row[Sales>1000]")
        .unwrap()
        .map(|node| node.unwrap().path().to_string())
        .collect::<Vec<_>>();
    assert_eq!(paths, ["/sheet[1]/row[2]", "/sheet[1]/row[5]"]);
    let mut matches = file.query("row[Sales>1000]").unwrap();
    assert!(matches.next().unwrap().is_ok());
    source.revision.store(1, Ordering::SeqCst);
    assert_eq!(matches.next().unwrap().unwrap_err().code(), Code::IoError);
    assert!(matches.next().is_none());
}

#[test]
fn volatile_is_not_a_declaration_kind_setter() {
    let file = crate::open_bytes(kitchen()).unwrap();
    assert!(
        file.set(
            "/namedrange[2]",
            crate::props! {crate::Key::wire("volatile")=>true}
        )
        .is_err()
    );
}

fn assert_name_edit_refused(input: &[u8], path: &str, scope: &str) {
    let pkg = litchi_xlsx::Package::from_bytes(input).unwrap();
    let used = pkg.workbook_ref().defined_name_dependency(0);
    assert!(
        matches!(&used,Ok(Some(location)) if location==path),
        "{path}: {used:?}"
    );
    for mode in [crate::SourceMode::Auto, crate::SourceMode::Eager] {
        let file =
            crate::open_bytes_with(input.to_vec(), &OpenOptions::new().source_mode(mode)).unwrap();
        for result in [
            file.remove("/namedrange[1]"),
            file.set(
                "/namedrange[1]",
                crate::props! {crate::Key::wire("name")=>"Other1"},
            ),
            file.set(
                "/namedrange[1]",
                crate::props! {crate::Key::wire("scope")=>scope},
            ),
        ] {
            let err = result.unwrap_err();
            assert_eq!(err.code(), Code::InvalidArgument, "{err}");
            assert!(err.message().contains(path), "{err}");
        }
    }
    let source = litchi_xlsx::SourceBackedWorkbook::from_read_at(Arc::new(
        litchi_core::OwnedSource::new(input.to_vec()),
    ))
    .unwrap();
    let mut edit = source.edit_defined_names().unwrap();
    let before = edit.defined_names().unwrap().to_vec();
    assert!(matches!(edit.clear(), Err(litchi_xlsx::Error::Refused(_))));
    assert_eq!(edit.defined_names().unwrap(), before);
}

#[test]
fn name_guard_checks_macro_cells_and_rules_on_both_macro_sheet_kinds() {
    use super::{CT_PREFIX, PACKAGE_REL};
    for kind in ["Macrosheet", "IntlMacrosheet"] {
        for (body, path) in [
            (
                r#"<sheetData><row r="1"><c r="A1"><f>Rate*2</f><v>26</v></c></row></sheetData>"#,
                "A1",
            ),
            (
                r#"<sheetData/><conditionalFormatting sqref="D4"><cfRule type="expression" priority="1"><formula>Rate&gt;5</formula></cfRule></conditionalFormatting>"#,
                "cf[1]",
            ),
            (
                r#"<sheetData/><dataValidations count="1"><dataValidation type="whole" operator="greaterThan" sqref="D4"><formula1>Rate</formula1></dataValidation></dataValidations>"#,
                "validation[1]",
            ),
        ] {
            let types = format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="{CT_PREFIX}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{CT_PREFIX}.worksheet+xml"/><Override PartName="/xl/macrosheets/sheet1.xml" ContentType="application/vnd.ms-excel.{}+xml"/></Types>"#,
                kind.to_lowercase()
            );
            let root = format!(
                r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#
            );
            let book = format!(
                r#"<workbook xmlns="{SML}" xmlns:r="{REL}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Macro1" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="Rate">13</definedName></definedNames></workbook>"#
            );
            let rels = format!(
                r#"<Relationships xmlns="{PACKAGE_REL}"><Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2006/relationships/xl{kind}" Target="macrosheets/sheet1.xml"/></Relationships>"#
            );
            let sheet = format!(r#"<worksheet xmlns="{SML}"><sheetData/></worksheet>"#);
            let macro_sheet = format!(
                r#"<xm:macrosheet xmlns="{SML}" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">{body}</xm:macrosheet>"#
            );
            let bytes = super::zip(&[
                ("[Content_Types].xml", types.as_bytes()),
                ("_rels/.rels", root.as_bytes()),
                ("xl/workbook.xml", book.as_bytes()),
                ("xl/_rels/workbook.xml.rels", rels.as_bytes()),
                ("xl/worksheets/sheet1.xml", sheet.as_bytes()),
                ("xl/macrosheets/sheet1.xml", macro_sheet.as_bytes()),
            ]);
            assert_name_edit_refused(&bytes, &format!("/sheet[2]/{path}"), "Data");
            let file = crate::open_bytes(bytes).unwrap();
            file.set(
                "/namedrange[1]",
                crate::props! {crate::Key::wire("comment")=>"retained"},
            )
            .unwrap();
        }
    }
}

fn pivot_name_source(local: bool, sheet: &str) -> Vec<u8> {
    use litchi_opc::{OpcPackage, PackURI};
    let source =
        include_bytes!("../../../../../../test-data/ooxml/xlsx/ExcelPivotTableSample.xlsx");
    let mut package = OpcPackage::from_bytes(source, Default::default()).unwrap();
    let scope = if local { r#" localSheetId="0""# } else { "" };
    let mut changes = Vec::new();
    for (path, needle, value) in [
        (
            "/xl/workbook.xml",
            "</sheets>",
            format!(
                r#"</sheets><definedNames><definedName name="PivotSrc"{scope}>Tabelle1!$A$1:$C$4</definedName></definedNames>"#
            ),
        ),
        (
            "/xl/pivotCache/pivotCacheDefinition1.xml",
            r#"<worksheetSource ref="A1:C4" sheet="Tabelle1"/>"#,
            format!(r#"<worksheetSource name="PivotSrc"{sheet}/>"#),
        ),
    ] {
        let uri = PackURI::new(path).unwrap();
        let xml = std::str::from_utf8(package.get_part(&uri).unwrap().blob()).unwrap();
        assert!(xml.contains(needle));
        changes.push((uri, xml.replace(needle, &value).into_bytes()));
    }
    package.replace_part_payloads(changes).unwrap();
    let mut bytes = vec![];
    package.write_to(&mut bytes).unwrap();
    bytes
}

#[test]
fn name_guard_checks_scoped_pivot_cache_sources() {
    for (local, sheet) in [(false, ""), (true, r#" sheet="Tabelle1""#)] {
        assert_name_edit_refused(
            &pivot_name_source(local, sheet),
            "/pivotcache[1]",
            "Tabelle2",
        );
    }
    // A local declaration on another tab cannot supply this source.
    let input = pivot_name_source(true, r#" sheet="Tabelle2""#);
    let wb = litchi_xlsx::Package::from_bytes(&input).unwrap();
    assert_eq!(wb.workbook_ref().defined_name_dependency(0).unwrap(), None);
}

#[test]
fn name_guard_checks_table_column_formulas() {
    for tag in ["calculatedColumnFormula", "totalsRowFormula"] {
        let mut sheet = small_sheet("Data", "");
        sheet.table = Some(format!(
            r#"<table xmlns="{SML}" id="1" displayName="Items" name="Items" ref="A1:A3"><tableColumns count="1"><tableColumn id="1" name="Col"><{tag}>Rate*2</{tag}></tableColumn></tableColumns></table>"#
        ));
        let input = workbook(
            &[sheet, small_sheet("Elsewhere", "")],
            r#"<definedNames><definedName name="Rate">13</definedName></definedNames>"#,
            &[],
            &styles(),
        );
        assert_name_edit_refused(&input, "/xl/tables/table1.xml", "Elsewhere");
    }
}

fn support_name_package(content_type: &str, xml: &str) -> Vec<u8> {
    use litchi_opc::{OpcPackage, PackURI, part::BlobPart};
    let source = workbook(
        &[small_sheet("Data", ""), small_sheet("Other", "")],
        r#"<definedNames><definedName name="Rate">13</definedName></definedNames>"#,
        &[],
        &styles(),
    );
    let mut package = OpcPackage::from_bytes(&source, Default::default()).unwrap();
    package
        .try_add_part(Box::new(BlobPart::new(
            PackURI::new("/xl/dependency.xml").unwrap(),
            content_type.into(),
            xml.as_bytes().to_vec(),
        )))
        .unwrap();
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    bytes
}

#[test]
fn name_guard_protects_connection_parameters_and_opaque_catalogs() {
    let input = support_name_package(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml",
        r#"<connections><connection><parameters><parameter parameterType="cell" cell="Rate"/></parameters></connection></connections>"#,
    );
    assert_name_edit_refused(&input, "/xl/dependency.xml", "Other");
    for content_type in [
        "application/vnd.openxmlformats-officedocument.model+data",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml",
        "application/vnd.ms-excel.slicerCache+xml",
        "application/vnd.ms-excel.timelineCache+xml",
    ] {
        let bytes = support_name_package(content_type, "<opaque/>");
        let pkg = litchi_xlsx::Package::from_bytes(&bytes).unwrap();
        let mut edit = pkg.edit_worksheet_settings(Default::default()).unwrap();
        assert!(
            matches!(
                edit.replace_defined_names(&[]),
                Err(litchi_xlsx::Error::Refused(_))
            ),
            "{content_type}"
        );
        let mut proposed = pkg.workbook_ref().defined_names().to_vec();
        proposed[0].comment = Some("metadata".into());
        assert!(edit.replace_defined_names(&proposed).unwrap());
        assert_eq!(
            edit.commit()
                .unwrap()
                .into_package()
                .workbook_ref()
                .defined_names(),
            proposed
        );
    }
}

#[test]
fn name_guard_distinguishes_external_definitions_from_local_consumers() {
    let bytes = support_name_package(
        litchi_opc::constants::content_type::SML_EXTERNAL_LINK,
        r#"<externalLink><externalBook><definedNames><definedName name="Rate" refersTo="Data!$C$1"/></definedNames></externalBook></externalLink>"#,
    );
    let pkg = litchi_xlsx::Package::from_bytes(&bytes).unwrap();
    assert_eq!(pkg.workbook_ref().defined_name_dependency(0).unwrap(), None);
}
