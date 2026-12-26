use super::*;
use crate::Code;
use crate::detect::{DetectedFormat, detect_format_smart};
use std::path::{Path, PathBuf};

fn fixture(relative: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(relative)
}

const FIXTURES: [&str; 3] = [
    "odf/corpus/calc-two-sheets.ods",
    "odf/corpus/calc-formulas.ods",
    "odf/corpus/calc-unicode-chinese.ods",
];

/// The byte route's first arm: the ODF package an ordinary ODS prepares,
/// which the byte opener adopts (`prepared_or_original`).
fn open_prepared(bytes: Vec<u8>) -> Ods {
    let prepared = litchi_odf_common::detect::prepared_or_original(
        bytes,
        litchi_odf_common::SourceLimits::default(),
    )
    .unwrap_or_else(|_| panic!("expected a prepared ODS package"));
    Ods::from_prepared(prepared, &OpenOptions::default()).expect("open prepared ODS")
}

/// The facade's `from_detected` arm, which re-parsed the bytes detection
/// retained: the unified byte route adopts the prepared package instead.
fn open_detected(bytes: Vec<u8>) -> Ods {
    assert!(matches!(
        detect_format_smart(bytes.clone(), &crate::detect::SourceLimits::default()),
        Some(DetectedFormat::Ods(_))
    ));
    match crate::open_bytes(bytes).expect("open detected ODS") {
        crate::File::Ods(handle) => handle,
        other => panic!("expected ODS, got {other:?}"),
    }
}

/// The path route: [`crate::open`] builds the source-backed owner.
#[cfg(any(unix, windows))]
fn open_source(path: &Path) -> Ods {
    match crate::open(path).expect("open ODS path") {
        crate::File::Ods(handle) => handle,
        other => panic!("expected ODS, got {other:?}"),
    }
}

fn assert_matches_leaf(ods: &Ods, leaf: &litchi_ods::Workbook, name: &str) {
    assert_eq!(
        ods.worksheet_names().expect("names"),
        leaf.sheet_names(),
        "{name}"
    );
    assert_eq!(
        ods.worksheet_count().expect("count"),
        leaf.sheet_count(),
        "{name}"
    );
    assert_eq!(
        ods.worksheets().expect("sheets").len(),
        leaf.sheets().len(),
        "{name}"
    );
    assert_eq!(
        ods.text().expect("text"),
        leaf.text().expect("leaf text"),
        "{name}"
    );
    assert_eq!(
        format!("{:?}", ods.metadata().expect("metadata").expect("Some")),
        format!("{:?}", leaf.metadata()),
        "{name}"
    );
    assert_eq!(
        &ods.tolerance_report().expect("report"),
        leaf.tolerance_report(),
        "{name}"
    );
}

#[test]
fn handle_is_one_pointer_and_shares_its_state() {
    assert_eq!(size_of::<Ods>(), size_of::<usize>());
    let ods = open_prepared(std::fs::read(fixture(FIXTURES[0])).expect("read"));
    let clone = ods.clone();
    assert!(Arc::ptr_eq(&ods.0, &clone.0));
    assert!(Arc::ptr_eq(&ods.0.inner, &clone.0.inner));
    assert_eq!(format!("{ods:?}"), r#"Ods { owner: "eager", .. }"#);
}

#[test]
fn byte_routes_match_the_leaf_reader() {
    for name in FIXTURES {
        let bytes = std::fs::read(fixture(name)).expect("read ODS fixture");
        let leaf = Package::from_bytes(&bytes)
            .expect("leaf ODS")
            .workbook()
            .expect("leaf ODS");
        assert!(leaf.sheet_count() > 0, "{name}");
        for ods in [open_prepared(bytes.clone()), open_detected(bytes)] {
            assert!(matches!(ods.owner(), OdsOwner::Eager { .. }));
            assert_matches_leaf(&ods, &leaf, name);
        }
    }
}

#[cfg(any(unix, windows))]
#[test]
fn source_route_matches_the_leaf_reader() {
    for name in FIXTURES {
        let path = fixture(name);
        let leaf = Package::from_bytes(&std::fs::read(&path).expect("read"))
            .expect("leaf ODS")
            .workbook()
            .expect("leaf ODS");
        let ods = open_source(&path);
        assert!(matches!(ods.owner(), OdsOwner::Source { .. }));
        assert_eq!(format!("{ods:?}"), r#"Ods { owner: "source", .. }"#);
        assert_matches_leaf(&ods, &leaf, name);
    }
}

#[cfg(any(unix, windows))]
#[test]
fn source_route_reports_a_changed_source_as_io_error() {
    let temporary = tempfile::Builder::new()
        .suffix(".ods")
        .tempfile()
        .expect("temporary ODS");
    let bytes = std::fs::read(fixture(FIXTURES[0])).expect("read");
    std::fs::write(temporary.path(), &bytes).expect("write ODS");
    let ods = open_source(temporary.path());

    let mut changed = bytes;
    changed.extend_from_slice(b"trailing bytes change the source revision");
    std::fs::write(temporary.path(), changed).expect("rewrite ODS");

    for error in [
        ods.worksheet_names().expect_err("names after change"),
        ods.worksheet_count().expect_err("count after change"),
        ods.worksheets().expect_err("sheets after change"),
        ods.text().expect_err("text after change"),
        ods.metadata().expect_err("metadata after change"),
    ] {
        assert_eq!(error.code(), Code::IoError, "{error}");
        assert!(matches!(error.leaf(), crate::error::Source::Core(_)));
        assert_eq!(error.format(), Some(FileFormat::Ods));
    }
}

#[test]
fn malformed_body_is_a_typed_odf_error() {
    let bytes = broken_package(litchi_odf_common::constants::ODF_SPREADSHEET);
    let Err(leaf_error) = Package::from_bytes(&bytes).and_then(|package| package.workbook()) else {
        panic!("a broken body must not open in the leaf");
    };
    let error = crate::open_bytes(bytes).expect_err("a broken body must not open");
    assert!(
        matches!(error.leaf(), crate::error::Source::Core(_)),
        "{error:?}"
    );
    assert_eq!(error.format(), Some(FileFormat::Ods));
    assert_eq!(error.message(), leaf_error.to_string());
}

/// A package with a valid `mimetype` and manifest and an unparsable body.
fn broken_package(mimetype: &str) -> Vec<u8> {
    use std::io::Write as _;

    let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    writer.start_file("mimetype", options).unwrap();
    writer.write_all(mimetype.as_bytes()).unwrap();
    writer.start_file("META-INF/manifest.xml", options).unwrap();
    writer
        .write_all(
            format!(
                r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="/" m:media-type="{mimetype}"/><m:file-entry m:full-path="content.xml" m:media-type="text/xml"/></m:manifest>"#
            )
            .as_bytes(),
        )
        .unwrap();
    writer.start_file("content.xml", options).unwrap();
    writer.write_all(b"<office:document-content>").unwrap();
    writer.finish().unwrap().into_inner()
}

/// A walk that wants only cells lists a sheet's content cells directly; it
/// must find exactly the cells, in the same order and with the same paths
/// and previews, that the phased sheet walk finds when it also lists rows,
/// columns and merges.
#[test]
fn cell_only_walks_match_the_phased_sheet_walk() {
    let mut fixtures: Vec<&str> = FIXTURES.to_vec();
    fixtures.extend([
        "odf/corpus/calc-cell-styles.ods",
        "odf/ods/grid-padding-package.ods",
        "odfdo/tests/samples/simple_table_named_range.ods",
    ]);
    for name in fixtures {
        let file =
            crate::open_bytes(std::fs::read(fixture(name)).expect("fixture")).expect("open ODS");
        let describe = |node: crate::node::Node<'_>| {
            let view = node.view();
            (
                node.kind(),
                node.path().to_string(),
                view.preview().expect("preview").map(|p| p.to_string()),
                view.text().expect("text").map(|text| text.into_owned()),
            )
        };
        let direct: Vec<_> = file
            .query("cell")
            .expect("query")
            .map(|node| describe(node.expect("node")))
            .collect();
        let phased: Vec<_> = file
            .query("cell, row, col, mergeCell")
            .expect("query")
            .map(|node| describe(node.expect("node")))
            .filter(|(kind, ..)| *kind == crate::vocab::ElementKind::Cell)
            .collect();
        assert!(!direct.is_empty(), "{name}: no cells");
        assert_eq!(direct, phased, "{name}");
    }
}

/// The binary-searched row runs find exactly the run `Sheet::cell`
/// finds, at every run boundary of every fixture sheet (including the
/// huge padding runs producers write).
#[test]
fn row_ends_find_the_runs_sheet_cell_finds() {
    let mut fixtures: Vec<&str> = FIXTURES.to_vec();
    fixtures.extend([
        "odf/corpus/calc-cell-styles.ods",
        "odf/ods/grid-padding-package.ods",
        "odfdo/tests/samples/simple_table_named_range.ods",
    ]);
    for name in fixtures {
        let file =
            crate::open_bytes(std::fs::read(fixture(name)).expect("fixture")).expect("open ODS");
        let crate::File::Ods(ods) = &file else {
            panic!("{name}: expected ODS");
        };
        for (position, sheet) in ods.worksheets().expect("sheets").iter().enumerate() {
            let ends = node::row_ends(ods, position as u32).expect("row ends");
            let mut rows = vec![0_usize];
            let mut end = 0_usize;
            for row in &sheet.rows {
                rows.extend([end.saturating_sub(1), end, end.saturating_add(1)]);
                end = end.saturating_add(row.repeat());
            }
            rows.extend([
                end.saturating_sub(1),
                end,
                end.saturating_add(7),
                usize::MAX,
            ]);
            let mut columns = vec![0_usize, 1, 2, 3, 1023, 1024, 16_383, 16_384];
            if let Some(row) = sheet.rows.first() {
                let mut end = 0_usize;
                for cell in &row.cells {
                    columns.extend([end.saturating_sub(1), end, end.saturating_add(1)]);
                    end = end.saturating_add(cell.repeat());
                }
            }
            for &row in &rows {
                for &column in &columns {
                    let expected = sheet.cell(row, column);
                    let found = ends.cell(sheet, row, column);
                    assert!(
                        match (expected, found) {
                            (Some(expected), Some(found)) => std::ptr::eq(expected, found),
                            (None, None) => true,
                            _ => false,
                        },
                        "{name} sheet {position}: ({row}, {column})"
                    );
                }
            }
        }
    }
}

/// Cell text keeps entity and character references through the unified layer.
#[test]
fn cell_text_keeps_entity_and_character_references() {
    let content = concat!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3"><office:body><office:spreadsheet>"#,
        r#"<table:table table:name="Sheet1"><table:table-row><table:table-cell office:value-type="string"><text:p>5 &lt; 6 &amp; caf&#233;</text:p></table:table-cell></table:table-row></table:table>"#,
        r#"</office:spreadsheet></office:body></office:document-content>"#,
    );
    let bytes = litchi_ods::Builder::new()
        .content_xml(content.to_string())
        .build()
        .unwrap()
        .to_bytes()
        .unwrap();
    let file = crate::open_bytes(bytes).expect("open");
    assert_eq!(file.text().expect("text"), "5 < 6 & café");
}

#[test]
fn column_defaults_are_indexed_without_revisiting_rows_for_formatting() {
    let row = r#"<table:table-row><table:table-cell office:value-type="float" office:value="5"/></table:table-row>"#;
    let xml = format!(
        concat!(
            r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
            r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "#,
            r#"xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3"><office:automatic-styles>"#,
            r#"<style:style style:name="Bold" style:family="table-cell"><style:text-properties fo:font-weight="bold"/></style:style>"#,
            r#"<style:style style:name="Italic" style:family="table-cell"><style:text-properties fo:font-style="italic"/></style:style>"#,
            r#"</office:automatic-styles><office:body><office:spreadsheet>"#,
            r#"<table:table table:name="Big"><table:table-column table:default-cell-style-name="Bold"/>{}</table:table>"#,
            r#"<table:table table:name="Small"><table:table-column-group><table:table-header-columns>"#,
            r#"<table:table-column table:number-columns-repeated="2" table:default-cell-style-name="Italic"/>"#,
            r#"</table:table-header-columns></table:table-column-group>{}</table:table>"#,
            r#"</office:spreadsheet></office:body></office:document-content>"#,
        ),
        row.repeat(512),
        row
    );
    // Ten XML events cover the prelude through office:body. Even one row
    // or sheet visited by this reader would exceed the event budget.
    let limits =
        litchi_odf_common::XmlStreamLimits::new(xml.len() as u64, 32, 10, 128, 4096).unwrap();
    let styles = litchi_ods::advanced::CellFormats::parse(&xml, limits).unwrap();
    assert_eq!(styles.get("Bold").unwrap().text.bold, Some(true));

    let package = litchi_ods::Builder::new().content_xml(xml).build().unwrap();
    let ods = open_prepared(package.as_bytes().to_vec());
    let file = crate::File::Ods(ods.clone());
    assert_eq!(file.query("cell[value=5]").unwrap().count(), 513);
    assert!(ods.cache().first_style.get().is_none());
    assert!(ods.cache().cell_formats.get().is_none());
    assert_eq!(ods.default_cell_style(1, 0, 1).unwrap(), Some("Italic"));
    assert_eq!(ods.default_cell_style(0, 0, 0).unwrap(), Some("Bold"));
    assert!(ods.cache().first_style.get().is_none());
    let cells: Vec<_> = file
        .query("cell[italic=true]")
        .unwrap()
        .map(|cell| cell.unwrap().path().to_string())
        .collect();
    assert_eq!(cells, ["/sheet[2]/A1"]);
}

/// The styles are read inside the source check, so properties listed after
/// the file changed do not silently lose their formatting.
#[cfg(any(unix, windows))]
#[test]
fn listed_properties_keep_formatting_when_the_source_changes_later() {
    let content = concat!(
        r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
        r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "#,
        r#"xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3"><office:automatic-styles>"#,
        r#"<style:style style:name="Bold" style:family="table-cell"><style:text-properties fo:font-weight="bold"/></style:style>"#,
        r#"</office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S"><table:table-row>"#,
        r#"<table:table-cell table:style-name="Bold" office:value-type="float" office:value="5"/>"#,
        r#"</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#,
    );
    let mut bytes = litchi_ods::Builder::new()
        .content_xml(content.to_owned())
        .build()
        .unwrap()
        .to_bytes()
        .unwrap();
    let temporary = tempfile::Builder::new().suffix(".ods").tempfile().unwrap();
    std::fs::write(temporary.path(), &bytes).unwrap();
    let file = crate::File::Ods(open_source(temporary.path()));
    let cell = file.query("cell").unwrap().next().unwrap().unwrap();
    let format = crate::node::Project::format(&cell).unwrap();
    bytes.push(0);
    std::fs::write(temporary.path(), &bytes).unwrap();
    let shown: Vec<_> = format
        .map(|entry| format!("{}={entry}", entry.key()))
        .collect();
    assert!(
        shown.iter().any(|entry| entry == "font.bold=true"),
        "{shown:?}"
    );
    assert!(crate::node::Project::format(&cell).is_err());
}

#[cfg(any(unix, windows))]
#[test]
fn chart_warning_does_not_materialize_the_source_package() {
    let file = crate::open(fixture("odf/charts/shared-axis.ods")).unwrap();
    let crate::File::Ods(handle) = &file else {
        panic!("expected an ODS workbook")
    };
    let OdsOwner::Source { package, .. } = handle.owner() else {
        panic!("expected a source-backed workbook")
    };
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message() == "dump skipped charts on /sheet[1]")
    );
    assert!(package.get().is_none());
}

/// The run index costs a second pass over the content, so only a cell that
/// holds character spans may ask for it.
#[test]
fn plain_cells_do_not_build_the_run_index() {
    let xml = concat!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
        r#"xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" "#,
        r#"office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:body><office:spreadsheet>"#,
        r#"<table:table table:name="Sheet1"><table:table-row table:number-rows-repeated="2">"#,
        r#"<table:table-cell office:value-type="string"><text:p>plain</text:p></table:table-cell>"#,
        r#"<table:table-cell office:value-type="string" table:number-columns-repeated="2"><text:p>one <text:span>two</text:span></text:p></table:table-cell>"#,
        r#"</table:table-row></table:table></office:spreadsheet></office:body></office:document>"#,
    );
    let file = crate::open_bytes(xml.as_bytes().to_vec()).expect("open");
    let crate::File::Ods(ods) = &file else {
        panic!("expected ODS");
    };
    let count = |node: &crate::node::Node<'_>| {
        let count = crate::node::Project::child_count(node, &crate::node::ViewOptions::default());
        count.unwrap().unwrap_or(0)
    };
    let runs = |path: &str| count(&file.get(path).unwrap());
    for path in ["/Sheet1/A1", "/Sheet1/A2", "/Sheet1/D1"] {
        assert_eq!(runs(path), 0, "{path}");
    }
    let plain = file.query("cell[text=plain]").unwrap();
    for cell in plain {
        assert_eq!(count(&cell.unwrap()), 0);
    }
    assert!(ods.cache().runs.get().is_none());
    for path in ["/Sheet1/B1", "/Sheet1/C2"] {
        assert_eq!(runs(path), 2, "{path}");
    }
    assert!(ods.cache().runs.get().is_some());
}

#[cfg(any(unix, windows))]
#[test]
fn crop_does_not_materialize_the_source_package() {
    let image = fixture("officecli/examples/word/pictures-logo.png");
    let file = crate::create(FileFormat::Ods)
        .unwrap()
        .add(
            "/Sheet1",
            crate::NewNode::wire("picture")
                .prop(crate::Key::wire("src"), image.to_str().unwrap())
                .prop(crate::Key::wire("cropLeft"), 10),
        )
        .unwrap()
        .file;
    let path = tempfile::Builder::new().suffix(".ods").tempfile().unwrap();
    std::fs::write(path.path(), file.to_bytes().unwrap()).unwrap();
    let file = crate::open(path.path()).unwrap();
    let crate::File::Ods(handle) = &file else {
        panic!()
    };
    let OdsOwner::Source { package, .. } = handle.owner() else {
        panic!()
    };
    assert_eq!(file.query("shape").unwrap().count(), 0);
    assert!(package.get().is_none());
    let pic = file.get("/Sheet1/picture[1]").unwrap();
    let edge = pic
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == "cropLeft")
        .unwrap();
    assert_eq!(edge.value().to_string(), "10");
    assert!(package.get().is_none());
    assert!(
        file.dump()
            .unwrap()
            .items()
            .iter()
            .any(|item| item.kind.as_deref() == Some("picture"))
    );
    assert!(package.get().is_none());
}
