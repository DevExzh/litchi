//! Native cache refresh is bounded and distinct from application layout or external execution.
#![cfg(all(
    feature = "doc",
    feature = "docx",
    feature = "rtf",
    feature = "ppt",
    feature = "pptx",
    feature = "xls",
    feature = "xlsx",
    feature = "xlsb",
    feature = "eval"
))]
use litchi_ops::refresh::{Clock, Options, PageNumbers, Status};
use litchi_ops::{Code, File, NewNode, OpenOptions, SourceMode, props};
use std::{
    collections::BTreeMap,
    io::{Cursor, Write},
    path::Path,
};
fn native(relative: &str, mode: SourceMode) -> File {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office")
        .join(relative);
    let options = OpenOptions::new().source_mode(mode);
    if mode == SourceMode::Auto {
        litchi_ops::open_with(&path, &options).unwrap()
    } else {
        litchi_ops::open_bytes_with(std::fs::read(path).unwrap(), &options).unwrap()
    }
}
#[test]
fn native_blank_string_formula_cache_is_present_and_does_not_trigger_refresh() {
    use litchi_ops::calc::{Origin, Value};
    for ext in ["xls", "xlsx", "xlsb"] {
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let f = native(&format!("excel/excel-values-formulas-chart.{ext}"), mode);
            let before = f.to_bytes().unwrap();
            let cached = f
                .evaluate("Sheet1!B18", &litchi_ops::calc::Options::new())
                .unwrap();
            assert_eq!(
                cached.origin(),
                Origin::Cached,
                "{ext} {mode:?}: blank string is a saved value"
            );
            assert_eq!(cached.value(), &Value::Text(String::new()));
            let c = f.refresh(&Options::new().write_cache(true)).unwrap();
            assert!(
                c.patch().is_noop(),
                "{ext} {mode:?}: a current cache was rewritten"
            );
            assert!(c.file().to_bytes().unwrap() == before);
        }
    }
}

#[test]
fn native_chart_tabs_keep_cross_sheet_calculation_and_refresh_positions() {
    use litchi_ops::calc::Value;
    for ext in ["xls", "xlsx", "xlsb"] {
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let f = native(&format!("excel/excel-values-formulas-chart.{ext}"), mode);
            let v = f
                .evaluate(
                    "Sheet2!B3",
                    &litchi_ops::calc::Options::new().recalculate(true),
                )
                .unwrap();
            assert_eq!(v.value(), &Value::Number(49.75), "{ext} {mode:?}");
            let source = f.to_bytes().unwrap();
            let report = f.recalculate(&litchi_ops::calc::Options::new()).unwrap();
            assert_eq!(report.formulas().len(), 16);
            assert_eq!(
                report.formulas().iter().filter(|f| f.sheet() == 1).count(),
                14
            );
            assert_eq!(
                report.formulas().iter().filter(|f| f.sheet() == 2).count(),
                2
            );
            let error = f
                .evaluate("/sheet[1]/A1", &litchi_ops::calc::Options::new())
                .unwrap_err();
            assert_eq!(
                error.code(),
                if ext == "xls" {
                    Code::UnsupportedCapability
                } else {
                    Code::UnsupportedType
                },
                "{ext} {mode:?}"
            );
            if ext == "xlsx" {
                let name = f.workbook().unwrap().worksheet_names().unwrap()[0].clone();
                let invalid = f
                    .set(
                        "Sheet1!Z100",
                        props! {litchi_ops::Key::wire("formula") => format!("'{}'!A1", name.replace("'", "''"))},
                    )
                    .unwrap();
                assert_eq!(
                    invalid
                        .evaluate(
                            "Sheet1!Z100",
                            &litchi_ops::calc::Options::new().recalculate(true)
                        )
                        .unwrap_err()
                        .code(),
                    Code::UnsupportedCapability
                );
            }
            assert!(f.to_bytes().unwrap() == source);
            let c = f.refresh(&Options::new()).unwrap();
            assert!(
                c.value()
                    .fields()
                    .iter()
                    .any(|field| field.location() == Some("Sheet2!B3")),
                "{ext}: trailing worksheet omitted or mislabeled"
            );
        }
    }
}

fn source_bytes(relative: &str) -> Vec<u8> {
    std::fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/microsoft-office")
            .join(relative),
    )
    .unwrap()
}
fn members(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    let p = litchi_opc::phys_pkg::OwnedPhysPkgReader::from_bytes(
        bytes.to_vec(),
        litchi_opc::SourceLimits::default(),
    )
    .unwrap();
    p.member_names()
        .unwrap()
        .into_iter()
        .map(|n| {
            let b = p.read_member(&n).unwrap();
            (n, b)
        })
        .collect()
}
fn xml_derivative(bytes: &[u8], name: &str, change: impl FnOnce(&str) -> String) -> Vec<u8> {
    let mut parts = members(bytes);
    let value = change(std::str::from_utf8(&parts[name]).unwrap());
    parts.insert(name.into(), value.into_bytes());
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, data) in &parts {
        writer
            .start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        writer.write_all(data).unwrap();
    }
    let bytes = writer.finish().unwrap().into_inner();
    assert!(members(&bytes) == parts);
    bytes
}
fn streams(bytes: &[u8]) -> BTreeMap<Vec<String>, Vec<u8>> {
    let mut ole =
        litchi_cfb::OleFile::open(Cursor::new(bytes), litchi_cfb::OleFileLimits::default())
            .unwrap();
    ole.list_streams()
        .into_iter()
        .map(|n| {
            let b = ole
                .open_stream(&n.iter().map(String::as_str).collect::<Vec<_>>())
                .unwrap();
            (n, b)
        })
        .collect()
}
fn preserve_except(a: &[u8], b: &[u8], allowed: &[&str]) {
    let a = members(a);
    let b = members(b);
    assert_eq!(a.keys().collect::<Vec<_>>(), b.keys().collect::<Vec<_>>());
    for (name, bytes) in a {
        if !allowed.contains(&name.as_str()) {
            assert!(b[&name] == bytes, "changed {name}");
        }
    }
}
fn open_derivative(bytes: &[u8], ext: &str, mode: SourceMode) -> (tempfile::TempDir, File) {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join(format!("derivative.{ext}"));
    std::fs::write(&path, bytes).unwrap();
    let options = OpenOptions::new().source_mode(mode);
    let file = if mode == SourceMode::Auto {
        litchi_ops::open_with(&path, &options).unwrap()
    } else {
        litchi_ops::open_bytes_with(bytes.to_vec(), &options).unwrap()
    };
    (dir, file)
}
fn check_commit(
    base: &File,
    c: &litchi_ops::transaction::Commit<litchi_ops::refresh::Summary>,
    mode: SourceMode,
    ext: &str,
    check: impl FnOnce(&File),
) {
    let before = base.to_bytes().unwrap();
    let after = c.file().to_bytes().unwrap();
    assert_eq!(c.diagnostics().operations(), 1);
    assert_eq!(c.diagnostics().commits(), 1);
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join(format!("refreshed.{ext}"));
    std::fs::write(&path, &after).unwrap();
    let r = litchi_ops::open_with(&path, &OpenOptions::new().source_mode(mode)).unwrap();
    check(&r);
    assert!(c.patch().apply(base).unwrap().to_bytes().unwrap() == after);
    assert!(c.patch().inverse().apply(&r).unwrap().to_bytes().unwrap() == before);
    assert!(base.to_bytes().unwrap() == before);
}
fn exact_statuses(
    c: &litchi_ops::transaction::Commit<litchi_ops::refresh::Summary>,
    expected: &[(&str, Status)],
) {
    assert_eq!(
        c.value()
            .fields()
            .iter()
            .map(|f| (f.kind(), f.status()))
            .collect::<Vec<_>>(),
        expected
    );
}

#[test]
fn native_caption_caches_refresh_in_doc_docx_and_templates_without_layout() {
    for ext in ["doc", "dot", "docx", "dotx"] {
        let relative = format!("word/word-layout-extensions.{ext}");
        let original = source_bytes(&relative);
        let stale = if matches!(ext, "doc" | "dot") {
            let p = litchi_doc::Package::from_bytes(&original).unwrap();
            let mut e = p.edit().unwrap();
            e.replace_text(
                litchi_doc::body_text::TextTarget::FieldResult(litchi_core::Position::new(0)),
                "9",
            )
            .unwrap();
            e.commit().unwrap().package().to_bytes().unwrap()
        } else {
            xml_derivative(&original, "word/document.xml", |xml| {
                assert_eq!(xml.matches("<w:t>1</w:t>").count(), 2);
                xml.replace("<w:t>1</w:t>", "<w:t>9</w:t>")
            })
        };
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let baseline = native(&relative, mode);
            let noop = baseline.refresh(&Options::new()).unwrap();
            exact_statuses(
                &noop,
                &[("SEQ", Status::Unchanged), ("SEQ", Status::Unchanged)],
            );
            assert!(noop.patch().is_noop());
            let (_input, f) = open_derivative(&stale, ext, mode);
            let c = f.refresh(&Options::new()).unwrap();
            assert_eq!(
                c.value().refreshed(),
                if matches!(ext, "doc" | "dot") { 1 } else { 2 }
            );
            let after = c.file().to_bytes().unwrap();
            if matches!(ext, "doc" | "dot") {
                let a = streams(&stale);
                let b = streams(&after);
                assert_eq!(a.keys().collect::<Vec<_>>(), b.keys().collect::<Vec<_>>());
                for (name, data) in a {
                    if name != ["WordDocument"] && name != ["1Table"] {
                        assert!(b[&name] == data, "changed {name:?}");
                    }
                }
            } else {
                preserve_except(&stale, &after, &["word/document.xml"]);
                assert!(
                    members(&after)["word/document.xml"] == members(&original)["word/document.xml"]
                );
            }
            check_commit(&f, &c, mode, ext, |r| {
                let current = r.refresh(&Options::new()).unwrap();
                exact_statuses(
                    &current,
                    &[("SEQ", Status::Unchanged), ("SEQ", Status::Unchanged)],
                );
                assert!(current.patch().is_noop());
            });
        }
        assert!(source_bytes(&relative) == original);
    }
}

fn without_toc(xml: &[u8]) -> Vec<u8> {
    let s = std::str::from_utf8(xml).unwrap();
    assert_eq!(s.matches("<w:sdt>").count(), 1);
    let start = s.find("<w:sdt>").unwrap();
    let end = s.find("</w:sdt>").unwrap() + 8;
    [&xml[..start], &xml[end..]].concat()
}
#[test]
fn native_toc_refresh_reuses_bookmarks_and_saved_pages_and_refuses_unknown_pages() {
    let relative = "word/word-math-navigation.docx";
    let original = source_bytes(relative);
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let base = native(relative, mode);
        let noop = base.refresh(&Options::new()).unwrap();
        exact_statuses(
            &noop,
            &[("TOC", Status::Unchanged), ("PAGEREF", Status::NeedsLayout)],
        );
        assert!(noop.patch().is_noop());
        let f = base
            .set(
                "/body/p[6]",
                props! {litchi_ops::Key::wire("find")=>"Equations",litchi_ops::Key::wire("replace")=>"Reviewed equations"},
            )
            .unwrap();
        let before = f.to_bytes().unwrap();
        let c = f
            .refresh(&Options::new().page_numbers(PageNumbers::Require))
            .unwrap();
        exact_statuses(
            &c,
            &[("TOC", Status::Refreshed), ("PAGEREF", Status::NeedsLayout)],
        );
        assert_eq!(
            (c.value().bookmarks(), c.value().missing_page_numbers()),
            (0, 0)
        );
        let after = c.file().to_bytes().unwrap();
        preserve_except(&before, &after, &["word/document.xml"]);
        assert_eq!(
            without_toc(&members(&before)["word/document.xml"]),
            without_toc(&members(&after)["word/document.xml"])
        );
        let xml = String::from_utf8(members(&after)["word/document.xml"].clone()).unwrap();
        assert_eq!(xml.matches("Reviewed equations").count(), 2);
        assert!(xml.contains("_Toc242967666") && xml.contains("_Toc242967667"));
        check_commit(&f, &c, mode, "docx", |r| {
            assert!(r.refresh(&Options::new()).unwrap().patch().is_noop())
        });
        let extended = f
            .add(
                "/body",
                NewNode::wire("paragraph")
                    .prop(litchi_ops::Key::wire("text"), "NEW_HEADING_059")
                    .prop(litchi_ops::Key::wire("style"), "Heading1"),
            )
            .unwrap()
            .file;
        let bytes = extended.to_bytes().unwrap();
        let e = extended
            .refresh(&Options::new().page_numbers(PageNumbers::Require))
            .unwrap_err();
        assert_eq!(e.code(), Code::RefreshFailed);
        assert!(extended.to_bytes().unwrap() == bytes);
        let partial = extended.refresh(&Options::new()).unwrap();
        assert_eq!(
            (
                partial.value().bookmarks(),
                partial.value().missing_page_numbers()
            ),
            (1, 1)
        );
        assert!(
            String::from_utf8(
                members(&partial.file().to_bytes().unwrap())["word/document.xml"].clone()
            )
            .unwrap()
            .contains("w:dirty=\"true\"")
        );
        assert!(
            partial
                .patch()
                .inverse()
                .apply(partial.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
    }
    assert!(source_bytes(relative) == original);
}

#[test]
fn xlsx_refresh_only_writes_array_results_owned_by_one_cell() {
    let name = "xl/worksheets/sheet1.xml";
    // Numbers exports even scalar arithmetic as a one-cell array, with
    // no cached value for a division error.
    let source = source_bytes("excel/excel-values-formulas-chart.xlsx");
    let bytes = xml_derivative(&source, name, |xml| {
        xml.replace(
            r#"<c r="D2"><f>B2*C2</f><v>3.75</v></c>"#,
            r#"<c r="D2" cm="1"><f t="array" ref="D2">1/0</f></c>"#,
        )
        .replace(
            "<f>B3*C3</f><v>12.5</v>",
            r#"<f t="array" ref="D3:D3">B3*C3</f><v>4</v>"#,
        )
        .replace(
            "<f>B4*C4</f><v>9.5</v>",
            r#"<f t="array" ref="D4:E4">1+1</f><v>0</v>"#,
        )
    });
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let (_dir, file) = open_derivative(&bytes, "xlsx", mode);
        let options = Options::new().write_cache(true);
        assert!(file.refresh(&Options::new()).unwrap().patch().is_noop());
        let commit = file.refresh(&options).unwrap();
        assert_eq!(
            commit.value().fields()[..3]
                .iter()
                .map(|field| field.status())
                .collect::<Vec<_>>(),
            [Status::Refreshed, Status::Refreshed, Status::Unsupported]
        );
        let saved = commit.file().to_bytes().unwrap();
        let parts = members(&saved);
        let sheet = std::str::from_utf8(&parts[name]).unwrap();
        assert!(sheet.contains(r#"cm="1""#));
        assert!(sheet.contains(r#"<f t="array" ref="D2">1/0</f><v>#DIV/0!</v>"#));
        assert!(sheet.contains(r#"<f t="array" ref="D3:D3">B3*C3</f><v>12.5</v>"#));
        assert!(sheet.contains(r#"<f t="array" ref="D4:E4">1+1</f><v>0</v>"#));
        check_commit(&file, &commit, mode, "xlsx", |reopened| {
            let error = reopened.get("/Sheet1/D2").unwrap();
            assert_eq!(error.view().text().unwrap().as_deref(), Some("#DIV/0!"));
            assert!(reopened.refresh(&options).unwrap().patch().is_noop());
            #[cfg(feature = "markdown")]
            {
                use litchi_ops::markdown::ToMarkdown;
                let markdown = reopened.to_markdown().unwrap();
                assert!(
                    markdown.contains(r"| Apples | 3 | 1.25 | \#DIV/0\! | Fruit |"),
                    "{markdown}"
                );
            }
        });
    }
}

#[test]
fn xlsx_refresh_preserves_dependents_of_spill_and_data_table_followers() {
    use litchi_ops::calc::{Options as CalcOptions, Value};

    let source = source_bytes("excel/excel-formula-owners.xlsx");
    let name = "xl/worksheets/sheet2.xml";
    let bytes = xml_derivative(&source, name, |xml| {
        // Change the sequence without updating its individual stored results.
        xml.replace("_xlfn.SEQUENCE(3,2,10,2)", "_xlfn.SEQUENCE(3,2,20,2)")
            .replace(
                r#"<c r="B4"><v>12</v></c>"#,
                r#"<c r="B4"><v>12</v></c><c r="C4"><f>IFERROR(B6,0)</f><v>30</v></c>"#,
            )
            .replace(
                r#"<c r="B5"><v>16</v></c>"#,
                r#"<c r="B5"><v>16</v></c><c r="C5"><f>SUM(B4:B6)</f><v>78</v></c>"#,
            )
            .replace(
                r#"<c r="B6"><v>20</v></c>"#,
                concat!(
                    r#"<c r="B6"><v>20</v></c>"#,
                    r#"<c r="C6"><f t="array" ref="C6">B6</f><v>30</v></c>"#,
                    r#"<c r="D6"><f>Sheet1!J5</f><v>99</v></c>"#,
                    r#"<c r="E6" t="b"><f>ISFORMULA(A4)</f><v>1</v></c>"#,
                    r#"<c r="F6"><f>IF(FALSE,B6,4)</f><v>0</v></c>"#,
                ),
            )
    });
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let (_dir, file) = open_derivative(&bytes, "xlsx", mode);
        let options = Options::new().write_cache(true);
        let commit = file.refresh(&options).unwrap();
        let fields = commit.value().fields();
        for cell in ["C4", "C5", "C6", "D6"] {
            let path = format!("Sheet2!{cell}");
            let field = fields.iter().find(|f| f.location() == Some(&path)).unwrap();
            assert_eq!(field.status(), Status::Unsupported, "{path}");
        }
        let saved = members(&commit.file().to_bytes().unwrap());
        let expected = std::str::from_utf8(&members(&bytes)[name])
            .unwrap()
            .replace("IF(FALSE,B6,4)</f><v>0", "IF(FALSE,B6,4)</f><v>4");
        let actual = std::str::from_utf8(&saved[name]).unwrap();
        // The package writer can omit whitespace after the XML declaration.
        assert_eq!(
            actual.split_once("<worksheet ").unwrap().1,
            expected.split_once("<worksheet ").unwrap().1
        );
        let calc = CalcOptions::new();
        assert_eq!(
            file.evaluate("Sheet2!B6", &calc).unwrap().value(),
            &Value::Number(20.0)
        );
        let recalc = calc.recalculate(true);
        for cell in ["Sheet2!B6", "Sheet2!C5", "Sheet2!C6", "Sheet2!D6"] {
            let error = file.evaluate(cell, &recalc).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedCapability, "{cell}");
        }
        assert_eq!(
            file.evaluate("Sheet2!E6", &recalc).unwrap().value(),
            &Value::Bool(true)
        );
        assert!(commit.file().refresh(&options).unwrap().patch().is_noop());
    }
}

#[test]
fn xlsx_array_anchors_allow_scalar_results_without_assuming_implicit_cells_are_blank() {
    use litchi_ops::calc::{Options as CalcOptions, Value};

    let source = source_bytes("excel/excel-formula-owners.xlsx");
    let bytes = xml_derivative(&source, "xl/worksheets/sheet2.xml", |xml| {
        xml.replace(
            r#"ref="A4:B6">_xlfn.SEQUENCE(3,2,10,2)"#,
            r#"ref="A4:B1048576">8+2"#,
        )
        .replace(
            r#"<c r="B6"><v>20</v></c>"#,
            r#"<c r="C6"><f>IFERROR(B1048576,0)</f><v>10</v></c>"#,
        )
    });
    let calc = CalcOptions::new().recalculate(true).max_cells(512);
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let (_dir, file) = open_derivative(&bytes, "xlsx", mode);
        assert_eq!(
            file.evaluate("Sheet2!A4", &calc).unwrap().value(),
            &Value::Number(10.0)
        );
        for cell in ["Sheet2!B6", "Sheet2!B1048576", "Sheet2!C6"] {
            let error = file.evaluate(cell, &calc).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedCapability, "{cell}");
        }
        let commit = file.refresh(&Options::new().write_cache(true)).unwrap();
        assert!(commit.patch().is_noop());
        assert!(commit.file().to_bytes().unwrap() == bytes);
    }
}

#[test]
fn xlsx_refresh_handles_unicode_and_preserves_formula_text() {
    let name = "xl/worksheets/sheet1.xml";
    let source = source_bytes("excel/excel-values-formulas-chart.xlsx");
    let bytes = xml_derivative(&source, name, |xml| {
        xml.replace(
            "<f>B2*C2</f><v>3.75</v>",
            r#"<f>_xlfn.IFERROR(1/0,"北京")</f>"#,
        )
        .replace(
            "<f>B3*C3</f><v>12.5</v>",
            r#"<f t="array" ref="D3">_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(12)</f><v>13</v>"#,
        )
        .replace("<f>B4*C4</f><v>9.5</v>", "<f>_xlfn.FORMULATEXT(D3)</f>")
        .replace("<f>B5*C5</f><v>24</v>", r#"<f>TRIM("  北京    駅  ")</f>"#)
    });
    let (_dir, file) = open_derivative(&bytes, "xlsx", SourceMode::Auto);
    let options = Options::new().write_cache(true);
    let commit = file.refresh(&options).unwrap();
    let parts = members(&commit.file().to_bytes().unwrap());
    let sheet = std::str::from_utf8(&parts[name]).unwrap();
    assert!(sheet.contains("_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(12)"));
    check_commit(&file, &commit, SourceMode::Auto, "xlsx", |reopened| {
        for (cell, expected) in [
            ("D2", "北京"),
            ("D3", "13"),
            ("D4", "=LAMBDA(x,x+1)(12)"),
            ("D5", "北京 駅"),
        ] {
            let node = reopened.get(&format!("/Sheet1/{cell}")).unwrap();
            assert_eq!(
                node.view().text().unwrap().as_deref(),
                Some(expected),
                "{cell}"
            );
        }
        assert!(reopened.refresh(&options).unwrap().patch().is_noop());
    });
}

#[test]
fn xlsx_refresh_propagates_a_failed_if_condition_through_array_formulas() {
    let name = "xl/worksheets/sheet1.xml";
    let source = source_bytes("excel/excel-values-formulas-chart.xlsx");
    let bytes = xml_derivative(&source, name, |xml| {
        xml.replace(
            "<f>B2*C2</f><v>3.75</v>",
            r#"<f t="array" ref="D2">1/0</f>"#,
        )
        .replace(
            "<f>B3*C3</f><v>12.5</v>",
            r#"<f t="array" ref="D3">IF(D2,"ready","wait")</f>"#,
        )
        .replace(
            "<f>B4*C4</f><v>9.5</v>",
            r#"<f t="array" ref="D4">IF(D3&gt;0,1,2)</f><v>2</v>"#,
        )
        .replace(
            "<f>B5*C5</f><v>24</v>",
            r#"<f t="array" ref="D5">IF("False",D2,24)</f><v>0</v>"#,
        )
    });
    let (_dir, file) = open_derivative(&bytes, "xlsx", SourceMode::Auto);
    let options = Options::new().write_cache(true);
    let commit = file.refresh(&options).unwrap();
    check_commit(&file, &commit, SourceMode::Auto, "xlsx", |reopened| {
        for (cell, expected) in [
            ("D2", "#DIV/0!"),
            ("D3", "#DIV/0!"),
            ("D4", "#DIV/0!"),
            ("D5", "24"),
            ("D6", "#DIV/0!"),
        ] {
            let node = reopened.get(&format!("/Sheet1/{cell}")).unwrap();
            assert_eq!(
                node.view().text().unwrap().as_deref(),
                Some(expected),
                "{cell}"
            );
        }
        assert!(reopened.refresh(&options).unwrap().patch().is_noop());
    });
}

#[test]
fn xlsx_refresh_preserves_array_inputs_and_their_dependents() {
    let name = "xl/worksheets/sheet1.xml";
    let source = source_bytes("excel/excel-values-formulas-chart.xlsx");
    let bytes = xml_derivative(&source, name, |xml| {
        xml.replace(
            "<f>B2*C2</f><v>3.75</v>",
            r#"<f t="array" ref="D2">SUM(B2:B3+C2:C3)</f><v>11.75</v>"#,
        )
        .replace(
            "<f>B3*C3</f><v>12.5</v>",
            r#"<f t="array" ref="D3">D2*2</f><v>23.5</v>"#,
        )
        .replace("<f>B4*C4</f><v>9.5</v>", "<f>D2*4</f><v>47</v>")
        .replace("<f>B5*C5</f><v>24</v>", "<f>B5*C5</f><v>0</v>")
        .replace(
            "<f>SUM(D2:D5)</f><v>49.75</v>",
            "<f>SUM(D2:D5)</f><v>106.25</v>",
        )
    });
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let (_dir, file) = open_derivative(&bytes, "xlsx", mode);
        let options = Options::new().write_cache(true);
        let commit = file.refresh(&options).unwrap();
        for path in [
            "Sheet1!D2",
            "Sheet1!D3",
            "Sheet1!D4",
            "Sheet1!D6",
            "Sheet2!B3",
        ] {
            let field = commit
                .value()
                .fields()
                .iter()
                .find(|field| field.location() == Some(path))
                .unwrap();
            assert_eq!(field.status(), Status::Unsupported, "{path}");
        }
        let parts = members(&commit.file().to_bytes().unwrap());
        let sheet = std::str::from_utf8(&parts[name]).unwrap();
        assert!(sheet.contains("<v>11.75</v>"));
        assert!(sheet.contains("<f t=\"array\" ref=\"D3\">D2*2</f><v>23.5</v>"));
        assert!(sheet.contains("<f>D2*4</f><v>47</v>"));
        // D5 changed and the aggregate cannot be refreshed independently.
        assert!(sheet.contains("<f>SUM(D2:D5)</f></c>"));
        assert!(sheet.contains("<f>B5*C5</f><v>24</v>"));
        check_commit(&file, &commit, mode, "xlsx", |reopened| {
            assert!(reopened.refresh(&options).unwrap().patch().is_noop());
        });
    }
}

#[test]
fn xlsx_array_refresh_checks_operands_before_writing_dependent_results() {
    let name = "xl/worksheets/sheet1.xml";
    let source = source_bytes("excel/excel-values-formulas-chart.xlsx");
    let bytes = xml_derivative(&source, name, |xml| {
        xml.replace(
            "<f>B2*C2</f><v>3.75</v>",
            r#"<f t="array" ref="D2">SUM(B2:B3)</f><v>1</v>"#,
        )
        .replace(
            "<f>B3*C3</f><v>12.5</v>",
            r#"<f t="array" ref="D3">IF(B2&gt;0,D2*2,0)</f><v>2</v>"#,
        )
        .replace(
            "<f>B4*C4</f><v>9.5</v>",
            r#"<f t="array" ref="D4">PRODUCT(B2:B3+C2:C3)</f><v>31.875</v>"#,
        )
        .replace("<f>B5*C5</f><v>24</v>", "<f>D4*2</f><v>63.75</v>")
    });
    let (_dir, file) = open_derivative(&bytes, "xlsx", SourceMode::Auto);
    let commit = file.refresh(&Options::new().write_cache(true)).unwrap();
    assert_eq!(
        commit.value().fields()[..4]
            .iter()
            .map(|field| field.status())
            .collect::<Vec<_>>(),
        [
            Status::Refreshed,
            Status::Refreshed,
            Status::Unsupported,
            Status::Unsupported
        ]
    );
    let parts = members(&commit.file().to_bytes().unwrap());
    let sheet = std::str::from_utf8(&parts[name]).unwrap();
    assert!(sheet.contains("SUM(B2:B3)</f><v>8</v>"));
    assert!(sheet.contains("IF(B2&gt;0,D2*2,0)</f><v>16</v>"));
    assert!(sheet.contains(r#"PRODUCT(B2:B3+C2:C3)</f><v>31.875</v>"#));
    assert!(sheet.contains("<f>D4*2</f><v>63.75</v>"));
}

#[test]
fn a_large_excel_range_reaches_the_read_limit_before_materialization() {
    let name = "xl/worksheets/sheet1.xml";
    let source = source_bytes("excel/excel-values-formulas-chart.xlsx");
    let bytes = xml_derivative(&source, name, |xml| {
        xml.replace(
            "<f>B2*C2</f><v>3.75</v>",
            "<f>SUMPRODUCT(F1:XFD1048576)</f><v>0</v>",
        )
    });
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let (_dir, file) = open_derivative(&bytes, "xlsx", mode);
        let opts = Options::new()
            .write_cache(true)
            .calc(litchi_ops::calc::Options::new().max_cells(128));
        let error = file.refresh(&opts).unwrap_err();
        assert_eq!(error.code(), Code::LimitExceeded);
        assert!(matches!(
            error.leaf(),
            litchi_ops::error::Source::Calc(litchi_ops::calc::Error::Limit {
                kind: litchi_ops::calc::LimitKind::Cells,
                observed: 129,
                maximum: 128
            })
        ));
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn refresh_preserves_the_date_on_a_time_exported_by_numbers() {
    let name = "xl/worksheets/sheet1.xml";
    let source = source_bytes("excel/excel-values-formulas-chart.xlsx");
    // Numbers exports a date of 1904-01-01 with the clock value.
    // Excel TIME computes only the fractional part of the serial.
    let bytes = xml_derivative(&source, name, |xml| {
        xml.replace(
            "<f>B2*C2</f><v>3.75</v>",
            r#"<f t="array" ref="D2">TIME(4,30,0)</f><v>1462.1875</v>"#,
        )
        .replace("<f>B3*C3</f><v>12.5</v>", "<f>D2+1</f><v>1463.1875</v>")
    });
    let (_dir, file) = open_derivative(&bytes, "xlsx", SourceMode::Auto);
    let commit = file.refresh(&Options::new().write_cache(true)).unwrap();
    assert!(commit.patch().is_noop());
    assert_eq!(commit.file().to_bytes().unwrap(), bytes);
    for field in &commit.value().fields()[..2] {
        assert_eq!(field.status(), Status::Unsupported);
    }
}

#[test]
fn single_cell_arrays_from_numbers_keep_scalar_and_range_arguments_distinct() {
    let name = "xl/worksheets/sheet1.xml";
    let source = source_bytes("excel/excel-values-formulas-chart.xlsx");
    for (formulas, results, total) in [
        (
            [
                "ATAN2(1,0)",
                r#"SUM("7",2)"#,
                r#"PRODUCT("3",4)"#,
                "SUMPRODUCT(B2:B3,C2:C3)",
            ],
            ["0", "9", "12", "16.25"],
            "37.25",
        ),
        (
            ["DATE(2026,1,2)", "D2+3", "LEN(B99)", "COUNT(B99)"],
            ["46024", "46027", "0", "0"],
            "92051",
        ),
    ] {
        let bytes = xml_derivative(&source, name, |xml| {
            let mut sheet = xml.to_owned();
            for (i, original) in [
                "<f>B2*C2</f><v>3.75</v>",
                "<f>B3*C3</f><v>12.5</v>",
                "<f>B4*C4</f><v>9.5</v>",
                "<f>B5*C5</f><v>24</v>",
            ]
            .iter()
            .enumerate()
            {
                sheet = sheet.replace(
                    original,
                    &format!(r#"<f t="array" ref="D{}">{}</f>"#, i + 2, formulas[i]),
                );
            }
            sheet
        });
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let (_dir, file) = open_derivative(&bytes, "xlsx", mode);
            let opts = Options::new().write_cache(true);
            let commit = file.refresh(&opts).unwrap();
            let saved = commit.file().to_bytes().unwrap();
            let parts = members(&saved);
            let sheet = std::str::from_utf8(&parts[name]).unwrap();
            for (i, formula) in formulas.iter().enumerate() {
                assert!(
                    sheet.contains(&format!(
                        r#"<f t="array" ref="D{}">{formula}</f><v>{}</v>"#,
                        i + 2,
                        results[i]
                    )),
                    "{formula}: {sheet}"
                );
            }
            assert!(sheet.contains(&format!("<f>SUM(D2:D5)</f><v>{total}</v>")));
            let reopened = litchi_ops::open_bytes(saved).unwrap();
            assert!(reopened.refresh(&opts).unwrap().patch().is_noop());
        }
    }
}

#[test]
fn numbers_scalar_functions_in_arrays_can_refresh_individually() {
    let name = "xl/worksheets/sheet1.xml";
    let source = source_bytes("excel/excel-values-formulas-chart.xlsx");
    for (formula, expected) in [
        ("ROUND(305.71/400,5)", 0.76428),
        ("ROUND(-6460.95/6000,5)", -1.07683),
        ("ROUND(1.005,2)", 1.01),
        ("ROUND(1.0049999999,2)", 1.0),
        ("ROUNDDOWN(1.15,2)", 1.15),
        ("ROUNDUP(0.07,2)", 0.07),
        ("TRUNC(-1.15,2)", -1.15),
        ("IFERROR(SQRT(-4),42)", 42.0),
        ("IFERROR(ACOS(2),42)", 42.0),
        ("IFERROR(LN(0),42)", 42.0),
        ("MODE(2,1,2,1,3)", 2.0),
        ("MODE(B2:B5)", 1.0),
        (r#"STDEV("1","2")"#, std::f64::consts::FRAC_1_SQRT_2),
        (r#"AVERAGEA("1",1,A2,0)"#, 0.5),
        (r#"MINA("-23",A2,4)"#, -23.0),
        ("PPMT(1.1,2,2,4)", -2.70967741935484),
        (r#"PMT("0.01","12","200","-300",TRUE)"#, 5.82661274042987),
        (r#"NPER("0.01",TRUE,"10",-20)"#, 8.74457123824441),
        ("MIRR(B2:B5,0.1,0.12)", 0.087_393_260_321_242_4),
    ] {
        let bytes = xml_derivative(&source, name, |xml| {
            let mut sheet = xml.replace(
                "<f>B2*C2</f><v>3.75</v>",
                &format!(r#"<f t="array" ref="D2">{formula}</f>"#),
            );
            let series = if formula.starts_with("MIRR") {
                [-100, 40, 70, 0]
            } else {
                [1, 0, 1, 0]
            };
            for (i, old) in [3, 5, 2, 4].iter().enumerate() {
                let row = i + 2;
                sheet = sheet.replace(
                    &format!(r#"<c r="B{row}"><v>{old}</v>"#),
                    &format!(r#"<c r="B{row}"><v>{}</v>"#, series[i]),
                );
            }
            sheet
        });
        let file = litchi_ops::open_bytes(bytes).unwrap();
        let options = Options::new().write_cache(true);
        let commit = file.refresh(&options).unwrap();
        assert_eq!(
            commit.value().fields()[0].status(),
            Status::Refreshed,
            "{formula}"
        );
        let reopened = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        let cell = reopened.get("/Sheet1/D2").unwrap();
        let value = cell.view().text().unwrap().unwrap().parse::<f64>().unwrap();
        assert!(
            (value - expected).abs() < 1e-10,
            "{formula} returned {value}"
        );
        assert!(reopened.refresh(&options).unwrap().patch().is_noop());
    }
}

#[test]
fn numbers_exported_search_and_text_criteria_can_refresh() {
    let name = "xl/worksheets/sheet1.xml";
    let source = source_bytes("excel/excel-values-formulas-chart.xlsx");
    for (formula, expected) in [
        (r#"SEARCH("*abc","xxabc")"#, "1"),
        (r#"SEARCH("~?","a?")"#, "2"),
        (r#"FIND("","abcB")"#, "1"),
        (r#"COUNTIF(B2:B5,"alpha")"#, "3"),
        (r#"COUNTIF(B2:B5,"~?")"#, "1"),
        (r#"COUNTIF(B2:B5,"A*a")"#, "3"),
        (
            r#"_xlfn.IFERROR(_xlfn.TEXTJOIN(",",TRUE,"a",1/0),"caught")"#,
            "caught",
        ),
    ] {
        let bytes = xml_derivative(&source, name, |xml| {
            let mut sheet = xml.replace(
                "<f>B2*C2</f><v>3.75</v>",
                &format!(r#"<f t="array" ref="D2">{formula}</f>"#),
            );
            for (row, old, text) in [
                (2, 3, "Alpha"),
                (3, 5, "alpha"),
                (4, 2, "ALPHA"),
                (5, 4, "?"),
            ] {
                sheet = sheet.replace(
                    &format!(r#"<c r="B{row}"><v>{old}</v></c>"#),
                    &format!(r#"<c r="B{row}" t="inlineStr"><is><t>{text}</t></is></c>"#),
                );
            }
            sheet
        });
        let options = Options::new().write_cache(true);
        let file = litchi_ops::open_bytes(bytes).unwrap();
        let commit = file.refresh(&options).unwrap();
        assert_eq!(
            commit.value().fields()[0].status(),
            Status::Refreshed,
            "{formula}"
        );
        let saved = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        let cell = saved.get("/Sheet1/D2").unwrap();
        assert_eq!(
            cell.view().text().unwrap().as_deref(),
            Some(expected),
            "{formula}"
        );
        assert!(saved.refresh(&options).unwrap().patch().is_noop());
    }
}

#[test]
fn excel_text_functions_keep_errors_and_limits() {
    let name = "xl/worksheets/sheet1.xml";
    let source = source_bytes("excel/excel-values-formulas-chart.xlsx");
    for formula in [
        r#"TEXTJOIN(",",TRUE,"a",1/0)"#,
        r#"TEXTJOIN(REPT("x",32767),TRUE,"a","b")"#,
        r#"CONCATENATE(REPT("a",32767),"b")"#,
        r#"SEARCH("a",1/0)"#,
        r#"FIND("a",1/0)"#,
        r#"PROPER(1/0)"#,
        r#"JIS(1/0)"#,
        r#"ASC(1/0)"#,
    ] {
        let bytes = xml_derivative(&source, name, |xml| {
            xml.replace(
                "<f>B2*C2</f><v>3.75</v>",
                &format!(r#"<f>IFERROR({formula},"caught")</f>"#),
            )
        });
        let file = litchi_ops::open_bytes(bytes).unwrap();
        let options = Options::new().write_cache(true);
        let commit = file.refresh(&options).unwrap();
        assert_eq!(
            commit.value().fields()[0].status(),
            Status::Refreshed,
            "{formula}"
        );
        let saved = litchi_ops::open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        let cell = saved.get("/Sheet1/D2").unwrap();
        assert_eq!(
            cell.view().text().unwrap().as_deref(),
            Some("caught"),
            "{formula}"
        );
        assert!(saved.refresh(&options).unwrap().patch().is_noop());
    }
}

#[test]
fn text_formulas_keep_long_counts_bounded_and_errors_typed() {
    let name = "xl/worksheets/sheet1.xml";
    let source = source_bytes("excel/excel-values-formulas-chart.xlsx");
    for (formula, expected) in [
        (r#"LEFT("Café北京🪴","5")"#, "Café北"),
        (r#"RIGHT("Café北京🪴",TRUE)"#, "🪴"),
        (r#"REPLACE("abc",9,1,"!")"#, "abc!"),
        (r#"REPLACE(B99,1,1,"x")"#, "x"),
        (r#"SUBSTITUTE("Café北京🪴","北京","Tokyo")"#, "CaféTokyo🪴"),
        (
            r#"IFERROR(SUBSTITUTE(REPT("z",32767),"z","zz"),"limit")"#,
            "limit",
        ),
        (r#"MID("abc",2,1e100)"#, "bc"),
        (r#"REPLACE("abc",2,1e100,"X")"#, "aX"),
        (r#"REPLACE("abc",4,0,"!")"#, "abc!"),
        (r#"REPLACE("",1,1,"Z")"#, "Z"),
        (r#"SUBSTITUTE("abc","","!")"#, "abc"),
        (r#"IFERROR(LEFT(1/0,2),"caught")"#, "caught"),
        (r#"IFERROR(REPLACE("abc",0,1,"X"),"caught")"#, "caught"),
        (r##"IFERROR(EXACT(1/0,"#DIV/0!"),"caught")"##, "caught"),
        (r#"IFERROR(REPT("z",-1),"caught")"#, "caught"),
    ] {
        for start in ["<f>", r#"<f t="array" ref="D2">"#] {
            let bytes = xml_derivative(&source, name, |xml| {
                xml.replace("<f>B2*C2</f><v>3.75</v>", &format!("{start}{formula}</f>"))
            });
            let file = litchi_ops::open_bytes(bytes).unwrap();
            let options = Options::new().write_cache(true);
            let committed = file.refresh(&options).unwrap();
            assert_eq!(
                committed.value().fields()[0].status(),
                Status::Refreshed,
                "{formula}"
            );
            let reopened = litchi_ops::open_bytes(committed.file().to_bytes().unwrap()).unwrap();
            let cell = reopened.get("/Sheet1/D2").unwrap();
            assert_eq!(
                cell.view().text().unwrap().as_deref(),
                Some(expected),
                "{formula}"
            );
            assert!(reopened.refresh(&options).unwrap().patch().is_noop());
        }
    }
}

#[test]
fn xlsx_text_formula_caches_protect_literal_escapes_and_carriage_returns() {
    let name = "xl/worksheets/sheet1.xml";
    let source = source_bytes("excel/excel-values-formulas-chart.xlsx");
    let bytes = xml_derivative(&source, name, |xml| {
        xml.replace("<f>B2*C2</f><v>3.75</v>", r#"<f>"_x0041_"</f>"#)
            .replace("<f>B3*C3</f><v>12.5</v>", r#"<f>"&#13;hi"</f>"#)
    });
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let (_dir, file) = open_derivative(&bytes, "xlsx", mode);
        let options = Options::new().write_cache(true);
        let commit = file.refresh(&options).unwrap();
        let parts = members(&commit.file().to_bytes().unwrap());
        let sheet = std::str::from_utf8(&parts[name]).unwrap();
        assert!(sheet.contains(r#"<f>"_x0041_"</f><v>_x005F_x0041_</v>"#));
        assert!(sheet.contains(r#"<f>"&#13;hi"</f><v>_x000D_hi</v>"#));
        check_commit(&file, &commit, mode, "xlsx", |reopened| {
            assert!(reopened.refresh(&options).unwrap().patch().is_noop());
        });
    }
}

#[test]
fn xlsx_refresh_escapes_control_characters_in_missing_and_stale_text_caches() {
    let name = "xl/worksheets/sheet1.xml";
    let source = source_bytes("excel/excel-values-formulas-chart.xlsx");
    let bytes = xml_derivative(&source, name, |xml| {
        xml.replace(
            r#"<c r="A2" t="s"><v>5</v></c>"#,
            r#"<c r="A2" t="inlineStr"><is><t>Ctrl _x000B_ tab _x005F_x000B_</t></is></c>"#,
        )
        .replace("<f>B2*C2</f><v>3.75</v>", "<f>A2</f>")
        .replace(
            r#"<c r="D3"><f>B3*C3</f><v>12.5</v></c>"#,
            r#"<c r="D3" t="str"><f>$A$2</f><v>stale</v></c>"#,
        )
    });
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let (_dir, file) = open_derivative(&bytes, "xlsx", mode);
        let options = Options::new().write_cache(true);
        let commit = file.refresh(&options).unwrap();
        let parts = members(&commit.file().to_bytes().unwrap());
        let sheet = std::str::from_utf8(&parts[name]).unwrap();
        assert!(sheet.contains("<f>A2</f><v>Ctrl _x000B_ tab _x005F_x000B_</v>"));
        assert!(sheet.contains("<f>$A$2</f><v>Ctrl _x000B_ tab _x005F_x000B_</v>"));
        check_commit(&file, &commit, mode, "xlsx", |reopened| {
            assert!(reopened.refresh(&options).unwrap().patch().is_noop());
        });
    }
}

#[test]
fn native_workbook_cache_refresh_writes_only_stale_results_including_after_chart_tabs() {
    use litchi_ops::calc::{Origin, Value};
    for ext in ["xls", "xlsx", "xlsb"] {
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let f = native(&format!("excel/excel-values-formulas-chart.{ext}"), mode)
                .set("Sheet1!B2", props! {litchi_ops::Key::wire("value")=>4})
                .unwrap();
            let before = f.to_bytes().unwrap();
            let pending = f.refresh(&Options::new()).unwrap();
            let writes = if ext == "xls" { 6 } else { 5 };
            assert_eq!(pending.value().count(Status::Stale), writes);
            assert!(pending.patch().is_noop());
            let c = f.refresh(&Options::new().write_cache(true)).unwrap();
            assert_eq!(c.value().refreshed(), writes);
            assert_eq!(
                c.value().count(Status::Unsupported),
                if ext == "xls" { 1 } else { 2 }
            );
            let changed = c
                .value()
                .fields()
                .iter()
                .filter(|r| r.status() == Status::Refreshed)
                .map(|r| r.location().unwrap())
                .collect::<Vec<_>>();
            let expected = if ext == "xls" {
                vec![
                    "Sheet1!D2",
                    "Sheet1!B6",
                    "Sheet1!D6",
                    "Sheet1!B23",
                    "Sheet2!B3",
                    "Sheet2!B4",
                ]
            } else {
                vec![
                    "Sheet1!D2",
                    "Sheet1!B6",
                    "Sheet1!D6",
                    "Sheet1!B23",
                    "Sheet2!B3",
                ]
            };
            assert_eq!(changed, expected);
            let after = c.file().to_bytes().unwrap();
            if ext == "xls" {
                let a = streams(&before);
                let b = streams(&after);
                assert_eq!(a.keys().collect::<Vec<_>>(), b.keys().collect::<Vec<_>>());
                for (name, bytes) in &a {
                    if name.as_slice() != ["Workbook"] {
                        assert!(*bytes == b[name]);
                    }
                }
                let a = &a[&vec!["Workbook".into()]];
                let b = &b[&vec!["Workbook".into()]];
                assert_eq!(a.len(), b.len());
                let mut at = 0;
                let mut updated = 0;
                while at < a.len() {
                    let kind = u16::from_le_bytes(a[at..at + 2].try_into().unwrap());
                    let len =
                        usize::from(u16::from_le_bytes(a[at + 2..at + 4].try_into().unwrap()));
                    let end = at + 4 + len;
                    assert_eq!(&a[at..at + 4], &b[at..at + 4]);
                    if a[at..end] != b[at..end] {
                        assert_eq!(kind, 6);
                        assert_eq!(&a[at + 4..at + 10], &b[at + 4..at + 10]);
                        assert_eq!(&a[at + 18..end], &b[at + 18..end]);
                        updated += 1;
                    }
                    at = end;
                }
                assert_eq!(updated, writes);
            } else {
                preserve_except(
                    &before,
                    &after,
                    &[
                        "xl/worksheets/sheet1.xml",
                        "xl/worksheets/sheet2.xml",
                        "xl/worksheets/sheet1.bin",
                        "xl/worksheets/sheet2.bin",
                        // The numeric results replace shorter string placeholders.
                        "xl/worksheets/binaryIndex1.bin",
                        "xl/worksheets/binaryIndex2.bin",
                    ],
                );
            }
            check_commit(&f, &c, mode, ext, |r| {
                for (path, expected) in [
                    ("Sheet1!D2", 5.0),
                    ("Sheet1!B6", 15.0),
                    ("Sheet1!D6", 51.0),
                    ("Sheet1!B23", 3.75),
                    ("Sheet2!B3", 51.0),
                    ("Sheet2!B4", 15.0),
                ] {
                    if path == "Sheet2!B4" && ext != "xls" {
                        // The quantity changed. A structured reference the
                        // evaluator cannot compute must not return the old 14.
                        assert_eq!(
                            r.evaluate(path, &litchi_ops::calc::Options::new())
                                .unwrap_err()
                                .code(),
                            Code::UnsupportedCapability
                        );
                        continue;
                    }
                    let v = r.evaluate(path, &litchi_ops::calc::Options::new()).unwrap();
                    assert_eq!(
                        (v.value(), v.origin()),
                        (&Value::Number(expected), Origin::Cached)
                    );
                }
                assert!(
                    r.refresh(&Options::new().write_cache(true))
                        .unwrap()
                        .patch()
                        .is_noop()
                );
            });
            let limits = litchi_ops::transaction::SemanticLimits::builder()
                .max_expanded_targets(1)
                .unwrap()
                .build()
                .unwrap();
            let e = f
                .refresh_with_options(
                    &Options::new().write_cache(true),
                    litchi_ops::transaction::EditOptions::new().semantic_limits(limits),
                )
                .unwrap_err();
            assert_eq!(e.code(), Code::LimitExceeded);
            assert!(matches!(
                e.leaf(),
                litchi_ops::error::Source::Transaction(litchi_ops::transaction::Error::Limit {
                    kind: litchi_ops::transaction::LimitKind::ExpandedTargets,
                    observed: 2,
                    maximum: 1
                })
            ));
            assert!(f.to_bytes().unwrap() == before);
        }
    }
}

#[test]
fn native_refresh_keeps_external_and_mail_merge_inputs_inert_and_refuses_missing_adapters() {
    for ext in ["doc", "docx"] {
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let f = native(&format!("word/word-mailmerge-fields.{ext}"), mode);
            let before = f.to_bytes().unwrap();
            let c = f.refresh(&Options::new()).unwrap();
            assert_eq!(c.value().count(Status::Unsupported), 7);
            assert!(c.patch().is_noop());
            assert!(c.file().to_bytes().unwrap() == before);
        }
    }
    for ext in ["xls", "xlsx", "xlsb"] {
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let f = native(&format!("excel/excel-links-objects.{ext}"), mode);
            let before = f.to_bytes().unwrap();
            let c = f.refresh(&Options::new().write_cache(true)).unwrap();
            assert_eq!(c.value().count(Status::Unsupported), 3);
            assert!(c.patch().is_noop());
            assert!(c.file().to_bytes().unwrap() == before);
        }
    }
    for ext in ["xls", "xlsm", "xlsb"] {
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let f = native(&format!("excel/excel-legacy-sheets.{ext}"), mode);
            let before = f.to_bytes().unwrap();
            assert_eq!(f.query("sheet[name=Macro_016]").unwrap().count(), 1);
            let c = f.refresh(&Options::new().write_cache(true)).unwrap();
            assert!(c.value().fields().is_empty());
            assert!(c.patch().is_noop());
            assert!(c.file().to_bytes().unwrap() == before);
            let error = f
                .evaluate(
                    "Macro_016!A1",
                    &litchi_ops::calc::Options::new().recalculate(true),
                )
                .unwrap_err();
            assert_eq!(
                error.code(),
                if ext == "xls" {
                    Code::UnsupportedCapability
                } else {
                    Code::UnsupportedType
                }
            );
        }
    }
    for relative in [
        "word/word-mailmerge-fields.rtf",
        "word/word-layout-extensions.rtf",
        "powerpoint/powerpoint-master-motion.ppt",
    ] {
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let f = native(relative, mode);
            let before = f.to_bytes().unwrap();
            let e = f.refresh(&Options::new()).unwrap_err();
            assert_eq!(e.code(), Code::UnsupportedCapability);
            assert_eq!(e.message(), "this format has no field refresh adapter");
            assert!(f.to_bytes().unwrap() == before);
        }
    }
}

#[test]
fn native_slide_number_and_date_derivatives_refresh_with_an_explicit_clock() {
    let relative = "powerpoint/powerpoint-master-motion.pptx";
    let original = source_bytes(relative);
    let dated = xml_derivative(&original, "ppt/slides/slide4.xml", |xml| {
        assert_eq!(xml.matches("type=\"slidenum\"").count(), 1);
        xml.replace("type=\"slidenum\"", "type=\"datetime1\"")
    });
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let base = native(relative, mode);
        assert!(base.refresh(&Options::new()).unwrap().patch().is_noop());
        let mce = base.swap("/slide[1]", "/slide[2]").unwrap();
        let mce_source = mce.to_bytes().unwrap();
        let refreshed = mce.refresh(&Options::new()).unwrap();
        assert_eq!(refreshed.value().refreshed(), 2);
        let before = members(&mce_source);
        let after = members(&refreshed.file().to_bytes().unwrap());
        for (slide, number) in [(1, 2), (2, 1)] {
            let part = format!("ppt/slides/slide{slide}.xml");
            let xml = std::str::from_utf8(&before[&part]).unwrap();
            assert!(xml.contains("mc:AlternateContent"));
            let expected = xml.replace(
                &format!("<a:t>{slide}</a:t></a:fld>"),
                &format!("<a:t>{number}</a:t></a:fld>"),
            );
            assert!(expected.as_bytes() == after[&part], "{part}");
        }
        check_commit(&mce, &refreshed, mode, "pptx", |r| {
            assert!(r.refresh(&Options::new()).unwrap().patch().is_noop())
        });
        let swapped = base.swap("/slide[4]", "/slide[5]").unwrap();
        let before = swapped.to_bytes().unwrap();
        let c = swapped.refresh(&Options::new()).unwrap();
        assert_eq!(c.value().refreshed(), 2);
        preserve_except(
            &before,
            &c.file().to_bytes().unwrap(),
            &["ppt/slides/slide4.xml", "ppt/slides/slide5.xml"],
        );
        check_commit(&swapped, &c, mode, "pptx", |r| {
            assert!(r.refresh(&Options::new()).unwrap().patch().is_noop())
        });
        let (_input, f) = open_derivative(&dated, "pptx", mode);
        let c = f.refresh(&Options::new()).unwrap();
        assert_eq!(c.value().count(Status::NeedsClock), 1);
        assert!(c.patch().is_noop());
        let options = Options::new().clock(Clock::parse("2026-11-07T09:30:00").unwrap());
        let c = f.refresh(&options).unwrap();
        assert_eq!(c.value().refreshed(), 1);
        let after = c.file().to_bytes().unwrap();
        preserve_except(&dated, &after, &["ppt/slides/slide4.xml"]);
        assert!(
            String::from_utf8(members(&after)["ppt/slides/slide4.xml"].clone())
                .unwrap()
                .contains("11/7/2026")
        );
        check_commit(&f, &c, mode, "pptx", |r| {
            assert!(r.refresh(&options).unwrap().patch().is_noop())
        });
    }
    assert!(source_bytes(relative) == original);
}
