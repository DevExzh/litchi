use super::settings::modify;
use super::*;
use litchi_ops::{BatchItem, BatchMode, Key, Props};

const TAB: &str = "/sheet[1]";
const GRID: &str = "xl/worksheets/sheet1.xml";
const BOOK: &str = "xl/workbook.xml";

fn layout() -> Props<'static> {
    Props::new()
        .with(Key::wire("direction"), "rtl")
        .with(Key::wire("gridlines"), false)
        .with(Key::wire("headings"), false)
        .with(Key::wire("protection.formatCells"), false)
        .with(Key::wire("protection.insertRows"), true)
        .with(Key::wire("protection.sort"), false)
        .with(Key::wire("protection.autoFilter"), true)
        .with(Key::wire("margin.left"), 0.25)
        .with(Key::wire("margin.right"), 0.5)
        .with(Key::wire("margin.top"), 0.75)
        .with(Key::wire("margin.bottom"), 1.0)
        .with(Key::wire("margin.header"), 0.125)
        .with(Key::wire("margin.footer"), 0.375)
        .with(Key::wire("printTitleRows"), "1:2")
        .with(Key::wire("printTitleCols"), "A:C")
}

fn text(bytes: &[u8], name: &str) -> String {
    String::from_utf8(member(bytes, name)).unwrap()
}

#[test]
fn layout_preserves_parts_in_both_owners() {
    let bytes = fixture();
    for eager in [false, true] {
        let file = open_bytes_owner(bytes.clone(), eager);
        let commit = file.edit(|e| e.set(TAB, layout())).unwrap();
        let after = commit.file();
        let saved = after.to_bytes().unwrap();
        let sheet = text(&saved, GRID);
        for attr in [
            "rightToLeft=\"1\"",
            "showGridLines=\"0\"",
            "showRowColHeaders=\"0\"",
            "formatCells=\"0\"",
            "insertRows=\"1\"",
            "sort=\"0\"",
            "autoFilter=\"1\"",
            "left=\"0.25\"",
            "right=\"0.5\"",
            "top=\"0.75\"",
            "bottom=\"1\"",
            "header=\"0.125\"",
            "footer=\"0.375\"",
        ] {
            assert!(sheet.contains(attr), "{sheet} lacks {attr}");
        }
        assert!(!sheet.contains(" sheet="));
        let book = text(&saved, BOOK);
        assert!(
            book.contains("&apos;Data&apos;!$A:$C,&apos;Data&apos;!$1:$2"),
            "{book}"
        );
        for part in [
            "xl/styles.xml",
            "docProps/core.xml",
            "xl/_rels/workbook.xml.rels",
            OPAQUE_MEMBER,
            OPAQUE_NON_PART_MEMBER,
        ] {
            assert_eq!(member(&saved, part), member(&bytes, part), "{part}");
        }
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(after)
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let reopened = open_bytes_owner(saved.clone(), eager);
        assert_eq!(
            reopened.set(TAB, layout()).unwrap().to_bytes().unwrap(),
            saved
        );
    }
}

fn item(path: &'static str, props: Props<'static>) -> BatchItem<'static> {
    let mut command = BatchItem::new("set");
    command.path = Some(path.into());
    command.props = Some(props);
    command
}

#[test]
fn sequential_layout_updates_preserve_the_other_axis_and_sibling_attributes() {
    let file = create(FileFormat::Xlsx).unwrap();
    let commands = [
        item(TAB, Props::new().with(Key::wire("name"), "O'Brien, R&D")),
        item("/sheet[1]/A1:B2", Props::new().with(Key::wire("value"), 42)),
        item(TAB, layout()),
        item(
            TAB,
            Props::new()
                .with(Key::wire("freeze"), "B2")
                .with(Key::wire("zoom"), 115),
        ),
        item(
            TAB,
            Props::new()
                .with(Key::wire("printTitleRows"), "$3:$4")
                .with(Key::wire("margin.top"), 1.5)
                .with(Key::wire("protection.sort"), true)
                .with(Key::wire("direction"), "ltr"),
        ),
    ];
    let batch = file.batch(&commands, BatchMode::Atomic).unwrap();
    let saved = batch.file().to_bytes().unwrap();
    let xml = text(&saved, GRID);
    for attr in [
        "zoomScale=\"115\"",
        "rightToLeft=\"0\"",
        "showGridLines=\"0\"",
        "top=\"1.5\"",
        "bottom=\"1\"",
        "sort=\"1\"",
        "formatCells=\"0\"",
    ] {
        assert!(xml.contains(attr), "{xml} lacks {attr}");
    }
    let book = text(&saved, BOOK);
    assert!(
        book.contains("O&apos;&apos;Brien, R&amp;D&apos;!$A:$C"),
        "{book}"
    );
    assert!(book.contains("!$3:$4"));
    assert_eq!(book.matches("_xlnm.Print_Titles").count(), 1);
}

#[test]
fn invalid_layout_values_and_duplicate_keys_are_atomic() {
    let file = create(FileFormat::Xlsx).unwrap();
    let before = file.to_bytes().unwrap();
    for (name, bad) in [
        ("direction", "up"),
        ("gridlines", "sometimes"),
        ("protection.sort", "nope"),
        ("margin.header", "-0.1"),
        ("margin.left", "49"),
        ("margin.left", "49.00001"),
        ("margin.footer", "NaN"),
        ("printTitleRows", "0:2"),
        ("printTitleRows", "3:1"),
        ("printTitleRows", "1:1048577"),
        ("printTitleCols", "XFD:XFE"),
        ("printTitleCols", "Z:A"),
        ("printTitleCols", "A:B,C:D"),
    ] {
        let props = Props::new()
            .with(Key::wire("headings"), false)
            .with(Key::wire(name), bad);
        let error = file.set(TAB, props).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{name} {error}");
        assert_eq!(error.property_wire(), Some(name));
    }
    assert_eq!(
        file.set(TAB, layout().with(Key::wire("GridLines"), true))
            .unwrap_err()
            .code(),
        Code::InvalidArgument
    );
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn refuse_physical_alternatives_and_aliases_before_equal_assignments() {
    let bytes = create(FileFormat::Xlsx)
        .unwrap()
        .set(TAB, layout())
        .unwrap()
        .to_bytes()
        .unwrap();
    for (part, extra) in [
        (
            GRID,
            "<sheetViews><sheetView workbookViewId='0'/></sheetViews>",
        ),
        (GRID, "<sheetProtection sheet='1'/>"),
        (GRID, "<extLst><ext uri='a'><pageMargins/></ext></extLst>"),
        (
            GRID,
            "<mc:AlternateContent xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006'><mc:Fallback><sheetProtection sheet='0'/></mc:Fallback></mc:AlternateContent>",
        ),
        (
            BOOK,
            "<extLst><ext uri='a'><definedName localSheetId='0' name='_xlnm.Print_Titles'>42</definedName></ext></extLst>",
        ),
        (
            "xl/_rels/workbook.xml.rels",
            "<Relationship Id='second' Type='urn:owner' Target='worksheets/sheet1.xml'/>",
        ),
    ] {
        let bad = modify(&bytes, |parts| {
            let xml = parts.get_mut(part).unwrap();
            xml.insert_str(xml.rfind("</").unwrap(), extra);
        });
        let f = open_bytes_owner(bad.clone(), false);
        assert!(f.set(TAB, layout()).is_err(), "{extra}");
        assert_eq!(f.to_bytes().unwrap(), bad);
    }
}

#[test]
fn prefixed_view_and_local_print_titles_preserve_producer_bytes() {
    let bytes = modify(
        &create(FileFormat::Xlsx).unwrap().to_bytes().unwrap(),
        |parts| {
            parts.insert(GRID.into(),format!(r#"<s:worksheet xmlns:s="{MAIN}"><s:sheetViews><x:sheetView xmlns:x="{MAIN}" zoomScale='1&#50;0' workbookViewId="0" showGridLines='1'><x:selection activeCell="B2"/></x:sheetView></s:sheetViews><s:sheetData/><s:sheetProtection password='ABC1' sheet='true'/></s:worksheet>"#));
            let book = parts.get_mut(BOOK).unwrap();
            book.insert_str(
                book.find("</sheets>").unwrap() + 9,
                "<definedNames><definedName name='Untouched'>1+2</definedName></definedNames>",
            );
        },
    );
    let file = open_bytes_owner(bytes, false);
    let saved = file.set(TAB, layout()).unwrap().to_bytes().unwrap();
    let xml = text(&saved, GRID);
    for fragment in [
        "zoomScale='1&#50;0'",
        "showGridLines='0'",
        "password='ABC1' sheet='true'",
        "<x:selection activeCell=\"B2\"/>",
        "<s:pageMargins",
    ] {
        assert!(xml.contains(fragment), "{xml}");
    }
    assert!(text(&saved, BOOK).contains("<definedName name='Untouched'>1+2</definedName>"));
}

#[test]
fn dump_restores_each_sheets_print_titles() {
    let file = create(FileFormat::Xlsx).unwrap();
    assert!(file.dump().unwrap().warnings().is_empty());
    let bytes = file
        .add(
            "/",
            litchi_ops::NewNode::new(litchi_ops::ElementKind::Sheet),
        )
        .unwrap()
        .file
        .set(TAB, Props::new().with(Key::wire("printTitleRows"), "1:2"))
        .unwrap()
        .set(
            "/sheet[2]",
            Props::new().with(Key::wire("printTitleCols"), "A:B"),
        )
        .unwrap()
        .to_bytes()
        .unwrap();
    for eager in [false, true] {
        let dump = open_bytes_owner(bytes.clone(), eager).dump().unwrap();
        assert!(dump.warnings().is_empty());
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(
            text(&replay.file().to_bytes().unwrap(), BOOK),
            text(&bytes, BOOK)
        );
    }
}

#[test]
fn pagebreak_dispatches_to_the_requested_row() {
    let book = create(FileFormat::Xlsx).unwrap();
    let added = book
        .add(
            TAB,
            litchi_ops::NewNode::wire("pagebreak").prop(Key::wire("row"), 20),
        )
        .unwrap();
    let file = open_bytes_owner(added.file.to_bytes().unwrap(), false);
    let row = file.get("/sheet[1]/rowbreak[1]").unwrap();
    assert!(
        row.view()
            .format()
            .unwrap()
            .any(|p| p.key() == "row" && p.to_string() == "20")
    );
}

#[test]
fn raw_validation_dropdown_flag_hides_the_arrow() {
    let path = "/Sheet1/validation[1]";
    let raw = || Key::wire("showDropDown");
    let visible = || Key::wire("inCellDropdown");
    let added = create(FileFormat::Xlsx)
        .unwrap()
        .add(
            TAB,
            litchi_ops::NewNode::wire("validation")
                .prop(Key::wire("type"), "list")
                .prop(Key::wire("ref"), "A1:A20")
                .prop(Key::wire("formula1"), "Yes,No")
                .prop(raw(), true),
        )
        .unwrap()
        .file;
    let protected = added
        .set(TAB, props! {Key::wire("protect") => true})
        .unwrap();
    protected.set(path, props! {raw() => true}).unwrap();
    let err = protected
        .set(path, props! {Key::wire("ShowDropdown") => false})
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("ShowDropdown"));
    let invalid = added
        .set(path, props! {Key::wire("ShowDropdown") => "maybe"})
        .unwrap_err();
    assert_eq!(invalid.code(), Code::InvalidValue);
    assert_eq!(invalid.property_wire(), Some("ShowDropdown"));
    let bytes = added.to_bytes().unwrap();
    for eager in [true, false] {
        let file = open_bytes_owner(bytes.clone(), eager);
        assert!(
            file.get(path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .any(|p| p.key() == "inCellDropdown" && p.to_string() == "false")
        );
        assert_eq!(
            file.set(path, props! {raw()=>true})
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        for props in [
            props! {visible()=>true,raw()=>true},
            props! {raw()=>true,visible()=>true},
        ] {
            let err = file.set(path, props).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some("showDropDown"));
        }
        let commit = file.edit(|e| e.set(path, props! {raw()=>false})).unwrap();
        assert!(
            commit
                .file()
                .get(path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .any(|p| p.key() == "inCellDropdown" && p.to_string() == "true")
        );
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
    }
}

#[test]
fn print_titles_refuse_ambiguous_names_and_non_scalar_formulas() {
    let bytes = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    let name =
        r#"<definedName name="_xlnm.Print_Titles" localSheetId="0">Sheet1!$1:$2</definedName>"#;
    for definition in [
        name.repeat(2),
        name.replace("Sheet1!", "Other!"),
        name.replace("$1:$2", "$A$1:$B$2"),
        name.replace("</definedName>", "<!--keep--></definedName>"),
        name.replace(
            "localSheetId",
            r#"xmlns:t="urn:other" t:name="other" localSheetId"#,
        ),
        name.replace(
            "localSheetId",
            r#"xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main" localSheetId"#,
        ),
    ] {
        let bad = modify(&bytes, |parts| {
            let book = parts.get_mut(BOOK).unwrap();
            book.insert_str(
                book.find("</sheets>").unwrap() + 9,
                &format!("<definedNames>{definition}</definedNames>"),
            );
        });
        let file = open_bytes_owner(bad.clone(), false);
        assert!(file.set(TAB, layout()).is_err(), "{definition}");
        assert_eq!(file.to_bytes().unwrap(), bad);
    }
}

#[test]
fn a_second_sheets_titles_leave_the_first_unchanged() {
    use litchi_ops::{ElementKind, NewNode};
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .add(
            "/",
            NewNode::new(ElementKind::Sheet).prop(Key::wire("name"), "Other"),
        )
        .unwrap()
        .file;
    let original = file.to_bytes().unwrap();
    let edited = file.set("/sheet[2]", layout()).unwrap();
    let bytes = edited.to_bytes().unwrap();
    assert_eq!(member(&original, GRID), member(&bytes, GRID));
    let book = text(&bytes, BOOK);
    assert!(book.contains("localSheetId=\"1\""), "{book}");
    assert!(book.contains("&apos;Other&apos;!$A:$C"), "{book}");
}

fn blank_with(sheet: &str, names: &str) -> Vec<u8> {
    modify(
        &create(FileFormat::Xlsx).unwrap().to_bytes().unwrap(),
        |parts| {
            let xml = parts.get_mut(GRID).unwrap();
            *xml = xml.replace("<sheetData/>", sheet);
            let book = parts.get_mut(BOOK).unwrap();
            book.insert_str(book.find("</sheets>").unwrap() + 9, names);
        },
    )
}

#[test]
fn warning_on_a_protection_key_keeps_the_other_workbook_settings() {
    use litchi_ops::batch::{Options, Unsupported};
    let file = create(FileFormat::Xlsx).unwrap();
    let opts = Options::new().unsupported(Unsupported::Warn);
    for key in ["workbook.password", "WorkbookPassword"] {
        let mut item = BatchItem::new("set");
        item.path = Some("/".into());
        item.props = Some(Props::from_wire([
            ("workbook.lockStructure", "true"),
            (key, "omitted"),
            ("workbook.filterPrivacy", "true"),
        ]));
        let result = file.apply_with(&item, &opts).unwrap();
        let warnings = &result.value().warnings;
        assert_eq!(warnings.len(), 1);
        assert_eq!(warnings[0].property_wire(), Some(key));
        let xml = String::from_utf8(member(
            &result.file().to_bytes().unwrap(),
            "xl/workbook.xml",
        ))
        .unwrap();
        assert!(xml.contains("lockStructure=\"1\"") && xml.contains("filterPrivacy=\"1\""));
    }
}

#[test]
fn restrictions_preserve_the_sheet_switch_and_dormant_verifiers() {
    for enabled in ["", " sheet='0'", " sheet='1'"] {
        for verifier in [
            "",
            " password='ABC1'",
            " algorithmName='SHA-512' hashValue='AQI=' saltValue='AwQ=' spinCount='1000'",
        ] {
            let sheet = format!("<sheetData/><sheetProtection{enabled}{verifier} sort='1'/>");
            let file = open_bytes_owner(blank_with(&sheet, ""), false);
            let edited = file
                .set(TAB, Props::new().with(Key::wire("protection.sort"), false))
                .unwrap();
            assert!(
                text(&edited.to_bytes().unwrap(), GRID)
                    .contains(&sheet.replace("sort='1'", "sort='0'"))
            );
            if enabled != " sheet='1'" {
                edited
                    .set("/sheet[1]/A1", Props::new().with(Key::wire("value"), 5))
                    .unwrap();
            }
        }
    }
    let original = create(FileFormat::Xlsx).unwrap();
    for key in ["formatCells", "insertRows", "sort", "autoFilter"] {
        let edited = original
            .set(
                TAB,
                Props::new().with(Key::wire(format!("protection.{key}")), false),
            )
            .unwrap();
        assert!(
            text(&edited.to_bytes().unwrap(), GRID)
                .contains(&format!("<sheetProtection {key}=\"0\"/>"))
        );
        edited
            .set("/sheet[1]/B2", Props::new().with(Key::wire("value"), 123))
            .unwrap();
    }
}

#[test]
fn view_extensions_survive_a_gridline_change() {
    let sheet = "<sheetViews><sheetView workbookViewId='0' showGridLines='0'/><extLst/></sheetViews><sheetData/>";
    for eager in [true, false] {
        let file = open_bytes_owner(blank_with(sheet, ""), eager);
        let changed = file
            .set(TAB, Props::new().with(Key::wire("gridlines"), true))
            .unwrap();
        let xml = text(&changed.to_bytes().unwrap(), GRID);
        assert!(
            xml.contains("showGridLines='1'") && xml.contains("<extLst/>"),
            "{xml}"
        );
    }
}

#[test]
fn ambiguous_physical_titles_refuse_title_assignments() {
    let name =
        r#"<definedName name="_xlnm.Print_Titles" localSheetId="0">Sheet1!$1:$5</definedName>"#;
    let other = name.replace("$5", "$7");
    let alt = |a: &str, b: &str| {
        format!(
            "<mc:AlternateContent xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006' xmlns:u='urn:future'><mc:Choice Requires='u'>{a}</mc:Choice><mc:Fallback>{b}</mc:Fallback></mc:AlternateContent>"
        )
    };
    let table = |body: &str| format!("<definedNames>{body}</definedNames>");
    for block in [
        table(&format!("{name}{other}")),
        table(&alt(name, &other)),
        alt(&table(name), &table(&other)),
        table(&name.replace("Print_Titles", "_x0050_rint_Titles")),
        table(&name.replace("Print_Titles", "Print_x005F_Titles")),
        table(&name.replace("localSheetId", "function='1' localSheetId")),
    ] {
        let bytes = blank_with("<sheetData/><sheetProtection sort='1'/>", &block);
        for eager in [false, true] {
            let file = open_bytes_owner(bytes.clone(), eager);
            assert!(
                file.set(TAB, Props::new().with(Key::wire("printTitleRows"), "1:2"))
                    .is_err()
            );
            assert_eq!(file.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn titles_require_one_exact_qualifier_and_a_usable_sheet_identity() {
    for name in [
        "RefName,Other",
        "RefName+Other",
        "RefName Other",
        "RefName-Other",
        "RefName&amp;Other",
    ] {
        let block = format!(
            "<definedNames><definedName name='_xlnm.Print_Titles' localSheetId='0'>{name}!$1:$3</definedName></definedNames>"
        );
        let bytes = modify(&blank_with("<sheetData/>", &block), |parts| {
            let book = parts.get_mut(BOOK).unwrap();
            *book = book.replace("name=\"Sheet1\"", &format!("name=\"{name}\""));
        });
        let file = open_bytes_owner(bytes, false);
        assert!(
            file.set(TAB, Props::new().with(Key::wire("printTitleCols"), "A:B"))
                .is_err()
        );
    }
    let bytes = modify(&blank_with("<sheetData/>", ""), |parts| {
        let book = parts.get_mut(BOOK).unwrap();
        *book = book.replace("Sheet1", "a&#13;b");
    });
    let file = open_bytes_owner(bytes, false);
    assert!(
        file.set(TAB, Props::new().with(Key::wire("printTitleCols"), "A:B"))
            .is_err()
    );
}

#[test]
fn titles_refuse_unusable_sheet_identities_atomically() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let titles = Props::new().with(Key::wire("printTitleRows"), "3:4");
    for name in ["A\rB", "_x005F_x000A_", "_x00AB_"] {
        let rename = Props::new().with(Key::wire("name"), name);
        let steps = [item(TAB, rename.clone()), item(TAB, titles.clone())];
        assert!(blank.batch(&steps, BatchMode::Atomic).is_err());
        // The rename itself may also be refused.
        let Ok(named) = blank.set(TAB, rename) else {
            continue;
        };
        let original = named.to_bytes().unwrap();
        assert!(named.set(TAB, titles.clone()).is_err());
        assert_eq!(named.to_bytes().unwrap(), original);
    }
}

#[test]
fn formula_qualifiers_accept_only_reversible_case_changes() {
    for (sheet, qualifier, accepted) in [
        ("Data", "data", true),
        ("ß", "ß", true),
        ("é", "é", true),
        ("ß", "SS", false),
        ("é", "e\u{301}", false),
        ("Σ", "ς", false),
        ("É", "é", true),
        ("Café", "CAFÉ", true),
        ("Δ", "δ", true),
        ("Σ", "σ", true),
        ("Årsrapport", "årsrapport", true),
        ("Отчет", "ОТЧЕТ", true),
    ] {
        let names = format!(
            "<definedNames><definedName name='_xlnm.Print_Titles' localSheetId='0'>'{qualifier}'!$1:$2</definedName></definedNames>"
        );
        let bytes = modify(&blank_with("<sheetData/>", &names), |parts| {
            let book = parts.get_mut(BOOK).unwrap();
            *book = book.replace("Sheet1", sheet);
        });
        for eager in [false, true] {
            let file = open_bytes_owner(bytes.clone(), eager);
            let changed = file.set(TAB, Props::new().with(Key::wire("printTitleCols"), "C:E"));
            assert_eq!(changed.is_ok(), accepted, "{sheet} {qualifier}");
        }
    }
}

#[test]
fn fit_to_page_defaults_are_readable_and_byte_exact() {
    for setup in [
        "",
        r#"<pageSetup paperSize="9"/>"#,
        r#"<pageSetup fitToWidth="1"/>"#,
        r#"<pageSetup fitToHeight="1"/>"#,
        r#"<pageSetup fitToWidth="1" fitToHeight="1"/>"#,
    ] {
        let xml = format!(
            r#"<worksheet xmlns="{MAIN}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetData/>{setup}</worksheet>"#
        );
        let bytes = package_with(false, &xml);
        for eager in [true, false] {
            let file = open_bytes_owner(bytes.clone(), eager);
            let fit = Key::wire("fitToPage");
            let orientation = Key::wire("orientation");
            let check = |file: &File| {
                assert!(
                    file.get(TAB)
                        .unwrap()
                        .view()
                        .format()
                        .unwrap()
                        .any(|p| p.key() == "fitToPage" && p.to_string() == "1x1")
                );
            };
            check(&file);
            let dump = file.dump().unwrap();
            let skipped = dump
                .warnings()
                .iter()
                .filter(|e| e.property_wire() == Some("fitToPage"))
                .count();
            assert_eq!(skipped, 0, "{setup}");
            assert!(dump.items().iter().any(|i| {
                i.props
                    .as_ref()
                    .is_some_and(|p| p.get(fit.clone()).is_some())
            }));
            let same = file.set(TAB, props! {fit.clone() => "1x1"}).unwrap();
            let same = same.set(TAB, props! {fit.clone() => "1x1"}).unwrap();
            assert_eq!(same.to_bytes().unwrap(), bytes);
            for props in [
                props! {fit.clone() => "1x1", orientation.clone() => "landscape"},
                props! {orientation.clone() => "landscape", fit.clone() => "1x1"},
            ] {
                let changed = file.set(TAB, props).unwrap();
                check(&changed);
                assert!(text(&changed.to_bytes().unwrap(), GRID).contains("landscape"));
            }
            assert!(file.set(TAB, props! {fit.clone() => "2x1"}).is_ok());
            assert!(
                file.set(TAB, props! {fit.clone() => "1x1", fit => "1x1"})
                    .is_err()
            );
        }
    }
}

#[test]
fn fit_to_page_defaults_are_checked_on_every_target() {
    use litchi_ops::{ElementKind, NewNode};

    let workbook = create(FileFormat::Xlsx)
        .unwrap()
        .add(
            "/",
            NewNode::new(ElementKind::Sheet).prop(Key::wire("name"), "Other"),
        )
        .unwrap()
        .file;
    let bytes = modify(&workbook.to_bytes().unwrap(), |parts| {
        let sheet = parts.get_mut(GRID).unwrap();
        *sheet = format!(
            r#"<worksheet xmlns="{MAIN}"><sheetPr><pageSetUpPr fitToPage="true"/></sheetPr><sheetData/></worksheet>"#
        );
    });
    let file = open_bytes_owner(bytes.clone(), false);
    assert_eq!(file.query("sheet").unwrap().count(), 2);
    let fit = || props! {Key::wire("fitToPage") => "1x1"};
    assert_eq!(file.set(TAB, fit()).unwrap().to_bytes().unwrap(), bytes);
    use litchi_core::selector::{Path as SelectorPath, Query, Scope};
    let sheets = || {
        Query::parse("sheet")
            .unwrap()
            .with_scope(Scope::Path(Box::new(SelectorPath::parse("/").unwrap())))
    };
    let updated = file.set(sheets(), fit()).unwrap();
    assert_eq!(updated.query("sheet[fitToPage=1x1]").unwrap().count(), 2);
    assert_eq!(
        member(&updated.to_bytes().unwrap(), GRID),
        member(&bytes, GRID)
    );
    assert_eq!(
        updated.set(sheets(), fit()).unwrap().to_bytes().unwrap(),
        updated.to_bytes().unwrap()
    );
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn setting_an_inactive_fit_enables_it_in_either_key_order() {
    use litchi_ops::batch::{Options, Unsupported};

    let bytes = blank_with(
        r#"<sheetData/><pageSetup fitToWidth="1" fitToHeight="1"/>"#,
        "",
    );
    let file = open_bytes_owner(bytes.clone(), false);
    let options = Options::new().unsupported(Unsupported::Warn);
    for value in ["1x1", "2x3"] {
        for reverse in [false, true] {
            let mut fields =
                props! {Key::wire("orientation") => "landscape", Key::wire("FiTtoPage") => value};
            if reverse {
                fields.reverse();
            }
            let mut item = BatchItem::new("set");
            item.path = Some(TAB.into());
            item.props = Some(Props::from_props(fields).unwrap());
            let changed = file.apply_with(&item, &options).unwrap();
            assert!(changed.value().warnings.is_empty());
            assert!(text(&changed.file().to_bytes().unwrap(), GRID).contains(r#"fitToPage="1""#));
            assert!(text(&changed.file().to_bytes().unwrap(), GRID).contains("landscape"));
            let undo = changed.patch().inverse().apply(changed.file()).unwrap();
            assert_eq!(undo.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn autofit_skips_unmeasurable_columns_even_inside_a_span() {
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}"><cols><col min="2" max="4" style="0" hidden="1"/><col min="5" max="5" width="12" customWidth="1"/></cols><sheetData><row r="1"><c r="B1"><f>1+1</f></c></row></sheetData></worksheet>"#
    );
    let bytes = package_with(false, &xml);
    for eager in [false, true] {
        let book = open_bytes_owner(bytes.clone(), eager);
        for col in ["B", "C", "E", "H"] {
            let at = format!("/sheet[1]/col[{col}]");
            let same = book
                .set(at.as_str(), props! {Key::wire("autofit")=>true})
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn column_edits_order_the_effective_spans_and_preserve_interleaved_markup() {
    let cols = r#"<cols><col min="8" max="8" width="8"/><!--keep--><col min="2" max="5" width="12" z:keep="yes"/><col min="3" max="3" width="7" hidden="1"/></cols>"#;
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}" xmlns:z="urn:test">{cols}<sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData></worksheet>"#
    );
    let bytes = package_with(false, &xml);
    for eager in [true, false] {
        let book = open_bytes_owner(bytes.clone(), eager);
        let cell = book
            .set("/Data/A1", props! {Key::wire("value") => 43})
            .unwrap();
        assert!(text(&cell.to_bytes().unwrap(), GRID).contains(cols));
        let commands = [
            item("/Data/col[F]", Props::new().with(Key::wire("width"), 10.0)),
            item("/Data/col[D]", Props::new().with(Key::wire("outline"), 1)),
            item(
                "/Data/col[A]",
                Props::new().with(Key::wire("autofit"), true),
            ),
        ];
        let commit = book.batch(&commands, BatchMode::Atomic).unwrap();
        let out = text(&commit.file().to_bytes().unwrap(), GRID);
        let sequence: Vec<_> = out
            .split(" min=\"")
            .skip(1)
            .map(|s| &s[..s.find('"').unwrap()])
            .collect();
        assert_eq!(sequence, ["1", "2", "3", "4", "5", "6", "8"], "{out}");
        assert_eq!(out.matches("<!--keep-->").count(), 1);
        assert_eq!(out.matches("z:keep=\"yes\"").count(), 3);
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
    }
}

#[test]
fn combined_print_and_view_settings_preserve_unrelated_sheet_content() {
    use litchi_ops::{ElementKind, NewNode};
    let first = create(FileFormat::Xlsx).unwrap();
    let new = NewNode::new(ElementKind::Sheet)
        .prop(Key::wire("name"), "Print")
        .prop(Key::wire("paperSize"), 9)
        .prop(Key::wire("fitToPage"), "1x0");
    let file = first.add("/", new).unwrap().file;
    assert_eq!(file.query("sheet[paperSize=9]").unwrap().count(), 1);
    let input = file.to_bytes().unwrap();
    let props = || {
        Props::from_wire([
            ("orientation", "landscape"),
            ("paperSize", "9"),
            ("fitToPage", "0x1"),
            ("printArea", "A1:D6"),
            ("printTitleRows", "1:1"),
            ("printTitleCols", "A:A"),
            ("margin.top", "1.0in"),
            ("margin.left", "0.5in"),
        ])
    };
    let tx = file.edit(|e| e.set("/Print", props())).unwrap();
    let saved = tx.file().to_bytes().unwrap();
    assert_eq!(member(&saved, GRID), member(&input, GRID));
    assert_eq!(
        tx.patch()
            .inverse()
            .apply(tx.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        input
    );
    let file = open_bytes_owner(saved.clone(), false);
    assert_eq!(
        file.set("/Print", props()).unwrap().to_bytes().unwrap(),
        saved
    );
    let dump = file.dump().unwrap();
    let creation = dump
        .items()
        .iter()
        .find(|i| i.kind.as_deref() == Some("sheet"))
        .unwrap();
    assert!(
        creation
            .props
            .as_ref()
            .unwrap()
            .get(Key::wire("fitToPage"))
            .is_some()
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = first.batch(dump.items(), mode).unwrap();
        assert_eq!(
            replay.file().query("sheet[fitToPage=0x1]").unwrap().count(),
            1
        );
        let change = |paper, fit| {
            item(
                "/Print",
                Props::from_wire([("paperSize", paper), ("fitToPage", fit)]),
            )
        };
        let next = file
            .batch(&[change("1", "1x0"), change("9", "0x1")], mode)
            .unwrap();
        assert_eq!(
            next.file()
                .query("sheet[paperSize=9][fitToPage=0x1]")
                .unwrap()
                .count(),
            1
        );
    }
    let clear = file
        .set("/Print", props! { Key::wire("fitToPage")=>"none"})
        .unwrap();
    assert_eq!(clear.query("sheet[fitToPage]").unwrap().count(), 0);
    let shown = file
        .set(
            "/Print",
            Props::from_wire([
                ("tabColor", "C0392B"),
                ("gridlines", "false"),
                ("headings", "false"),
                ("zoom", "125"),
                ("autoFilter", "A1:B5"),
                ("direction", "rtl"),
            ]),
        )
        .unwrap();
    let sheet = text(&shown.to_bytes().unwrap(), "xl/worksheets/sheet2.xml");
    for value in [
        "C0392B",
        "showGridLines=\"0\"",
        "showRowColHeaders=\"0\"",
        "zoomScale=\"125\"",
        "A1:B5",
        "rightToLeft=\"1\"",
    ] {
        assert!(sheet.contains(value), "{sheet}");
    }
}

#[test]
fn page_setup_invalid_values_do_not_partially_apply() {
    let book = create(FileFormat::Xlsx).unwrap();
    for (key, value) in [
        ("paperSize", "48"),
        ("paperSize", "-1"),
        ("fitToPage", "32768x1"),
        ("fitToPage", "0x"),
    ] {
        let err = book
            .set(
                TAB,
                Props::from_wire([("orientation", "landscape"), (key, value)]),
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some(key));
    }
}
