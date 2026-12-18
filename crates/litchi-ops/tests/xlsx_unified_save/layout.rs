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
fn layout_preserves_parts_and_replays_in_both_owners() {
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
        let dump = reopened.dump().unwrap();
        assert_eq!(
            dump.items().last().unwrap().props.as_ref().unwrap(),
            &layout()
        );
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        let round = open_bytes_owner(replay.file().to_bytes().unwrap(), !eager);
        assert_eq!(round.dump().unwrap().items(), dump.items());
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
fn a_second_sheets_titles_replay_without_changing_the_first() {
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
    let dump = edited.dump().unwrap();
    let replay = create(FileFormat::Xlsx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(replay.file().dump().unwrap().items(), dump.items());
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

fn replay(file: &File, expected_warnings: &[&str]) -> Vec<u8> {
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings().len(),
        expected_warnings.len(),
        "{:?}",
        dump.warnings()
    );
    for block in expected_warnings {
        assert!(
            dump.warnings()
                .iter()
                .any(|e| e.to_string().contains(block)),
            "{block}: {:?}",
            dump.warnings()
        );
    }
    create(FileFormat::Xlsx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap()
        .file()
        .to_bytes()
        .unwrap()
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
            let warnings = if verifier.is_empty() {
                &[][..]
            } else {
                &["protection"][..]
            };
            let xml = text(&replay(&edited, warnings), GRID);
            assert_eq!(
                xml.contains("sheetProtection"),
                verifier.is_empty(),
                "{xml}"
            );
            assert_eq!(xml.contains("sort=\"0\""), verifier.is_empty(), "{xml}");
            assert_eq!(
                xml.contains(" sheet=\"1\""),
                enabled == " sheet='1'" && verifier.is_empty(),
                "{xml}"
            );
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
fn protection_replay_never_reconstructs_only_part_of_the_policy() {
    for attrs in [
        "sheet='1' deleteRows='0' sort='0' formatColumns='0' objects='1'",
        "sheet='1' password='ABC1' sort='0'",
        "sheet='1' selectLockedCells='0'",
    ] {
        let bytes = blank_with(&format!("<sheetData/><sheetProtection {attrs}/>"), "");
        for eager in [false, true] {
            let sheet = text(
                &replay(&open_bytes_owner(bytes.clone(), eager), &["protection"]),
                GRID,
            );
            assert!(!sheet.contains("sheetProtection"), "{sheet}");
        }
    }
    let file = open_bytes_owner(
        blank_with("<sheetData/><sheetProtection sheet='1'/>", ""),
        false,
    );
    assert!(text(&replay(&file, &[]), GRID).contains("sheet=\"1\""));
}

#[test]
fn replay_isolates_views_protection_print_options_and_margins() {
    let view = "<sheetView workbookViewId='0' showGridLines='0'/>";
    let margin = "<pageMargins left='.25' right='.5' top='1' bottom='1' header='.2' footer='.3'/>";
    for (views, warnings) in [
        (format!("{view}<extLst/>"), vec!["print options"]),
        (
            format!("{view}<sheetView workbookViewId='1'/>"),
            vec!["sheet view", "print options"],
        ),
    ] {
        let sheet = format!(
            "<sheetViews>{views}</sheetViews><sheetData><row r='1'><c r='A1'><v>3</v></c></row></sheetData><sheetProtection sort='0' sheet='1'/><printOptions gridLines='1'/>{margin}"
        );
        for eager in [true, false] {
            let f = open_bytes_owner(blank_with(&sheet, ""), eager);
            let output = text(&replay(&f, &warnings), GRID);
            assert_eq!(
                output.contains("showGridLines=\"0\""),
                warnings.len() == 1,
                "{output}"
            );
            assert!(
                output.contains("sort=\"0\"")
                    && output.contains("left=\"0.25\"")
                    && output.contains("sheet=\"1\""),
                "{output}"
            );
            if warnings.len() == 1 {
                let changed = f
                    .set(TAB, Props::new().with(Key::wire("gridlines"), true))
                    .unwrap();
                assert!(text(&changed.to_bytes().unwrap(), GRID).contains("<extLst/>"));
            }
        }
    }
}

#[test]
fn ambiguous_physical_titles_warn_instead_of_freezing_a_branch() {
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
            let output = replay(&file, &["print titles"]);
            assert!(!text(&output, BOOK).contains("Print_Titles"));
            assert!(text(&output, GRID).contains("sort=\"1\""));
        }
    }
}

#[test]
fn titles_require_one_exact_qualifier_and_a_replayable_sheet_identity() {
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
        assert!(!text(&replay(&file, &["print titles"]), BOOK).contains("Print_Titles"));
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
    let escaped = modify(
        &blank_with(
            "<sheetData/>",
            "<definedNames><definedName name='_xlnm.Print_Titles' localSheetId='0'>'_x005F_x000A_'!$1:$2</definedName></definedNames>",
        ),
        |parts| {
            let book = parts.get_mut(BOOK).unwrap();
            *book = book.replace("Sheet1", "_x005F_x000A_");
        },
    );
    assert!(
        !text(
            &replay(&open_bytes_owner(escaped, false), &["print titles"]),
            BOOK
        )
        .contains("Print_Titles")
    );
}

#[test]
fn replay_preserves_character_references_in_sheet_names() {
    for ch in [9, 10, 13] {
        let bytes = modify(&blank_with("<sheetData/>", ""), |parts| {
            let book = parts.get_mut(BOOK).unwrap();
            *book = book.replace("Sheet1", &format!("a&#{ch};b"));
        });
        let file = open_bytes_owner(bytes, false);
        let cols = Props::new().with(Key::wire("printTitleCols"), "A:C");
        let file = if ch == 13 {
            assert!(file.set(TAB, cols).is_err());
            file
        } else {
            file.set(TAB, cols).unwrap()
        };
        let saved = replay(&file, &[]);
        assert!(text(&saved, BOOK).contains(&format!("a&#{ch};b")));
        let reopened = open_bytes_owner(saved, true);
        assert_eq!(
            file.dump().unwrap().items(),
            reopened.dump().unwrap().items()
        );
    }
}

#[test]
fn unusable_title_identities_are_atomic_in_either_order() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let titles = Props::new().with(Key::wire("printTitleRows"), "3:4");
    for name in ["A\rB", "_x005F_x000A_", "_x00AB_"] {
        let rename = Props::new().with(Key::wire("name"), name);
        let before = blank.set(TAB, titles.clone()).unwrap();
        let original = before.to_bytes().unwrap();
        assert!(before.set(TAB, rename.clone()).is_err());
        assert_eq!(before.to_bytes().unwrap(), original);
        let named = blank.set(TAB, rename.clone()).unwrap();
        assert!(named.set(TAB, titles.clone()).is_err());
        for steps in [
            [item(TAB, rename.clone()), item(TAB, titles.clone())],
            [item(TAB, titles.clone()), item(TAB, rename)],
        ] {
            assert!(blank.batch(&steps, BatchMode::Atomic).is_err());
        }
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
            let renamed = file.set(TAB, Props::new().with(Key::wire("name"), "New name"));
            assert_eq!(renamed.is_ok(), accepted, "rename {sheet} {qualifier}");
            let warnings = if accepted {
                &[][..]
            } else {
                &["print titles"][..]
            };
            assert_eq!(
                text(&replay(&file, warnings), BOOK).contains("Print_Titles"),
                accepted
            );
        }
    }
}

#[test]
fn editable_ranges_prevent_partial_protection_replay() {
    let ranges = r#"<protectedRanges><protectedRange name="Input" sqref="A1"/></protectedRanges>"#;
    let extension = r#"<extLst><ext uri="{2CEEF56B-AD31-424D-93B8-A0C2F11007F4}"><x14:protectedRanges xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:protectedRange name="Input"><xm:sqref>A1</xm:sqref></x14:protectedRange></x14:protectedRanges></ext></extLst>"#;
    for exceptions in [
        ranges.to_owned(),
        ranges.replace("sqref=", "password='CAFE' sqref="),
        format!(
            "<mc:AlternateContent xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006' xmlns:f='urn:future'><mc:Choice Requires='f'>{ranges}</mc:Choice><mc:Fallback/></mc:AlternateContent>"
        ),
        extension.to_owned(),
    ] {
        let body = format!(
            "<sheetViews><sheetView workbookViewId='0' showGridLines='0'/></sheetViews><sheetData/><sheetProtection sheet='1' sort='0'/>{exceptions}"
        );
        for eager in [false, true] {
            let file = open_bytes_owner(blank_with(&body, ""), eager);
            let sheet = text(&replay(&file, &["protection"]), GRID);
            assert!(!sheet.contains("sheetProtection"), "{sheet}");
            assert!(sheet.contains("showGridLines=\"0\""));
        }
    }
}

#[test]
fn closing_tag_text_does_not_change_the_eager_dump() {
    for contents in [
        "<!-- </sheetData> -->",
        "<row r='1'><c r='A1' t='inlineStr'><is><t><![CDATA[</sheetData>]]></t></is></c></row>",
    ] {
        let data = blank_with(
            &format!(
                "<sheetViews><sheetView workbookViewId='0' showGridLines='0'/></sheetViews><sheetData>{contents}</sheetData><sheetProtection sheet='1'/><pageMargins left='.5' right='.5' top='1' bottom='1' header='.2' footer='.3'/>"
            ),
            "",
        );
        let eager = open_bytes_owner(data.clone(), true);
        let source = open_bytes_owner(data, false);
        assert_eq!(
            eager.dump().unwrap().items(),
            source.dump().unwrap().items()
        );
        let sheet = text(&replay(&eager, &[]), GRID);
        assert!(
            sheet.contains("showGridLines=\"0\"")
                && sheet.contains("left=\"0.5\"")
                && sheet.contains("sheetProtection")
        );
    }
}

#[test]
fn coalesced_numeric_cells_keep_protection() {
    use std::fmt::Write as _;
    for count in [345, 400, 1000] {
        let mut body = String::from("<sheetData>");
        for i in 1..=count {
            write!(body, "<row r='{i}'><c r='A{i}'><v>{i}</v></c></row>").unwrap();
        }
        body.push_str("</sheetData><sheetProtection sheet='1' sort='0'/>");
        let file = open_bytes_owner(blank_with(&body, ""), false);
        let sheet = text(&replay(&file, &[]), GRID);
        assert!(sheet.contains("sheet=\"1\"") && sheet.contains("sort=\"0\""));
    }
}

#[test]
fn dump_warns_for_conditional_tabs_and_unrepresented_view_options() {
    let alt = |body: &str| {
        format!(
            "<mc:AlternateContent xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006' xmlns:f='urn:future'><mc:Choice Requires='f'/><mc:Fallback>{body}</mc:Fallback></mc:AlternateContent>"
        )
    };
    let view = "<sheetViews><sheetView workbookViewId='0' zoomScale='133'><pane ySplit='1' state='frozen' topLeftCell='A2'/></sheetView></sheetViews>";
    let body = format!(
        "{}{view}<sheetData/>{}",
        alt("<sheetPr><tabColor rgb='FF112233'/></sheetPr>"),
        alt("<autoFilter ref='A1:B8'/>")
    );
    let file = open_bytes_owner(blank_with(&body, ""), false);
    let sheet = text(&replay(&file, &["tab colour", "pane", "filter"]), GRID);
    assert!(!sheet.contains("tabColor") && !sheet.contains("autoFilter"));
}

#[test]
fn rename_checks_each_reference_in_complex_expressions() {
    for (sheet, formula) in [
        ("ß", "('SS'!$1:$2)"),
        ("ß", "'ß'!$A:$B,('SS'!$1:$3)"),
        ("ß", "OFFSET('SS'!$A$1,0,0,2,16384)"),
        ("é", "(e\u{301}!$1:$2)"),
        ("_x005F_x000A_", "'_x000A_'!$1:$2"),
        ("_x0061_", "a!$1:$2"),
    ] {
        let names = format!(
            "<definedNames><definedName name='_xlnm.Print_Titles' localSheetId='0'>{formula}</definedName></definedNames>"
        );
        let bytes = modify(&blank_with("<sheetData/>", &names), |parts| {
            let book = parts.get_mut(BOOK).unwrap();
            *book = book.replace("Sheet1", sheet);
        });
        for eager in [false, true] {
            let file = open_bytes_owner(bytes.clone(), eager);
            let original = file.to_bytes().unwrap();
            assert!(
                file.set(TAB, Props::new().with(Key::wire("name"), "O'Neil, Δ!"))
                    .is_err(),
                "{formula}"
            );
            assert_eq!(file.to_bytes().unwrap(), original);
        }
    }
}

#[test]
fn unsafe_rename_checks_dependencies_without_local_titles() {
    let cell = "<sheetData><row r='1'><c r='A1'><f>Sheet1!B1</f></c></row></sheetData>";
    let names = "<definedNames><definedName name='Cost'>Sheet1!$B$1</definedName></definedNames>";
    for (sheet, names) in [(cell, ""), ("<sheetData/>", names)] {
        for eager in [false, true] {
            let file = open_bytes_owner(blank_with(sheet, names), eager);
            let rename =
                |name: &'static str| file.set(TAB, Props::new().with(Key::wire("name"), name));
            for name in ["A\rB", "_x0061_", "_x005F_x000A_"] {
                assert!(rename(name).is_err());
            }
            let control = rename("Other").unwrap().to_bytes().unwrap();
            assert!(text(&control, if names.is_empty() { GRID } else { BOOK }).contains("Other!"));
        }
    }
}

#[test]
fn unrelated_escaped_sheet_names_do_not_trigger_title_warnings() {
    for block in [
        "<workbookProtection lockStructure='1'/>",
        "<bookViews><workbookView/><workbookView/></bookViews>",
    ] {
        let bytes = modify(&blank_with("<sheetData/>", ""), |parts| {
            let book = parts.get_mut(BOOK).unwrap();
            *book = book
                .replace("Sheet1", "R&amp;D")
                .replace("<sheets>", &format!("{block}<sheets>"));
        });
        let file = open_bytes_owner(bytes, false);
        assert!(
            file.dump()
                .unwrap()
                .warnings()
                .iter()
                .all(|w| !w.to_string().contains("print titles"))
        );
    }
}

#[test]
fn dump_warns_about_alternate_views_and_sheet_sorting() {
    for attr in [
        "view='pageLayout'",
        "zoomScaleNormal='150'",
        "zoomScalePageLayoutView='175'",
        "zoomScaleSheetLayoutView='110'",
        "zoomScale='1&#48;0'",
    ] {
        let body =
            format!("<sheetViews><sheetView workbookViewId='0' {attr}/></sheetViews><sheetData/>");
        let file = open_bytes_owner(blank_with(&body, ""), false);
        replay(&file, if attr.contains("&#") { &[] } else { &["zoom"] });
    }
    let body = "<sheetData/><autoFilter ref='A1:B5'/><sortState ref='A1:B5'><sortCondition ref='B1:B5'/></sortState>";
    let file = open_bytes_owner(blank_with(body, ""), false);
    let saved = replay(&file, &["sorting"]);
    assert!(text(&saved, GRID).contains("autoFilter"));
}

#[test]
fn unquoted_unicode_dependencies_are_checked_before_rename() {
    let cell = "<sheetData><row r='1'><c r='A1'><f>δ!B1</f></c></row></sheetData>";
    for names in [
        "",
        "<definedNames><definedName name='_xlnm.Print_Titles' localSheetId='0'>δ!$1:$2</definedName></definedNames>",
    ] {
        let bytes = modify(&blank_with(cell, names), |parts| {
            let book = parts.get_mut(BOOK).unwrap();
            *book = book.replace("Sheet1", "Δ");
        });
        let file = open_bytes_owner(bytes, false);
        let rename = |name: &'static str| file.set(TAB, Props::new().with(Key::wire("name"), name));
        assert!(rename("A\rB").is_err());
        if !names.is_empty() {
            let renamed = rename("Other").unwrap().to_bytes().unwrap();
            assert!(text(&renamed, BOOK).contains("Other!$1:$2"));
            assert!(text(&renamed, GRID).contains("Other!B1"));
        }
    }
}
