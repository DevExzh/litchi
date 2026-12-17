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
            "sheet=\"1\"",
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
