//! Edits to markup from another producer.
use super::*;
use litchi_opc::{OpcPackage, PackURI};

pub(super) const PART: &str = "/xl/charts/chartEx1.xml";

pub(super) fn example() -> File {
    create(FileFormat::Xlsx)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("chart")
                .prop(Key::wire("chartType"), "funnel")
                .prop(Key::wire("data"), "A:3,2,1")
                .prop(Key::wire("title"), "Sales")
                .prop(Key::wire("title.color"), "tx1")
                .prop(Key::wire("chartFill"), "FF0000")
                .prop(Key::wire("chartborder"), "tx1:0.75")
                .prop(Key::wire("plotFill"), "112233-445566:45"),
        )
        .unwrap()
        .file
}

pub(super) fn alter(file: &File, name: &str, edit: impl FnOnce(&str) -> String) -> File {
    let mut package =
        OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let part = package.get_part_mut(&PackURI::new(name).unwrap()).unwrap();
    let xml = std::str::from_utf8(part.blob()).unwrap();
    let next = edit(xml);
    assert_ne!(next, xml);
    part.set_blob(next.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    open_bytes(bytes).unwrap()
}

pub(super) fn xml(file: &File) -> String {
    let package = OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    String::from_utf8(
        package
            .get_part(&PackURI::new(PART).unwrap())
            .unwrap()
            .blob()
            .to_vec(),
    )
    .unwrap()
}

#[test]
fn plain_paints_replace_modified_colors_and_uneven_gradients() {
    let original = example();
    for (key, value, from, to) in [
        (
            "chartFill",
            "FF0000",
            r#"<a:srgbClr val="FF0000"/>"#,
            r#"<a:srgbClr val="FF0000"><a:alpha val="20000"/></a:srgbClr>"#,
        ),
        (
            "title.color",
            "tx1",
            r#"<a:schemeClr val="tx1"/>"#,
            r#"<a:schemeClr val="tx1"><a:lumMod val="50000"/></a:schemeClr>"#,
        ),
        (
            "chartborder",
            "tx1:0.75",
            r#"<a:schemeClr val="tx1"/>"#,
            r#"<a:schemeClr val="tx1"><a:lumOff val="50000"/></a:schemeClr>"#,
        ),
        (
            "plotFill",
            "112233-445566:45",
            r#"pos="100000""#,
            r#"pos="90000""#,
        ),
        (
            "plotFill",
            "112233-445566:45",
            r#"scaled="1""#,
            r#"scaled="0""#,
        ),
    ] {
        let file = alter(&original, PART, |s| s.replace(from, to));
        if key == "title.color" {
            assert!(
                !file
                    .get(PATH)
                    .unwrap()
                    .view()
                    .format()
                    .unwrap()
                    .any(|p| p.key() == "title.color")
            );
        }
        let change = set(Props::from_wire([(key, value)]));
        let edited = file.apply(&change).unwrap();
        assert!(edited.value().changed, "{key} {to}");
        let after = xml(edited.file());
        let tag = match key {
            "chartborder" => after.rsplit_once("<a:ln").unwrap().1,
            "title.color" => after.split_once("</cx:title>").unwrap().0,
            _ => &after,
        };
        assert!(!tag.contains(to), "{key}");
        assert_eq!(
            edited
                .file()
                .apply(&change)
                .unwrap()
                .file()
                .to_bytes()
                .unwrap(),
            edited.file().to_bytes().unwrap()
        );
        assert_eq!(
            edited
                .patch()
                .inverse()
                .apply(edited.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn literal_title_gets_a_visible_run_but_a_formula_stays_linked() {
    let original = example();
    for (formula, text, body) in [
        ("", "A &amp; B", ""),
        ("", "A &amp; B", "<cx:txPr><a:bodyPr/><a:p/></cx:txPr>"),
        ("<cx:f>Sheet1!A1</cx:f>", "Cached", ""),
        ("", "", ""),
    ] {
        let file = alter(&original, PART, |s| {
            let (head, tail) = s.split_once("<cx:tx>").unwrap();
            let (_, tail) = tail.split_once("</cx:title>").unwrap();
            format!(
                "{head}<cx:tx><cx:txData>{formula}<cx:v>{text}</cx:v></cx:txData></cx:tx>{body}</cx:title>{tail}"
            )
        });
        let item = set(Props::from_wire([
            ("chartFill", "112233"),
            ("TiTle.SiZe", "26pt"),
        ]));
        if formula.is_empty() && !text.is_empty() {
            let after = file.apply(&item).unwrap();
            let result = xml(after.file());
            assert!(result.contains("<a:t>A &amp; B</a:t>"), "{result}");
            assert!(result.contains(r#"<a:rPr sz="2600""#));
            assert_eq!(read(after.file(), "title.size"), "26pt");
            assert!(!after.file().apply(&item).unwrap().value().changed);
        } else {
            use litchi_ops::batch::{Options, Unsupported};
            let failure = file.apply(&item).unwrap_err();
            assert_eq!(failure.code(), Code::UnsupportedProperty);
            assert_eq!(failure.property_wire(), Some("TiTle.SiZe"));
            let edited = file
                .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
                .unwrap();
            assert_eq!(edited.value().warnings.len(), 1);
            assert_eq!(read(edited.file(), "chartFill"), "#112233");
            assert!(xml(edited.file()).contains(&format!("{formula}<cx:v>{text}</cx:v>")));
        }
    }
}

#[test]
fn office_title_cache_and_display_run_follow_the_same_edit() {
    use litchi_ops::batch::{Options, Unsupported};
    for link in ["", "<cx:f>Sheet1!A1</cx:f>"] {
        let file = alter(&example(), PART, |s| {
            let (head, rest) = s.split_once("<cx:tx>").unwrap();
            let (_, tail) = rest.split_once("</cx:title>").unwrap();
            format!(
                "{head}<cx:tx><cx:txData>{link}<cx:v>Sales</cx:v></cx:txData></cx:tx><cx:txPr><a:bodyPr/><a:p><a:r><a:t>Older</a:t></a:r></a:p></cx:txPr></cx:title>{tail}"
            )
        });
        for props in [
            [("TiTle", "Sales"), ("legend", "right")],
            [("legend", "right"), ("TiTle", "Sales")],
        ] {
            let action = set(Props::from_wire(props));
            let options = Options::new().unsupported(Unsupported::Warn);
            let result = file.apply_with(&action, &options).unwrap();
            assert_eq!(read(result.file(), "legend"), "right");
            let bytes = xml(result.file());
            if link.is_empty() {
                assert!(bytes.contains("<a:t>Sales</a:t>") && !bytes.contains("Older"));
                assert!(!result.file().apply(&action).unwrap().value().changed);
            } else {
                assert_eq!(result.value().warnings[0].property_wire(), Some("TiTle"));
                assert!(bytes.contains(link) && bytes.contains("Older"));
            }
        }
    }
}
