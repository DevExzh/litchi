//! Lexical preservation across equivalent producer layouts.
use super::{
    File, Key, MAP, Must, input, mapped, namespaces::raw_parts, part, prop, props, reopen, xml,
};
use litchi_ops::{BatchItem, BatchMode, ItemResult, Props};

fn source(styles: &str, rows: &str) -> File {
    let file = input("", "", "", "", "");
    let text = xml(&file)
        .replace(
            "</office:automatic-styles>",
            &format!("{styles}</office:automatic-styles>"),
        )
        .replacen("</table:table>", &format!("{rows}</table:table>"), 1);
    raw_parts(&text, &part(&file, "styles.xml"))
}

fn apply(file: &File, item: &BatchItem<'_>, mode: Option<BatchMode>) -> File {
    if let Some(mode) = mode {
        let result = file.batch([item], mode).must();
        assert!(
            matches!(&result.value()[0],ItemResult::Applied(ok) if ok.changed && ok.warnings.is_empty())
        );
        reopen(result.file(), false)
    } else {
        let result = file.apply(item).must();
        assert!(result.value().changed && result.value().warnings.is_empty());
        reopen(result.file(), false)
    }
}

fn commands() -> [BatchItem<'static>; 4] {
    let mut add = BatchItem::new("add");
    add.parent = Some("/S".into());
    add.kind = Some("cellIs".into());
    add.props = Some(
        Props::from_props(
            props! {Key::wire("ref")=>"A1",Key::wire("value")=>"1",Key::wire("fill")=>"#FF0000"},
        )
        .must(),
    );
    let mut change = BatchItem::new("set");
    change.path = Some("/S/cf[1]".into());
    change.props = Some(Props::from_props(props! {Key::wire("value")=>"8"}).must());
    let mut moved = change.clone();
    moved.props = Some(Props::from_props(props! {Key::wire("ref")=>"C1"}).must());
    let mut remove = BatchItem::new("remove");
    remove.path = change.path.clone();
    [add, change, moved, remove]
}

const MODES: [Option<BatchMode>; 3] = [None, Some(BatchMode::Atomic), Some(BatchMode::BestEffort)];

#[test]
fn rule_splices_leave_cell_payloads_and_neighbours_byte_identical() {
    let items = commands();
    for (entity, decoded) in [("&#10;", "\n"), ("&#9;", "\t"), ("&#xD;", "\r")] {
        let other = format!(
            r#"<table:table-cell office:value-type = "string" office:string-value="X{entity}Y" />"#
        );
        let row = format!(
            r#"<table:table-row>
  <table:table-cell office:value-type = 'float' office:value="5" table:formula="of:=2+3" />
  {other}
  <table:table-cell office:value-type="string" office:string-value="A{entity}B"/>
</table:table-row>"#
        );
        for mode in MODES {
            let mut f = source("", &row);
            let initial = xml(&f);
            for (step, item) in items.iter().enumerate() {
                f = apply(&f, item, mode);
                let text = xml(&f);
                assert_eq!(prop(&f, "/S/B1", "value"), Some(format!("X{decoded}Y")));
                assert_eq!(prop(&f, "/S/C1", "value"), Some(format!("A{decoded}B")));
                assert!(text.contains(&other));
                assert_eq!(prop(&f, "/S/A1", "formula").as_deref(), Some("of:=2+3"));
                assert_eq!(f.query("cf").must().count(), usize::from(step < 3));
            }
            assert_eq!(xml(&f), initial);
            let mapped_row = row.replacen(
                "<table:table-cell ",
                r#"<table:table-cell table:style-name="ce" "#,
                1,
            );
            let only = source(&mapped("ce", MAP), &mapped_row);
            let removed = apply(&only, &items[3], mode);
            assert!(xml(&removed).contains(&other));
            assert_eq!(
                prop(&removed, "/S/B1", "value"),
                Some(format!("X{decoded}Y"))
            );
            assert_eq!(removed.query("cf").must().count(), 0);
        }
    }
}

#[test]
fn copied_properties_keep_character_references_and_paired_children() {
    let row = r#"<table:table-row><table:table-cell table:style-name="Orig" office:value-type="float" office:value="5"/></table:table-row>"#;
    let [add, _, _, remove] = commands();
    for close in [
        "> </style:text-properties>",
        ">\n  </style:text-properties >",
        "/>",
    ] {
        let child = format!(
            r#"<style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:font-family = "X&#10;&#9;&#xD;Y" fo:font-weight="bold"{close}"#
        );
        let f = source(&mapped("Orig", &child), row);
        let added = apply(&f, &add, None);
        assert_eq!(xml(&added).matches(&child).count(), 2);
        let removed = apply(&added, &remove, None);
        assert_eq!(xml(&removed), xml(&f));
    }
}
