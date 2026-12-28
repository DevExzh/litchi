//! Projection after a cell, structure or style edit.
use super::{
    EXT, Key, MAP, Must, NewNode, comparison, input, mapped, part, position, props, with_parts,
    workbook, xml,
};

#[test]
fn ordinary_style_ignores_namespace_declarations_when_reclaiming_padding() {
    let file = workbook();
    let content = xml(&file).replace(
        r#" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2""#,
        "",
    );
    let file = with_parts(&content, &part(&input("", "", "", "", ""), "styles.xml"));
    for (range, kind) in [("A1:XFD1", "col"), ("B1:B1048576", "row")] {
        let added = file
            .add("/Sheet1", comparison(range, "greaterThan", "1", "#FF0000"))
            .must()
            .file;
        added
            .add("/Sheet1", NewNode::wire(kind).at(position(0)))
            .must();
        let removed = added.remove("/Sheet1/cf[1]").must();
        assert!(!xml(&removed).contains("cfpad"));
        assert!(!xml(&removed).contains("LitchiMap"));
        if kind == "col" {
            removed
                .add("/Sheet1", NewNode::wire(kind).at(position(0)))
                .must();
        }
    }
}

#[test]
fn deleting_a_sheet_releases_only_its_last_default_style_reference() {
    for run in [
        r#"<table:table-row table:default-cell-style-name='a'><table:table-cell/></table:table-row>"#,
        r#"<table:table-column table:default-cell-style-name='a'/>"#,
    ] {
        let rule = MAP.replace(r#" style:base-cell-address="S.A1""#, "");
        let file = input(&mapped("a", &rule), "", run, EXT, "");
        let other = xml(&file).replace("<table:table-row/>", run);
        let shared = with_parts(&other, &part(&file, "styles.xml"));
        assert!(xml(&shared.remove("/S").must()).contains(&rule));
        assert!(!xml(&file.remove("/S").must()).contains(&rule));
    }
}

#[test]
fn value_only_preserves_a_preexisting_conflict_until_a_style_or_rule_edit() {
    let cell = r#"<table:table-row><table:table-cell table:style-name="a" office:value-type="float" office:value="5"/></table:table-row>"#;
    let stale = MAP.replace("&gt;1", "&gt;9");
    let file = input(&mapped("a", &stale), "", cell, EXT, "");
    let changed = file.set("/S/A1", props! {Key::wire("value")=>6}).must();
    assert!(xml(&changed).contains(&stale));
    let fixed = changed
        .set("/S/cf[1]", props! {Key::wire("value")=>"1"})
        .must();
    assert!(!xml(&fixed).contains(&stale));
    assert!(xml(&fixed).contains(MAP));
}

#[test]
fn moving_and_removing_rules_restores_direct_styles_over_random_defaults() {
    use std::fmt::Write as _;
    let mut state = 4211_u32;
    let mut choose = || {
        state = state.wrapping_mul(1664525).wrapping_add(1013904223);
        ["", "Plain", "Bold", "Italic", "Twin"][(state >> 12) as usize % 5]
    };
    let attr = |key: &str, name: &str| {
        if name.is_empty() {
            String::new()
        } else {
            format!(r#" table:{key}="{name}""#)
        }
    };
    let styles = r#"<style:style xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" style:name="Plain" style:family="table-cell"/><style:style xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" style:name="Twin" style:family="table-cell"/><style:style style:name="Bold" style:family="table-cell"><style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:font-weight="bold"/></style:style><style:style style:name="Italic" style:family="table-cell"><style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:font-style="italic"/></style:style>"#;
    for _ in 0..5 {
        let mut cols = String::new();
        let defaults = ["Bold", choose(), choose(), choose()];
        for col in defaults {
            write!(
                cols,
                "<table:table-column{}/>",
                attr("default-cell-style-name", col)
            )
            .unwrap();
        }
        let mut rows = String::new();
        let mut model = Vec::new();
        for (i, row) in ["", "Bold", choose(), choose()].into_iter().enumerate() {
            write!(
                rows,
                "<table:table-row{}>",
                attr("default-cell-style-name", row)
            )
            .unwrap();
            for (j, column) in defaults.into_iter().enumerate() {
                let cell = if j == 0 && i < 2 { "Plain" } else { choose() };
                write!(
                    rows,
                    r#"<table:table-cell{} office:value-type="float" office:value="5"/>"#,
                    attr("style-name", cell)
                )
                .unwrap();
                let effective = [cell, row, column]
                    .into_iter()
                    .find(|s| !s.is_empty())
                    .unwrap_or("");
                model.push((
                    format!("/S/{}{}", char::from(b'A' + j as u8), i + 1),
                    cell,
                    effective,
                ));
            }
            rows.push_str("</table:table-row>");
        }
        let seed = input(styles, "", &rows, "", "");
        let source = xml(&seed).replace(
            r#"<table:table-column table:number-columns-repeated="4"/>"#,
            &cols,
        );
        let indented = source.replace("><", ">\n  <");
        let spaced = indented.replace("=\"", " = \"");
        let check = |f: &super::File, restored: bool| {
            for (path, cell, effective) in &model {
                for (key, name) in [("font.bold", "Bold"), ("font.italic", "Italic")] {
                    let value = super::prop(f, path, key);
                    assert_eq!(
                        value.as_deref() == Some("true"),
                        *effective == name,
                        "{path} {key} {effective}"
                    );
                }
                if restored {
                    assert_eq!(
                        f.get(path.as_str()).must().view().style().must().as_deref(),
                        (!cell.is_empty()).then_some(*cell),
                        "{path}"
                    );
                }
            }
        };
        use litchi_ops::{BatchItem, Props};
        let add = |area: &'static str, value: &'static str| {
            let mut item = BatchItem::new("add");
            item.kind = Some("cellIs".into());
            item.parent = Some("/S".into());
            item.props = Some(
                Props::from_props(props! {
                    Key::wire("ref")=>area,Key::wire("value")=>value,
                    Key::wire("operator")=>"gt",Key::wire("fill")=>"#FF0000"
                })
                .must(),
            );
            item
        };
        let mut change = BatchItem::new("set");
        change.path = Some("/S/cf[1]".into());
        change.props = Some(Props::from_props(props! {Key::wire("ref")=>"D1:D4"}).must());
        let mut remove = BatchItem::new("remove");
        remove.path = Some("/S/cf[2]".into());
        let mut last = remove.clone();
        last.path = change.path.clone();
        let items = [
            add("A1:C4", "99"),
            add("A2:C4", "100"),
            change,
            remove,
            last,
        ];
        let mut expected = None;
        for spelling in [&source, &indented, &spaced] {
            let mut file = super::namespaces::raw_parts(spelling, &part(&seed, "styles.xml"));
            check(&file, true);
            let mut steps = Vec::new();
            for (i, item) in items.iter().enumerate() {
                let result = file.apply(item).must();
                assert!(result.value().warnings.is_empty());
                file = result.file().clone();
                check(&file, i + 1 == items.len());
                let mut content = xml(&file);
                let catalog = litchi_ods::advanced::sheet_features::read(&content, "S")
                    .unwrap()
                    .formats;
                if let Some(start) = content.find("<calcext:conditional-formats") {
                    let end = "</calcext:conditional-formats>";
                    let stop = content.find(end).unwrap() + end.len();
                    content.replace_range(start..stop, "");
                }
                let maps = litchi_ods::advanced::sheet_features::read(&content, "S")
                    .unwrap()
                    .formats;
                let styles = model
                    .iter()
                    .map(|(path, _, _)| {
                        file.get(path.as_str())
                            .must()
                            .view()
                            .style()
                            .must()
                            .map(|s| s.to_string())
                    })
                    .collect::<Vec<_>>();
                steps.push((catalog, maps, styles));
            }
            if let Some(reference) = &expected {
                assert_eq!(&steps, reference);
            } else {
                expected = Some(steps);
            }
        }
    }
}

#[test]
fn generated_cells_with_column_defaults_do_not_retain_obsolete_padding() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let style = r#"<style:style style:name="Bold" style:family="table-cell"><style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:font-weight="bold"/></style:style>"#;
    let seed = input(
        style,
        "",
        r#"<table:table-row><table:table-cell/></table:table-row>"#,
        "",
        "",
    );
    let file = with_parts(
        &xml(&seed).replace(
            r#"<table:table-column table:number-columns-repeated="4"/>"#,
            r#"<table:table-column table:default-cell-style-name="Bold"/>"#,
        ),
        &part(&seed, "styles.xml"),
    );
    let items=["A6:D8","D2:D3"].map(|area|{
        let mut item=BatchItem::new("add");
        item.kind=Some("cellIs".into());
        item.parent=Some("/S".into());
        item.props=Some(Props::from_props(props!{Key::wire("ref")=>area,Key::wire("value")=>"1",Key::wire("fill")=>"#112233"}).must());
        item
    });
    let first = file.apply(&items[0]).must();
    let seq = first.file().apply(&items[1]).must();
    let batch = file.batch(&items, BatchMode::Atomic).must();
    assert_eq!(xml(seq.file()), xml(batch.file()));
    let removed = seq
        .file()
        .remove("/S/cf[1]")
        .must()
        .remove("/S/cf[1]")
        .must();
    assert!(!xml(&removed).contains("cfpad"));
}

#[test]
fn moving_a_rule_restores_an_indented_style_after_attribute_reordering() {
    let rows = r#"<table:table-row><table:table-cell table:style-name="Orig" office:value-type="float" office:value="5"/></table:table-row>"#;
    let file = input(&mapped("Orig", ""), "", rows, "", "");
    let child = r##"<style:text-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:font-style="italic" fo:color="#123456"/>"##;
    let source = xml(&file).replace("</style:style>", &format!("\n  {child}\n</style:style>"));
    let file = super::namespaces::raw_parts(&source, &part(&file, "styles.xml"));
    let added = file
        .add("/S", comparison("A1:A2", "greaterThan", "99", "#FF0000"))
        .must()
        .file;
    let content = xml(&added).replacen(
        r##"fo:font-style="italic" fo:color="#123456""##,
        r##"fo:color="#123456" fo:font-style="italic""##,
        1,
    );
    let added = super::namespaces::raw_parts(&content, &part(&added, "styles.xml"));
    for restored in [
        added.remove("/S/cf[1]").must(),
        added
            .set("/S/cf[1]", props! {Key::wire("ref")=>"C1:C3"})
            .must(),
    ] {
        assert_eq!(
            restored
                .get("/S/A1")
                .must()
                .view()
                .style()
                .must()
                .as_deref(),
            Some("Orig")
        );
    }
}
