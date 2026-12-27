//! ODS cell maps and the sheet rules they represent.
use super::{File, Must, NewNode, part, prop, props, reopen, structure::input, workbook};
use litchi_ops::Key;

fn comparison(range: &str, op: &str, value: &str, fill: &str) -> NewNode<'static> {
    NewNode::wire("cf")
        .prop(Key::wire("type"), "cellIs")
        .prop(Key::wire("ref"), range.to_owned())
        .prop(Key::wire("operator"), op.to_owned())
        .prop(Key::wire("value"), value.to_owned())
        .prop(Key::wire("fill"), fill.to_owned())
}

fn xml(file: &File) -> String {
    part(file, "content.xml")
}

#[test]
fn cell_conditions_have_a_standard_map_and_a_calc_rule() {
    let added = workbook()
        .add(
            "/Sheet1",
            comparison("A1:A2", "greaterThan", "1", "#FFFF00"),
        )
        .must()
        .file;
    let content = xml(&added);
    assert_eq!(content.matches("<style:map ").count(), 1);
    assert!(content.contains(r#"style:condition="of:cell-content()&gt;1""#));
    assert!(content.contains(r#"calcext:value="&gt;1""#));
    assert_eq!(content.matches(r#"table:style-name="LitchiMap"#).count(), 2);
    assert_eq!(added.query("cf").must().count(), 1);
    let dump = added.dump().must();
    assert_eq!(dump.warnings().len(), 1);
    assert!(
        dump.warnings()[0]
            .message()
            .contains("conditional formatting on /sheet[1]")
    );
    let set = props! {Key::wire("value")=>"2",Key::wire("ref")=>"A2:A3"};
    let changed = added.set("/Sheet1/cf[1]", set.clone()).must();
    let content = xml(&changed);
    assert_eq!(content.matches("<style:map ").count(), 1);
    assert!(content.contains(r#"style:condition="of:cell-content()&gt;2""#));
    assert!(
        !content
            .split_once("</table:table-row>")
            .unwrap()
            .0
            .contains("table:style-name")
    );
    assert_eq!(
        changed.to_bytes().must(),
        changed.set("/Sheet1/cf[1]", set).must().to_bytes().must()
    );
    let removed = changed.remove("/Sheet1/cf[1]").must();
    assert!(!xml(&removed).contains("<style:map"));
    assert!(!xml(&removed).contains("LitchiMap"));
}

#[test]
fn map_only_styles_are_editable_rules_on_the_runs_using_them() {
    let styles = r#"<style:style style:name="ce7" style:family="table-cell"><style:map style:apply-style-name="Good" style:base-cell-address="$S.$A$1" style:condition="cell-content()&gt;22"/></style:style>"#;
    let rows = r#"<table:table-row table:number-rows-repeated="6"><table:table-cell table:style-name="ce7" table:number-columns-repeated="2"/></table:table-row>"#;
    let file = input(styles, "", rows, "", "");
    for eager in [false, true] {
        let file = reopen(&file, eager);
        assert_eq!(file.query("cf").must().count(), 1);
        assert_eq!(prop(&file, "/S/cf[1]", "ref").as_deref(), Some("A1:B6"));
        assert_eq!(prop(&file, "/S/cf[1]", "value").as_deref(), Some("22"));
        let changed = file
            .set("/S/cf[1]", props! {Key::wire("value")=>"43"})
            .must();
        let content = xml(&changed);
        assert!(!content.contains("&gt;22"));
        assert_eq!(content.matches("&gt;43").count(), 2);
        for original in [&file, &changed] {
            let removed = original.remove("/S/cf[1]").must();
            assert!(!xml(&removed).contains("<style:map"));
            assert_eq!(removed.query("cf").must().count(), 0);
        }
    }
}

fn position(i: usize) -> litchi_ops::Placement<'static> {
    litchi_ops::Placement::Position(litchi_core::Position::new(i))
}

#[test]
fn overlaps_duplicates_and_insertions_keep_priority_and_ordinary_styles() {
    let rows = r#"<table:table-row table:number-rows-repeated="6"><table:table-cell table:number-columns-repeated="5"/></table:table-row>"#;
    let file = input("", "", rows, "", "");
    let yellow = || comparison("B1:B6 D1:D6", "greaterThan", "31", "#FFFF00");
    let red = || comparison("B2:B5", "lessThan", "40", "#FF0000");
    let file = file
        .set("/S/D2", props! {Key::wire("font.bold")=>true})
        .must()
        .add("/S", yellow())
        .must()
        .file
        .add("/S", red())
        .must()
        .file;
    let content = xml(&file);
    let pair = content
        .split("<style:style ")
        .find(|s| s.matches("<style:map ").count() == 2)
        .unwrap();
    assert!(pair.find("&gt;31").unwrap() < pair.find("&lt;40").unwrap());
    assert_eq!(content.matches("<style:map ").count(), 4);
    assert_eq!(prop(&file, "/S/D2", "font.bold").as_deref(), Some("true"));
    let dup = file.add("/S", yellow()).must().file;
    let file = dup.remove("/S/cf[3]").must();
    assert_eq!(file.query("cf").must().count(), 2);
    assert_eq!(xml(&file).matches("<style:map ").count(), 4);
    let file = file
        .add("/S", NewNode::wire("row").at(position(2)))
        .must()
        .file;
    assert_eq!(prop(&file, "/S/cf[2]", "ref").as_deref(), Some("B2:B6"));
    let file = file
        .set("/S/cf[2]", props! {Key::wire("value")=>"43"})
        .must();
    let file = file
        .set("/S/B1:B7", props! {Key::wire("font.italic")=>true})
        .must();
    let file = file
        .set(
            "/S/B3",
            props! {Key::wire("FoNt.BoLd")=>true,Key::wire("value")=>999},
        )
        .must();
    assert_eq!(prop(&file, "/S/B3", "font.bold").as_deref(), Some("true"));
    assert_eq!(prop(&file, "/S/B3", "font.italic").as_deref(), Some("true"));
    let file = file.remove("/S/row[2]").must();
    assert_eq!(prop(&file, "/S/cf[2]", "ref").as_deref(), Some("B2:B5"));
    let removed = file.remove("/S/cf[2]").must().remove("/S/cf[1]").must();
    assert!(!xml(&removed).contains("style:map"));
    assert_eq!(
        prop(&removed, "/S/B2", "font.bold").as_deref(),
        Some("true")
    );
    assert_eq!(prop(&removed, "/S/D2", "font.bold"), None);
}

#[test]
fn whole_column_rules_use_a_single_repeated_tail() {
    let file = workbook()
        .add(
            "/Sheet1",
            comparison("B1:B1048576", "greaterThan", "1", "#FFFF00"),
        )
        .must()
        .file;
    let content = xml(&file);
    assert!(content.contains(r#"table:number-rows-repeated="1048573""#));
    let inserted = file
        .add("/Sheet1", NewNode::wire("row").at(position(1)))
        .must()
        .file;
    assert_eq!(
        prop(&inserted, "/Sheet1/cf[1]", "ref").as_deref(),
        Some("B1:B1048576")
    );
    assert_eq!(content.matches("<style:map ").count(), 1);
    assert!(content.len() < 5000);
    assert_eq!(file.query("cell").must().count(), 3);
}

#[test]
fn relative_formulas_shift_with_the_anchor_and_the_first_column_can_go() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("cf")
                .prop(Key::wire("type"), "formula")
                .prop(Key::wire("ref"), "B1:D3")
                .prop(Key::wire("formula"), "LOG10 (C1)>1")
                .prop(Key::wire("fill"), "#FFFF00"),
        )
        .must()
        .file;
    let file = file
        .add("/Sheet1", NewNode::wire("col").at(position(2)))
        .must()
        .file;
    let file = file.remove("/Sheet1/col[B]").must();
    let content = xml(&file);
    assert!(content.contains("LOG10 ([.D1])"), "{content}");
    assert_eq!(content.matches("LOG10 ([.D1])").count(), 2);
    assert_eq!(
        prop(&file, "/Sheet1/cf[1]", "ref").as_deref(),
        Some("B1:D3")
    );
}

#[test]
fn extension_only_rules_warn_once_and_stay_out_of_the_cell_map() {
    let mut add = litchi_ops::BatchItem::new("add");
    add.parent = Some("/Sheet1".into());
    add.kind = Some("cf".into());
    add.props = Some(
        litchi_ops::Props::from_props(
            props! { Key::wire("type")=>"dataBar", Key::wire("ref")=>"A1:A3"},
        )
        .must(),
    );
    let commit = workbook().apply(&add).must();
    assert_eq!(commit.value().warnings.len(), 1);
    assert!(commit.value().warnings[0].message().contains("Excel"));
    assert_eq!(
        prop(commit.file(), "/Sheet1/cf[1]", "type").as_deref(),
        Some("dataBar")
    );
    assert!(!xml(commit.file()).contains("style:map"));
    assert_eq!(commit.file().dump().must().warnings().len(), 1);

    add.props = Some(
        litchi_ops::Props::from_props(props! {
            Key::wire("type")=>"cellIs",Key::wire("value")=>"1",
            Key::wire("ref")=>"B1:F1048576",Key::wire("fill")=>"#FFFF00"
        })
        .must(),
    );
    let large = workbook().apply(&add).must();
    assert_eq!(large.value().warnings.len(), 1);
    assert_eq!(
        prop(large.file(), "/Sheet1/cf[1]", "ref").as_deref(),
        Some("B1:F1048576")
    );
    assert!(!xml(large.file()).contains("<style:map"));
}

#[test]
fn calc_display_names_survive_threshold_changes_and_fill_replacement() {
    let rows = r#"<table:table-row><table:table-cell table:style-name="ce1"/></table:table-row>"#;
    let styles = r#"<style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Default"><style:map style:condition="cell-content()&gt;22" style:apply-style-name="Litchi_5f_CF_5f_1" style:base-cell-address="S.A1"/></style:style>"#;
    let ext = r#"<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="S.A1:S.A1"><calcext:condition calcext:apply-style-name="Litchi_CF_1" calcext:value="&gt;22" calcext:base-cell-address="S.A1"/></calcext:conditional-format></calcext:conditional-formats>"#;
    let file = input(styles, "", rows, ext, "");
    let mut writer = litchi_odf_common::core::PackageWriter::new(Default::default());
    writer
        .set_mimetype("application/vnd.oasis.opendocument.spreadsheet")
        .unwrap();
    writer
        .add_file("content.xml", xml(&file).as_bytes())
        .unwrap();
    let common=part(&file,"styles.xml").replace("style:name=\"Good\" style:family=\"table-cell\"/>",r##"style:name="Litchi_5f_CF_5f_1" style:display-name="Litchi_CF_1" style:family="table-cell"><style:table-cell-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:background-color="#ffff00"/></style:style>"##);
    writer.add_file("styles.xml", common.as_bytes()).unwrap();
    let file = litchi_ops::open_bytes(writer.finish_to_bytes().unwrap()).must();
    assert_eq!(prop(&file, "/S/cf[1]", "fill").as_deref(), Some("#FFFF00"));
    let equal = file
        .set(
            "/S/cf[1]",
            props! {Key::wire("value")=>"22",Key::wire("fill")=>"#FFFF00"},
        )
        .must();
    assert_eq!(file.to_bytes().must(), equal.to_bytes().must());
    let next = file
        .set("/S/cf[1]", props! {Key::wire("value")=>"43"})
        .must();
    assert_eq!(part(&next, "styles.xml"), common);
    assert_eq!(xml(&next).matches("&gt;43").count(), 2);
    let red = next
        .set("/S/cf[1]", props! {Key::wire("fill")=>"#FF0000"})
        .must();
    assert_eq!(prop(&red, "/S/cf[1]", "fill").as_deref(), Some("#FF0000"));
    assert!(!xml(&red).contains("Litchi_5f_CF_5f_1"));
    assert!(!xml(&file.remove("/S/cf[1]").must()).contains("style:map"));
}

#[test]
fn a_calc_default_does_not_reactivate_a_removed_rule() {
    let styles = r#"<style:style style:name="ce1" style:family="table-cell"><style:map style:condition="cell-content()&gt;22" style:apply-style-name="Good" style:base-cell-address="S.A1"/></style:style>"#;
    let rules = r#"<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="S.A1:S.A6"><calcext:condition calcext:apply-style-name="Good" calcext:value="&gt;22" calcext:base-cell-address="S.A1"/></calcext:conditional-format></calcext:conditional-formats>"#;
    for cells in [
        r#"<table:table-row table:default-cell-style-name="ce1" table:number-rows-repeated="6"><table:table-cell/></table:table-row>"#,
        r#"<table:table-row table:number-rows-repeated="6"><table:table-cell table:style-name="ce1"/></table:table-row>"#,
    ] {
        let file = input(styles, "", cells, rules, "");
        let equal = file
            .set("/S/cf[1]", props! {Key::wire("value")=>"22"})
            .must();
        assert_eq!(file.to_bytes().must(), equal.to_bytes().must());
        let changed = file
            .set("/S/cf[1]", props! {Key::wire("value")=>"43"})
            .must();
        assert!(!xml(&changed).contains("&gt;22"));
        assert_eq!(xml(&changed).matches("&gt;43").count(), 2);
        let removed = file.remove("/S/cf[1]").must();
        assert!(!xml(&removed).contains("<style:map"));
        let stale = input(&styles.replace("&gt;22", "&gt;10"), "", cells, rules, "");
        let fixed = stale
            .set("/S/cf[1]", props! {Key::wire("value")=>"22"})
            .must();
        assert!(!xml(&fixed).contains("&gt;10"));
    }
}

#[test]
fn deleting_one_area_preserves_the_others_and_deleting_the_last_removes_the_rule() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("cf")
                .prop(Key::wire("type"), "cellIs")
                .prop(Key::wire("operator"), "greaterThan")
                .prop(Key::wire("value"), "1")
                .prop(Key::wire("ref"), "A1:A2 C1:C2"),
        )
        .must()
        .file;
    assert!(xml(&file).contains("<style:map "));
    let file = file.remove("/Sheet1/col[C]").must();
    assert_eq!(
        prop(&file, "/Sheet1/cf[1]", "ref").as_deref(),
        Some("A1:A2")
    );
    let file = file.remove("/Sheet1/col[A]").must();
    assert_eq!(file.query("cf").must().count(), 0);
    assert!(!xml(&file).contains("<style:map "));
}

#[test]
fn batch_uses_the_staged_threshold_and_restores_the_original_package() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let file = workbook()
        .add(
            "/Sheet1",
            comparison("A1:A3", "greaterThan", "1", "#FFFF00"),
        )
        .must()
        .file;
    let set = |value: &'static str, fill: &'static str, reversed| {
        let mut item = BatchItem::new("set");
        item.path = Some("/Sheet1/cf[1]".into());
        let props = if reversed {
            props! {Key::wire("fill")=>fill,Key::wire("value")=>value}
        } else {
            props! {Key::wire("value")=>value,Key::wire("fill")=>fill}
        };
        item.props = Some(Props::from_props(props).must());
        item
    };
    for reverse in [false, true] {
        let items = [set("2", "#FF0000", reverse), set("1", "#FF0000", !reverse)];
        let edit = file.batch(items, BatchMode::Atomic).must();
        let content = xml(edit.file());
        assert_eq!(content.matches("&gt;1").count(), 2);
        assert!(!content.contains("&gt;2"));
        assert_eq!(
            prop(edit.file(), "/Sheet1/cf[1]", "fill").as_deref(),
            Some("#FF0000")
        );
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .must()
                .to_bytes()
                .must(),
            file.to_bytes().must()
        );
    }
}

#[test]
fn blank_sheet_and_empty_catalog_own_their_first_rule() {
    for (file, sheet) in [
        (
            litchi_ops::create(litchi_core::FileFormat::Ods).must(),
            "/Sheet1",
        ),
        (
            input("", "", "", "<calcext:conditional-formats/>", ""),
            "/S",
        ),
    ] {
        let added = file
            .add(sheet, comparison("A1:A5", "greaterThan", "1", "#FF0000"))
            .must()
            .file;
        let reopened = reopen(&added, true);
        assert_eq!(reopened.query("cf").must().count(), 1);
        assert_eq!(
            prop(&reopened, &format!("{sheet}/cf[1]"), "ref").as_deref(),
            Some("A1:A5")
        );
        assert!(xml(&reopened).contains("<style:map "));
    }
}

const MAP: &str = r#"<style:map style:condition="of:cell-content()&gt;1" style:apply-style-name="Good" style:base-cell-address="S.A1"/>"#;
const EXT: &str = r#"<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="S.A1:S.A3"><calcext:condition calcext:apply-style-name="Good" calcext:value="&gt;1" calcext:base-cell-address="S.A1"/></calcext:conditional-format></calcext:conditional-formats>"#;

fn mapped(name: &str, maps: &str) -> String {
    format!(r#"<style:style style:name="{name}" style:family="table-cell">{maps}</style:style>"#)
}

#[test]
fn import_obeys_each_list_even_when_first_seen_in_reverse_order() {
    let other = MAP.replace("&gt;1", "&lt;10");
    let styles = mapped("a", &other) + &mapped("b", MAP) + &mapped("c", &format!("{MAP}{other}"));
    let row = r#"<table:table-row><table:table-cell table:style-name="a"/><table:table-cell table:style-name="b"/><table:table-cell table:style-name="c"/></table:table-row>"#;
    let file = input(&styles, "", row, "", "");
    assert_eq!(file.query("cf").must().count(), 2);
    assert_eq!(prop(&file, "/S/cf[1]", "ref").as_deref(), Some("B1:C1"));

    let both = styles + &mapped("d", &format!("{other}{MAP}"));
    let rows = row.replace(
        "</table:table-row>",
        r#"<table:table-cell table:style-name="d"/></table:table-row>"#,
    );
    let changed = input(&both, "", &rows, "", "")
        .set("/S/E1", props! {Key::wire("value")=>1})
        .must();
    let content = xml(&changed);
    assert!(content.contains(&format!("{MAP}{other}")));
    assert!(content.contains(&format!("{other}{MAP}")));
}

#[test]
fn empty_catalog_preserves_standalone_maps_during_edits() {
    let rows = r#"<table:table-row><table:table-cell table:style-name="a"/></table:table-row>"#;
    for container in [
        "<calcext:conditional-formats/>",
        "<calcext:conditional-formats></calcext:conditional-formats>",
    ] {
        let file = input(&mapped("a", MAP), "", rows, container, "");
        let changed = file
            .set("/S/cf[1]", props! {Key::wire("value")=>"5"})
            .must();
        assert_eq!(xml(&changed).matches("&gt;5").count(), 2);
        let ordinary = file
            .set("/S/A1", props! {Key::wire("font.bold")=>true})
            .must();
        assert_eq!(ordinary.query("cf").must().count(), 1);
        assert_eq!(xml(&ordinary).matches("&gt;1").count(), 2);
        assert_eq!(
            xml(&ordinary)
                .matches("<calcext:conditional-formats")
                .count(),
            1
        );
    }
}

#[test]
fn equal_set_compares_effective_maps_including_empty_runs() {
    let styles = mapped("a", MAP) + &mapped("b", MAP);
    let rows = r#"<table:table-row table:number-rows-repeated="3"><table:table-cell table:style-name="a"/><table:table-cell table:number-columns-repeated="2"/></table:table-row>"#;
    let equal = |f: &File| f.set("/S/cf[1]", props! {Key::wire("value")=>"1"}).must();
    let file = input(&styles, "", rows, EXT, "");
    assert_eq!(equal(&file).to_bytes().must(), file.to_bytes().must());
    for modified in [
        rows.replace(" table:style-name=\"a\"", ""),
        rows.replace(
            "table:number-columns",
            "table:style-name=\"a\" table:number-columns",
        ),
        String::new(),
    ] {
        let broken = input(&styles, "", &modified, EXT, "");
        let fixed = equal(&broken);
        let content = xml(&fixed);
        let maps_only = content.replace(EXT, "");
        let rules = litchi_ods::advanced::sheet_features::read(&maps_only, "S")
            .unwrap()
            .formats;
        assert_eq!(rules.len(), 1, "{content}");
        assert_eq!(rules[0].target_range_addresses, ["S.A1:S.A3"], "{content}");
        assert_eq!(equal(&fixed).to_bytes().must(), fixed.to_bytes().must());
    }
}

fn with_parts(content: &str, common: &str) -> File {
    let mut writer = litchi_odf_common::core::PackageWriter::new(Default::default());
    writer
        .set_mimetype("application/vnd.oasis.opendocument.spreadsheet")
        .unwrap();
    writer.add_file("content.xml", content.as_bytes()).unwrap();
    writer.add_file("styles.xml", common.as_bytes()).unwrap();
    litchi_ops::open_bytes(writer.finish_to_bytes().unwrap()).must()
}

#[test]
fn automatic_names_cannot_shadow_named_styles_or_display_names() {
    let file = input(
        &mapped("a", MAP),
        "",
        r#"<table:table-row><table:table-cell table:style-name="a"/><table:table-cell table:style-name="LitchiMap1"/></table:table-row>"#,
        "",
        "",
    );
    let styles = part(&file,"styles.xml").replace("</office:styles>",r#"<style:style style:name="LitchiMap1" style:display-name="LitchiMap2" style:family="table-cell"/></office:styles>"#);
    let file = with_parts(&xml(&file), &styles);
    let next = file
        .set("/S/cf[1]", props! {Key::wire("value")=>"4"})
        .must();
    assert!(xml(&next).contains("table:style-name=\"a\""));
    // Moving off the producer style requires a newly allocated name.
    let next = next.set("/S/cf[1]", props! {Key::wire("ref")=>"C1"}).must();
    assert!(xml(&next).contains("style:name=\"LitchiMap3\""));
    assert!(xml(&next).contains("table:style-name=\"LitchiMap1\""));
}

#[test]
fn native_edits_publish_every_sheet_and_release_deleted_maps() {
    use litchi_ods::{
        Builder, Cell, Row, Sheet,
        advanced::sheet_features::FormatStyle,
        model::conditional_format::{Condition, Format, Rule},
    };
    let mut book = Builder::new();
    for name in ["A", "B"] {
        let mut sheet = Sheet::new(name).unwrap();
        let mut row = Row::new();
        row.push_cell(Cell::empty()).unwrap();
        sheet.push_row(row).unwrap();
        book.add_sheet(sheet).unwrap();
    }
    let book = book.build().unwrap();
    let style = FormatStyle {
        background: Some("#ff0000".into()),
        ..Default::default()
    };
    let mut edit = book.edit().unwrap();
    for name in ["A", "B"] {
        let addr = format!("{name}.A1");
        let mut c = Condition::new(">1", "Default");
        c.base_cell_address = Some(addr.clone());
        let fmt = Format::new(vec![addr], vec![Rule::Condition(c)]).unwrap();
        edit.add_sheet_format(name, &fmt, &style).unwrap();
    }
    let commit = edit.commit().unwrap();
    assert_eq!(
        book.as_bytes(),
        commit
            .package()
            .apply(&commit.patch().inverse())
            .unwrap()
            .package()
            .as_bytes()
    );
    let file = litchi_ops::open_bytes(commit.package().as_bytes().to_vec()).must();
    assert_eq!(xml(&file).matches("<style:map ").count(), 2);
    let single = file.remove("/B").must();
    assert_eq!(xml(&single).matches("<style:map ").count(), 1);
    assert!(!xml(&single).contains("B.A1"));
}

#[test]
fn removed_maps_never_discard_authored_row_settings() {
    let file = workbook()
        .add(
            "/Sheet1",
            comparison("B1:B9", "greaterThan", "1", "#FF0000"),
        )
        .must()
        .file;
    let hidden = file
        .set("/Sheet1/row[5]", props! {Key::wire("hidden")=>true})
        .must();
    let removed = hidden.remove("/Sheet1/cf[1]").must();
    assert_eq!(
        prop(&removed, "/Sheet1/row[5]", "hidden").as_deref(),
        Some("true")
    );
    let rows = r#"<table:table-row xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" table:style-name="h" table:default-cell-style-name="Good"><table:table-cell/></table:table-row>"#;
    let source = input("", "", rows, "", "");
    let removed = source
        .add("/S", comparison("A1", "greaterThan", "1", "#FF0000"))
        .must()
        .file
        .remove("/S/cf[1]")
        .must();
    assert!(xml(&removed).contains(rows));
}

#[test]
fn projection_reclaims_distant_rows_and_full_width_tails() {
    let mut file = workbook()
        .add(
            "/Sheet1",
            comparison("A1:XFD1", "greaterThan", "1", "#FF0000"),
        )
        .must()
        .file;
    for book in [&file, &file.remove("/Sheet1/cf[1]").must()] {
        book.add("/Sheet1", NewNode::wire("col").at(position(0)))
            .must();
    }
    for i in 1..=8 {
        let area = format!("C{}:C{}", 50 * i, 50 * i + 1);
        file = file
            .set("/Sheet1/cf[1]", props! {Key::wire("ref")=>area})
            .must();
        assert!(xml(&file).matches("<table:table-row").count() <= 5);
    }
    let removed = file.remove("/Sheet1/cf[1]").must();
    assert_eq!(xml(&removed).matches("<table:table-row").count(), 3);
    assert!(!xml(&removed).contains("number-columns-repeated"));
}

#[test]
fn map_presence_is_independent_of_end_tag_and_column_run() {
    let file = input(
        &mapped("a", MAP),
        "",
        r#"<table:table-row><table:table-cell table:style-name="a" table:number-columns-repeated="3"/></table:table-row>"#,
        "",
        "",
    );
    let original = xml(&file);
    for content in [
        original.replace(MAP, &MAP.replace("/>","></style:map>")),
        original.replace(" table:style-name=\"a\"", "").replace(r#"<table:table-column table:number-columns-repeated="4"/>"#,r#"<table:table-column/><table:table-column table:default-cell-style-name="a"/><table:table-column/>"#),
    ] {
        let f=with_parts(&content,&part(&file,"styles.xml"));
        assert_eq!(f.query("cf").must().count(),1,"{content}");
        assert!(f.dump().must().warnings().iter().any(|w| w.message().contains("conditional formatting")),"{content}");
        let changed=f.set("/S/cf[1]",props!{Key::wire("value")=>"6"}).must();
        assert_eq!(xml(&changed).matches("&gt;6").count(),2);
        assert_eq!(changed.remove("/S/cf[1]").must().query("cf").must().count(),0);
    }
}

#[test]
fn cumulative_map_budget_leaves_room_for_ordinary_cells() {
    let mut file = workbook();
    for range in ["B1:D1048576", "B1:B1048576", "E1:E1048576"] {
        let mut item = litchi_ops::BatchItem::new("add");
        item.kind = Some("cellIs".into());
        item.parent = Some("/Sheet1".into());
        item.props=Some(litchi_ops::Props::from_props(props! {Key::wire("ReF")=>range, Key::wire("vALue")=>"6", Key::wire("fill")=>"#FF0000"}).must());
        let commit = file.apply(&item).must();
        assert_eq!(
            commit.value().warnings.len(),
            usize::from(range.starts_with('E'))
        );
        file = commit.file().clone();
    }
    let edited = file
        .set("/Sheet1/F1", props! {Key::wire("value")=>7})
        .must();
    assert_eq!(edited.query("cf").must().count(), 3);
    assert_eq!(prop(&edited, "/Sheet1/F1", "value").as_deref(), Some("7"));
}

#[test]
fn compatible_comparisons_share_one_projection_but_keep_item_paths() {
    use litchi_ops::{BatchItem, BatchMode, ItemResult, Props};
    let file = workbook();
    let mut items = Vec::new();
    for i in 1..=32 {
        let mut item = BatchItem::new("add");
        item.parent = Some("/Sheet1".into());
        item.kind = Some("cellIs".into());
        item.props=Some(Props::from_props(props!{Key::wire("ref")=>format!("A{i}"),Key::wire("value")=>i.to_string(),Key::wire("fill")=>"#ffee00"}).must());
        items.push(item);
    }
    let published = file.batch(&items, BatchMode::Atomic).must();
    assert_eq!(published.diagnostics().commits(), 1);
    assert_eq!(published.diagnostics().operations(), items.len());
    assert_eq!(published.file().query("cf").must().count(), items.len());
    assert_eq!(
        xml(published.file()).matches("<style:map ").count(),
        items.len()
    );
    for (i, result) in published.value().iter().enumerate() {
        let ItemResult::Applied(applied) = result else {
            panic!("comparison failed")
        };
        assert_eq!(
            applied.path.as_ref().unwrap().to_string(),
            format!("/sheet[1]/cf[{}]", i + 1)
        );
    }
    items[17].props = Some(
        Props::from_props(props! {Key::wire("ref")=>"bad-address",Key::wire("value")=>"3"}).must(),
    );
    assert_eq!(
        file.batch(&items, BatchMode::Atomic).err().unwrap().item(),
        Some(17)
    );
    let best = file.batch(&items, BatchMode::BestEffort).must();
    assert_eq!(best.file().query("cf").must().count(), 31);
    assert!(matches!(best.value()[17], ItemResult::Failed(_)));
    assert_eq!(
        best.patch()
            .inverse()
            .apply(best.file())
            .must()
            .to_bytes()
            .must(),
        file.to_bytes().must()
    );
}

#[test]
fn randomized_mixed_sheets_preserve_content_and_per_cell_priority() {
    use litchi_ods::advanced::sheet_features::{parse_address, read};
    use std::collections::BTreeMap;
    let assignments = |source: &str| {
        let mut cells = BTreeMap::<(u32, u32), Vec<_>>::new();
        for format in read(source, "Sheet1").unwrap().formats {
            for target in &format.target_range_addresses {
                let (_, (top, left, bottom, right)) = parse_address(target).unwrap();
                for row in top..=bottom {
                    for col in left..=right {
                        cells
                            .entry((row, col))
                            .or_default()
                            .extend(format.rules.clone());
                    }
                }
            }
        }
        cells
    };
    let mut state = 913_u32;
    let mut random = |n| {
        state = state.wrapping_mul(1664525).wrapping_add(1013904223);
        (state >> 8) % n
    };
    for _ in 0..4 {
        let mut file = super::picture_frames::repeated(
            2 + random(3),
            2 + random(3),
            r#"<office:annotation/><draw:rect draw:name="Stamp"/>"#,
        )
        .set("/Sheet1/F1:G1", props! {Key::wire("merge")=>true})
        .must()
        .set("/Sheet1/row[2]", props! {Key::wire("hidden")=>true})
        .must()
        .set("/Sheet1/A1", props! {Key::wire("font.bold")=>true})
        .must();
        let mut control = file.clone();
        for step in 0..14 {
            let count = file.query("cf").must().count();
            let start = 1 + random(4);
            let area = format!(
                "{}{}:{}{}",
                char::from(b'A' + random(4) as u8),
                start,
                char::from(b'E' + random(3) as u8),
                5 + random(4)
            );
            let index = 1 + random(count.max(1) as u32);
            let path = format!("/Sheet1/cf[{index}]");
            file = match random(5) {
                0 if count > 0 => file.remove(&path).must(),
                1 if count > 0 => file.set(&path, props! {Key::wire("ref")=>area}).must(),
                2 | 3 if step > 0 => {
                    let value = random(30);
                    let target = format!("/Sheet1/A{}", 1 + random(2));
                    let edit = |f: &File| {
                        f.set(&target,props!{Key::wire("value")=>i64::from(value), Key::wire("font.italic")=>value.is_multiple_of(2)}).must()
                    };
                    control = edit(&control);
                    edit(&file)
                },
                _ => {
                    file.add(
                        "/Sheet1",
                        comparison(&area, "greaterThan", &step.to_string(), "#FF0000"),
                    )
                    .must()
                    .file
                },
            };
            let mut source = xml(&file);
            let expected = assignments(&source);
            if let Some(start) = source.find("<calcext:conditional-formats") {
                let end = "</calcext:conditional-formats>";
                let stop = source.find(end).unwrap() + end.len();
                source.replace_range(start..stop, "");
            }
            assert_eq!(assignments(&source), expected);
            assert_eq!(file.query("picture").must().count(), 1);
            for tag in [
                "<office:annotation",
                "<draw:rect ",
                "<table:covered-table-cell",
            ] {
                assert_eq!(source.matches(tag).count(), 1, "{tag}");
            }
            assert_eq!(prop(&file, "/Sheet1/row[2]", "hidden"), Some("true".into()));
            for addr in ["/Sheet1/A1", "/Sheet1/A2", "/Sheet1/A3"] {
                for key in ["value", "font.bold", "font.italic"] {
                    assert_eq!(
                        prop(&file, addr, key),
                        prop(&control, addr, key),
                        "{addr} {key}"
                    );
                }
            }
        }
    }
}

#[test]
fn grouping_keeps_the_same_element_admission_as_one_command() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let mut item = BatchItem::new("add");
    item.kind = Some("formula".into());
    item.parent = Some("/Sheet1".into());
    item.props = Some(
        Props::from_props(
            props! {Key::wire("type")=>"cellIs",Key::wire("ref")=>"A1",Key::wire("value")=>"1"},
        )
        .must(),
    );
    let file = workbook();
    let single = file.apply(&item).err().unwrap();
    let pair = file
        .batch([item.clone(), item], BatchMode::Atomic)
        .err()
        .unwrap();
    assert_eq!(pair.code(), single.code());
    assert_eq!(pair.item(), Some(0));
}

#[test]
fn an_existing_calc_only_rule_does_not_warn_on_an_unrelated_edit() {
    use litchi_ops::{BatchItem, Props};
    let file = workbook()
        .add(
            "/Sheet1",
            comparison("A1:D1048576", "greaterThan", "1", "#FF0000"),
        )
        .must()
        .file;
    let mut item = BatchItem::new("set");
    item.path = Some("/Sheet1/E1".into());
    item.props = Some(Props::from_props(props! {Key::wire("value")=>6}).must());
    let changed = file.apply(&item).must();
    assert!(changed.value().warnings.is_empty());
    assert_eq!(
        prop(changed.file(), "/Sheet1/E1", "value").as_deref(),
        Some("6")
    );
}

#[test]
fn conditional_maps_split_runs_without_copying_objects() {
    let file = super::picture_frames::repeated(
        3,
        3,
        r#"<office:annotation/><draw:rect draw:name="Stamp"/><draw:frame draw:name="Sales"><draw:object xlink:href="./Sales"/></draw:frame>"#,
    );
    for target in ["A4", "D4", "D3:D5"] {
        let book = file
            .add(
                "/Sheet1",
                NewNode::wire("cf")
                    .prop(Key::wire("type"), "cellIs")
                    .prop(Key::wire("ref"), target)
                    .prop(Key::wire("value"), "1")
                    .prop(Key::wire("fill"), "#FF0000"),
            )
            .must()
            .file;
        assert_eq!(book.query("picture").must().count(), 1);
        let xml = part(&book, "content.xml");
        for tag in [
            "<draw:rect ",
            "<draw:object ",
            "<office:annotation",
            "<style:map ",
        ] {
            assert_eq!(xml.matches(tag).count(), 1, "{target} {tag}");
        }
    }
}

#[test]
fn merge_spans_consume_the_projection_budget() {
    let rows = r#"<table:table-row><table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="1048576"/></table:table-row>"#;
    let f = input("", "", rows, "", "");
    let result = f
        .add(
            "/S",
            comparison("C1:E1048576", "greaterThan", "3", "#ff0000"),
        )
        .must()
        .file;
    assert_eq!(result.query("cf").must().count(), 1);
    assert!(!xml(&result).contains("<style:map "));
}

#[path = "maps/projection.rs"]
mod projection;

#[path = "maps/namespaces.rs"]
mod namespaces;

#[path = "maps/warnings.rs"]
mod warnings;

#[path = "maps/spelling.rs"]
mod spelling;
