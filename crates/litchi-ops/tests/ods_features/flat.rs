//! The worksheet catalog and its edits on single-XML spreadsheets.
use super::{File, Must, prop, reopen};
use litchi_ops::{BatchItem, BatchMode, ItemResult, Key, NewNode, Props, props};

const CF: &str = "/Data/cf[1]";
const VALIDATION: &str = "/Data/dataValidation[1]";
const OTHER: &str = r#"<table:table table:name="Other">
 <table:table-row><table:table-cell table:content-validation-name="shared"/></table:table-row>
</table:table>"#;

fn book() -> File {
    let xml = format!(
        r##"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
 xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
 xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
 xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"
 xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"
 xmlns:ext="urn:producer" office:mimetype="application/vnd.oasis.opendocument.spreadsheet" office:version="1.3">
<office:styles><style:style style:name="Good" style:family="table-cell">
 <style:text-properties fo:color="#008000"/></style:style></office:styles>
<office:automatic-styles></office:automatic-styles>
<office:body><office:spreadsheet>
 <table:content-validations>
  <table:content-validation table:name="first" table:condition="of:cell-content-is-whole-number() and cell-content()&gt;1" table:base-cell-address="Data.A1" ext:keep="yes"/>
  <table:content-validation table:name="shared" table:condition="of:cell-content-is-whole-number() and cell-content()&gt;8"/>
 </table:content-validations>
 <table:table table:name="Data">
  <table:table-row table:number-rows-repeated="3">
   <table:table-cell table:content-validation-name="first" office:value-type="float" office:value="7"/>
   <table:table-cell table:content-validation-name="shared"/>
   <table:table-cell/>
  </table:table-row>
  <calcext:conditional-formats>
   <calcext:conditional-format calcext:target-range-address="Data.A1:Data.A3">
    <calcext:condition calcext:apply-style-name="Good" calcext:value="&gt;1" calcext:base-cell-address="Data.A1"/>
   </calcext:conditional-format>
   <calcext:conditional-format calcext:target-range-address="Data.B1:Data.B3">
    <calcext:condition calcext:apply-style-name="Good" calcext:value="&gt;8" calcext:base-cell-address="Data.B1"/>
   </calcext:conditional-format>
  </calcext:conditional-formats>
 </table:table>
 {OTHER}
</office:spreadsheet></office:body></office:document>"##
    );
    litchi_ops::open_bytes(xml.into_bytes()).must()
}

#[test]
fn wildcards_list_real_flat_formats_and_their_styles() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../test-data/odf/ods/conditional-formats.fods").to_vec(),
    )
    .must();
    for selector in ["*", "sheet > *", "cf"] {
        let paths: Vec<_> = file
            .query(selector)
            .must()
            .map(|node| node.must().path().to_string())
            .filter(|path| path.contains("/cf["))
            .collect();
        assert_eq!(
            paths,
            ["/sheet[1]/cf[1]", "/sheet[1]/cf[2]", "/sheet[1]/cf[3]"]
        );
    }
    assert_eq!(
        prop(&file, "/Grades/cf[1]", "font.color").as_deref(),
        Some("#008000")
    );
    let removed = file.remove("/Grades/cf[1]").must();
    assert_eq!(removed.query("cf").must().count(), 2);
    assert_eq!(prop(&removed, "/Grades/B2", "value").as_deref(), Some("7"));
}

fn set(path: &'static str, key: &'static str, value: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::new().with(Key::wire(key), value));
    item
}

#[test]
fn flat_rule_edits_follow_staged_values_and_undo_exactly() {
    let file = book();
    let original = file.to_bytes().must();
    for (path, key) in [(CF, "value"), (VALIDATION, "formula1")] {
        assert_eq!(prop(&file, path, key).as_deref(), Some("1"));
        let same = set(path, key, "1");
        assert_eq!(file.apply(&same).must().file().to_bytes().must(), original);
        let change = set(path, key, "5");
        let mut remove = BatchItem::new("remove");
        remove.path = Some(path.into());
        for item in [&change, &remove] {
            let commit = file.apply(item).must();
            let after = reopen(commit.file(), true);
            let expected = if item.props.is_some() { "5" } else { "8" };
            assert_eq!(prop(&after, path, key).as_deref(), Some(expected));
            let xml = String::from_utf8(after.to_bytes().must()).unwrap();
            assert!(xml.contains(OTHER));
            if path == CF || item.props.is_some() {
                assert!(xml.contains(r#"ext:keep="yes""#));
            }
            assert_eq!(prop(&after, "/Data/A3", "value").as_deref(), Some("7"));
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .must()
                    .to_bytes()
                    .must(),
                original
            );
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            for last in [&same, &remove] {
                let commit = file.batch([&change, last], mode).must();
                for result in commit.value() {
                    assert!(
                        matches!(result, ItemResult::Applied(ok) if ok.changed),
                        "{result:?}"
                    );
                }
                let expected = if last.props.is_some() { "1" } else { "8" };
                assert_eq!(prop(commit.file(), path, key).as_deref(), Some(expected));
                assert_eq!(
                    commit
                        .patch()
                        .inverse()
                        .apply(commit.file())
                        .must()
                        .to_bytes()
                        .must(),
                    original
                );
            }
        }
    }
}

#[test]
fn a_shared_validation_keeps_its_other_binding() {
    let file = book();
    let path = "/Data/dataValidation[2]";
    assert!(file.set(path, props! {Key::wire("formula1")=>"5"}).is_err());
    let removed = file.remove(path).must();
    assert_eq!(
        prop(&removed, "/Other/dataValidation[1]", "formula1").as_deref(),
        Some("8")
    );
    let added = removed
        .add(
            "/Data/C1:C3",
            NewNode::wire("dataValidation")
                .prop(Key::wire("type"), "whole")
                .prop(Key::wire("operator"), "greaterThan")
                .prop(Key::wire("formula1"), "4"),
        )
        .must();
    assert_eq!(prop(&added.file, path, "formula1").as_deref(), Some("4"));
    assert_eq!(prop(&added.file, path, "ref").as_deref(), Some("C1:C3"));
}

#[test]
fn a_validation_can_split_an_indented_repeated_row() {
    let file = book();
    let mut item = BatchItem::new("add");
    item.parent = Some("/Data/C2".into());
    item.kind = Some("dataValidation".into());
    item.props = Some(
        Props::new()
            .with(Key::wire("type"), "whole")
            .with(Key::wire("operator"), "greaterThan")
            .with(Key::wire("formula1"), "4"),
    );
    let added = file.apply(item).must();
    let path = "/Data/dataValidation[3]";
    assert_eq!(prop(added.file(), path, "ref").as_deref(), Some("C2"));
    for cell in ["/Data/A1", "/Data/A2", "/Data/A3"] {
        assert_eq!(prop(added.file(), cell, "value").as_deref(), Some("7"));
    }
    let moved = added
        .file()
        .set(path, props! {Key::wire("ref")=>"C3"})
        .must();
    assert_eq!(prop(&moved, path, "ref").as_deref(), Some("C3"));
    let removed = moved.remove(path).must();
    assert_eq!(prop(&removed, "/Data/A2", "value").as_deref(), Some("7"));
    let undone = added.patch().inverse().apply(added.file()).must();
    assert_eq!(undone.to_bytes().must(), file.to_bytes().must());
}

#[test]
fn removing_the_last_rule_keeps_the_rest_of_its_catalog() {
    let xml = String::from_utf8(book().to_bytes().must())
        .unwrap()
        .replace(
            "<table:content-validations>",
            r#"<table:content-validations ext:owner="Calc">"#,
        )
        .replace(
            "</calcext:conditional-formats>",
            "<ext:other/><!--keep--></calcext:conditional-formats>",
        );
    let mut file = litchi_ops::open_bytes(xml.into_bytes()).must();
    for path in [CF, CF, VALIDATION, VALIDATION, "/Other/dataValidation[1]"] {
        file = file.remove(path).must();
    }
    let saved = String::from_utf8(file.to_bytes().must()).unwrap();
    assert!(saved.contains(r#"ext:owner="Calc""#));
    assert!(saved.contains("<ext:other/><!--keep-->"));
    assert_eq!(file.query("cf").must().count(), 0);
    assert_eq!(file.query("dataValidation").must().count(), 0);
}

#[test]
fn a_validation_warning_follows_its_last_binding() {
    let file = book()
        .remove("/Data/dataValidation[1]")
        .must()
        .remove("/Data/dataValidation[1]")
        .must();
    let dump = file.dump().must();
    let warnings: Vec<_> = dump
        .warnings()
        .iter()
        .map(ToString::to_string)
        .filter(|msg| msg.contains("data validation"))
        .collect();
    assert_eq!(warnings.len(), 1);
    assert!(warnings[0].contains("/sheet[2]"));
}

#[test]
fn an_unrecognized_message_setting_survives_an_unrelated_edit() {
    let xml = String::from_utf8(book().to_bytes().must()).unwrap().replacen(
        r#"ext:keep="yes"/>"#,
        r#"ext:keep="yes"><table:help-message table:display="custom"/></table:content-validation>"#,
        1,
    );
    let file = litchi_ops::open_bytes(xml.as_bytes().to_vec()).must();
    let error = file.apply(set(VALIDATION, "prompt", "Pick")).unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("prompt"));
    assert_eq!(file.to_bytes().must(), xml.as_bytes());
    let updated = file.apply(set(VALIDATION, "formula1", "5")).must();
    assert!(
        String::from_utf8(updated.file().to_bytes().must())
            .unwrap()
            .contains(r#"<table:help-message table:display="custom"/>"#)
    );
}

#[test]
fn unsupported_rule_keys_do_not_hide_valid_changes() {
    use litchi_ops::batch::{Options, Unsupported};
    let xml = String::from_utf8(book().to_bytes().must()).unwrap()
        .replacen("ext:keep=\"yes\"/>",r#"ext:keep="yes"><table:help-message ext:keep="also" table:display="true"/></table:content-validation>"#,1)
        .replacen("calcext:value=", r#"ext:keep="rule" calcext:value="#,1);
    let file = litchi_ops::open_bytes(xml.into_bytes()).must();
    let error = file.apply(set(CF, "VaLue", "2")).unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("VaLue"));

    let options = Options::new().unsupported(Unsupported::Warn);
    for key in ["pRomPtTitle", "FoRmula2"] {
        let mut item = set(VALIDATION, key, "2");
        item.props
            .as_mut()
            .unwrap()
            .push(Key::wire("formula1"), "7");
        let single = file.apply_with(&item, &options).must();
        assert_eq!(single.value().warnings[0].property_wire(), Some(key));
        assert_eq!(
            prop(single.file(), VALIDATION, "formula1").as_deref(),
            Some("7")
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch_with([&item], &options.mode(mode)).must();
            assert_eq!(
                commit.file().to_bytes().must(),
                single.file().to_bytes().must()
            );
            let saved = String::from_utf8(commit.file().to_bytes().must()).unwrap();
            assert!(saved.contains(r#"ext:keep="also""#));
        }
    }
}

#[test]
fn reconciling_a_missing_map_leaves_a_stale_neighbor_alone() {
    let stale = r#"<style:style style:name="stale" style:family="table-cell"><style:map style:condition="of:cell-content()&gt;9" style:apply-style-name="Good" style:base-cell-address="Data.B1"/></style:style>"#;
    let other_cell = r#"<table:table-cell table:style-name="stale" table:content-validation-name="shared"><draw:rect xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" draw:name="keep"/></table:table-cell>"#;
    let xml = String::from_utf8(book().to_bytes().must())
        .unwrap()
        // Repair only the middle of the repeated row. The drawing belongs
        // to the first occurrence of the neighboring cell.
        .replace("Data.A1:Data.A3", "Data.A2")
        .replace(
            r#"calcext:base-cell-address="Data.A1""#,
            r#"calcext:base-cell-address="Data.A2""#,
        )
        .replace(
            "</office:automatic-styles>",
            &format!("{stale}</office:automatic-styles>"),
        )
        .replacen(
            r#"<table:table-cell table:content-validation-name="shared"/>"#,
            other_cell,
            1,
        );
    let file = litchi_ops::open_bytes(xml.into_bytes()).must();
    let equal = set(CF, "value", "1");
    let changed = file.apply(&equal).must();
    let saved = String::from_utf8(changed.file().to_bytes().must()).unwrap();
    assert!(saved.contains(stale) && saved.contains(other_cell));
    assert_eq!(saved.matches("<draw:rect").count(), 1);
    assert_eq!(
        prop(changed.file(), "/Data/shape[1]", "y").as_deref(),
        Some("0")
    );
    assert!(saved.contains("cell-content()&gt;1"));
    assert_eq!(
        changed.file().apply(&equal).must().file().to_bytes().must(),
        saved.as_bytes()
    );
}
