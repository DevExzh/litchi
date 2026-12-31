//! A condition resolves sheet-local names at its base cell.
use super::{File, Must, part, prop};
use litchi_ops::{BatchItem, BatchMode, Code, Key, Props, props};

const NS: &str = concat!(
    r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
    r#"xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "#,
    r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" "#,
    r#"xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" "#,
    r#"xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" office:version="1.3""#
);
const NAME: &str = r#"<table:named-expressions><table:named-range table:name="Choices" table:cell-range-address="$Data.$A$1:.$A$5"/></table:named-expressions>"#;
const RULE: &str = r#"<table:content-validations><table:content-validation table:name="dropdown" table:condition="of:cell-content-is-in-list(Choices)" table:base-cell-address="Data.B1"/></table:content-validations>"#;

fn book(flat: bool, validation: &str, local: bool) -> File {
    let map = |style: &str, sheet: &str| {
        format!(
            r#"<style:style style:name="{style}" style:family="table-cell"><style:map style:condition="is-true-formula(Choices&gt;3)" style:apply-style-name="Good" style:base-cell-address="{sheet}.A1"/></style:style>"#
        )
    };
    let common = format!(
        r#"<office:styles><style:style style:name="Good" style:family="table-cell"/>{}{}</office:styles>"#,
        map("red", "Data"),
        map("green", "Other")
    );
    let automatic = map("automatic", "Data");
    let here = if local { NAME } else { "" };
    let content = format!(
        r#"<office:automatic-styles>{automatic}</office:automatic-styles><office:body><office:spreadsheet>{validation}<table:table table:name="Data"><table:table-row><table:table-cell/><table:table-cell table:content-validation-name="dropdown"/></table:table-row>{here}<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="Data.B1:Data.B6"><calcext:condition calcext:apply-style-name="Good" calcext:value="formula-is(Choices&gt;3)"/></calcext:conditional-format></calcext:conditional-formats></table:table><table:table table:name="Other"><table:table-row/></table:table>{NAME}</office:spreadsheet></office:body>"#
    );
    let mime = "application/vnd.oasis.opendocument.spreadsheet";
    if flat {
        return litchi_ops::open_bytes(format!(r#"<office:document {NS} office:mimetype="{mime}">{common}{content}</office:document>"#).into_bytes()).must();
    }
    let mut writer = litchi_odf_common::core::PackageWriter::new(Default::default());
    writer.set_mimetype(mime).unwrap();
    for (name, xml) in [("content", content), ("styles", common)] {
        writer
            .add_file(
                &format!("{name}.xml"),
                format!("<office:document-{name} {NS}>{xml}</office:document-{name}>").as_bytes(),
            )
            .unwrap();
    }
    litchi_ops::open_bytes(writer.finish_to_bytes().unwrap()).must()
}

fn xml(file: &File, flat: bool) -> String {
    if flat {
        String::from_utf8(file.to_bytes().must()).unwrap()
    } else {
        part(file, "content.xml") + &part(file, "styles.xml")
    }
}

#[test]
fn renamed_rules_follow_the_base_and_target_in_both_batch_modes() {
    for flat in [false, true] {
        for local in [false, true] {
            let file = book(flat, RULE, local);
            let original = file.to_bytes().must();
            let mut set = BatchItem::new("set");
            set.path = Some("/namedrange[1]".into());
            set.props = Some(Props::new().with(Key::wire("name"), "Options"));
            let check = |after: &File| {
                let out = xml(after, flat);
                assert!(out.contains("cell-content-is-in-list(Options)"), "{out}");
                assert!(out.contains("formula-is(Options&gt;3)"), "{out}");
                assert_eq!(
                    out.matches("is-true-formula(Options&gt;3)").count(),
                    if local { 2 } else { 3 },
                    "{out}"
                );
                assert_eq!(
                    out.matches("is-true-formula(Choices&gt;3)").count(),
                    usize::from(local)
                );
            };
            check(
                &file
                    .set("/namedrange[1]", props! {Key::wire("name")=>"Options"})
                    .must(),
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let edit = file.batch([set.clone()], mode).must();
                check(edit.file());
                let mut back = set.clone();
                back.props = Some(Props::new().with(Key::wire("name"), "Choices"));
                let restored = file.batch([set.clone(), back], mode).must();
                let text = xml(restored.file(), flat);
                assert!(!text.contains("Options"));
                assert!(text.contains("cell-content-is-in-list(Choices)"));
                assert_eq!(text.matches("is-true-formula(Choices&gt;3)").count(), 3);
                assert_eq!(
                    edit.patch()
                        .inverse()
                        .apply(edit.file())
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
fn renamed_rules_refuse_unknown_owners_by_name() {
    for flat in [false, true] {
        let file = book(flat, &RULE.replace("Data.B1", "Missing.B1"), true);
        let before = file.to_bytes().must();
        let err = file
            .set("/namedrange[1]", props! {Key::wire("NaMe")=>"Options"})
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("NaMe"));
        assert!(err.message().contains("dropdown"), "{err}");
        assert_eq!(before, file.to_bytes().must());
    }
}

#[test]
fn renamed_rules_follow_scope_changes_and_skip_strings_and_functions() {
    let rule = RULE.replace(
        "cell-content-is-in-list(Choices)",
        r#"cell-content-is-in-list(IF(Choices (1);&quot;Choices&quot;;Choices))"#,
    );
    let file = book(false, &rule, false);
    let moved = file
        .set("/namedrange[Choices]", props! {Key::wire("scope")=>"Other"})
        .must();
    assert_eq!(
        prop(&moved, "/namedrange[Choices]", "scope").as_deref(),
        Some("Other")
    );
    assert!(xml(&moved, false).contains("IF(Choices (1);&quot;Choices&quot;;$Other.Choices)"));
}

#[test]
fn renamed_rules_warning_keeps_the_other_edit() {
    use litchi_ops::batch::{Options, Unsupported};
    let options = Options::new().unsupported(Unsupported::Warn);
    let original = xml(&book(true, RULE, true), true);
    for (file, label) in [
        (
            book(false, &RULE.replace("Data.B1", "Missing.B1"), true),
            "dropdown",
        ),
        (
            litchi_ops::open_bytes(original.replacen("Data.A1", "Missing.A1", 1).into_bytes())
                .must(),
            "red",
        ),
        (
            litchi_ops::open_bytes(
                original
                    .replace("formula-is(Choices&gt;3)", "formula-is(Choices&gt;3")
                    .into_bytes(),
            )
            .must(),
            "Good",
        ),
    ] {
        for (key, value) in [("NaMe", "Options"), ("ScOpE", "Other")] {
            for props in [
                props! {Key::wire(key)=>value,Key::wire("ref")=>"Data!$F$1"},
                props! {Key::wire("ref")=>"Data!$F$1",Key::wire(key)=>value},
            ] {
                let mut item = BatchItem::new("set");
                item.path = Some("/namedrange[1]".into());
                item.props = Some(Props::from_props(props).must());
                let single = file.apply_with(&item, &options).must();
                let warning = &single.value().warnings[0];
                assert_eq!(warning.property_wire(), Some(key));
                assert!(warning.message().contains(label), "{warning}");
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let batch = file.batch_with([&item], &options.mode(mode)).must();
                    assert_eq!(
                        prop(batch.file(), "/namedrange[1]", "ref").as_deref(),
                        Some("$Data.$F$1")
                    );
                    assert_eq!(
                        batch.file().to_bytes().must(),
                        single.file().to_bytes().must()
                    );
                }
            }
        }
    }
}

#[test]
fn renamed_rules_preserve_predicates_and_unrelated_names() {
    let rule = RULE.replace("Choices)", "Choices+ChoicesMore+$$Choices)");
    let file = book(true, &rule, false);
    let source = xml(&file, true).replace("Choices", "cell");
    let file = litchi_ops::open_bytes(source.into_bytes()).must();
    let file = file
        .set("/namedrange[1]", props! {Key::wire("name")=>"Options"})
        .must();
    assert!(xml(&file, true).contains("cell-content-is-in-list(Options+cellMore+$$Options)"));
}
