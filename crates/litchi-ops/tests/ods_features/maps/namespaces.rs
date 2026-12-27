//! Conditional map ownership when producer namespace declarations differ.
use super::{EXT, Key, MAP, Must, input, mapped, part, props, with_parts, xml};
use litchi_ops::{BatchItem, Props};

const TABLE: &str = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const CALC: &str = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";
const ROWS: &str = r#"<table:table-row table:number-rows-repeated="3"><table:table-cell table:style-name="a"/></table:table-row>"#;

#[test]
fn locally_bound_catalog_owns_all_promoted_siblings() {
    let pair = mapped("a", &format!("{MAP}{}", MAP.replace("&gt;1", "&lt;8")));
    for prefix in ["cx", "calcext"] {
        for close in ["/>", &format!("></{prefix}:conditional-formats>")] {
            let catalog =
                format!(r#"<{prefix}:conditional-formats xmlns:{prefix}="{CALC}"{close}"#);
            let file = input(&pair, "", ROWS, &catalog, "");
            let source = xml(&file).replace(&format!(r#" xmlns:calcext="{CALC}""#), "");
            let source = source.replace(&format!("<{prefix}:conditional-formats{close}"), &catalog);
            let file = with_parts(&source, &part(&file, "styles.xml"));
            let changed = file
                .set("/S/B2", props! {Key::wire("font.bold")=>true})
                .must();
            let content = xml(&changed);
            let expected = if prefix == "cx" { 0 } else { 2 };
            assert_eq!(
                content.matches("<calcext:conditional-format ").count(),
                expected
            );
            assert_eq!(changed.query("cf").must().count(), expected);
            if prefix == "calcext" {
                assert_eq!(content.matches("xmlns:calcext=").count(), 1);
            }
        }
    }
}

#[test]
fn namespace_fallback_keeps_the_producer_grid_and_warns_on_rules() {
    let file = input(&mapped("a", MAP), "", ROWS, EXT, "");
    let source = xml(&file);
    let common = part(&file, "styles.xml");
    let mut set = BatchItem::new("set");
    set.path = Some("/S/cf[1]".into());
    set.props = Some(Props::from_props(props! {Key::wire("value")=>"9"}).must());
    for (xml_text,styles) in [
        (source.replace(" table:name=\"S\"", &format!(r#" xmlns:t="{TABLE}" t:name="S""#)),common.clone()),
        (source.replace(" table:style-name=", &format!(r#" xmlns:z="{TABLE}" z:style-name="#)),common.clone()),
        (source.replace(" table:style-name=", &format!(r#" xmlns:table="urn:other" xmlns:t="{TABLE}" t:style-name="#)),common.clone()),
        (source.replace(" style:name=",r#" xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0" s:name="#),common.clone()),
        (source.clone(),common.replace("<office:styles>",r#"<office:styles xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">"#)),
        (source.clone(),common.replace("<office:styles>",r#"<office:styles xmlns:text="urn:other">"#)),
    ] {
        let file=with_parts(&xml_text,&styles);
        let commit=file.apply(&set).must();
        assert_eq!(commit.value().warnings.len(),1,"{xml_text}");
        assert!(commit.value().warnings[0].message().contains("Excel"));
        let changed=xml(commit.file());
        assert!(changed.contains(MAP),"{changed}");
        assert!(changed.contains("calcext:value=\"&gt;9\""));
    }
}

#[test]
fn an_aliased_condition_or_shared_sheet_disables_mapping_for_the_workbook() {
    let file = input(&mapped("a", MAP), "", ROWS, EXT, "");
    let source = xml(&file);
    let foreign = ROWS.replace(
        " table:style-name=",
        &format!(r#" xmlns:z="{TABLE}" z:style-name="#),
    );
    for original in [
        source.replace(" calcext:value=", &format!(r#" xmlns:c="{CALC}" c:value="#)),
        source.replace(
            " calcext:target-range-address=",
            &format!(r#" xmlns:c="{CALC}" c:target-range-address="#),
        ),
        source.replace("<table:table-row/>", &foreign),
    ] {
        let file = with_parts(&original, &part(&file, "styles.xml"));
        let changed = file
            .set("/S/B2", props! {Key::wire("font.bold")=>true})
            .must();
        assert!(xml(&changed).contains(MAP));
        if original.contains("z:style-name") {
            for removed in [file.remove("/S/cf[1]").must(), file.remove("/S").must()] {
                let content = xml(&removed);
                assert!(
                    content.contains(r#"style:condition="of:cell-content()&gt;1""#),
                    "{content}"
                );
                assert!(content.contains("z:style-name=\"a\""));
            }
        }
    }
}

#[test]
fn fallback_additions_keep_the_normal_per_rule_declarations() {
    let file = input("", "", "", "", "");
    let source=xml(&file)
        .replace(&format!(r#" xmlns:calcext="{CALC}""#),"")
        .replacen("</table:table>",&format!(r#"<calcext:conditional-formats xmlns:calcext="{CALC}"></calcext:conditional-formats></table:table>"#),1);
    let styles = part(&file, "styles.xml")
        .replace("<office:styles>", r#"<office:styles xmlns:fo="urn:other">"#);
    let file = with_parts(&source, &styles);
    let mut item = BatchItem::new("add");
    item.parent = Some("/S".into());
    item.kind = Some("cellIs".into());
    item.props =
        Some(Props::from_props(props! {Key::wire("ref")=>"A1",Key::wire("value")=>"1"}).must());
    let result = file
        .batch([item.clone(), item], litchi_ops::BatchMode::Atomic)
        .must();
    let content = xml(result.file());
    assert_eq!(
        content
            .matches("<calcext:conditional-format xmlns:calcext=")
            .count(),
        2
    );
    assert!(!content.contains("<style:map"));
}

#[test]
fn fallback_does_not_expand_or_replace_a_foreign_catalog() {
    let catalog = format!(r#"<cx:conditional-formats xmlns:cx="{CALC}"/>"#);
    let file = input("", "", "", &catalog, "");
    let mut add = BatchItem::new("add");
    add.kind = Some("cellIs".into());
    add.parent = Some("/S".into());
    add.props =
        Some(Props::from_props(props! {Key::wire("ref")=>"A1",Key::wire("value")=>"1"}).must());
    let result = file.apply(&add).must();
    assert_eq!(result.value().warnings.len(), 1);
    let content = xml(result.file());
    assert!(content.contains(&catalog));
    assert!(!content.contains("<style:map"));
}

#[test]
fn promotion_uses_the_root_binding_not_the_preamble() {
    let pair = mapped("a", &format!("{MAP}{}", MAP.replace("&gt;1", "&lt;5")));
    let source = input(&pair, "", ROWS, "", "");
    let xml_text = xml(&source).replace(&format!(r#" xmlns:calcext="{CALC}""#), "");
    for header in [
        r#"<!-- xmlns:calcext="something" -->"#,
        &format!(r#"<!-- xmlns:calcext="{CALC}" -->"#),
        r#"<?producer xmlns:calcext="something"?>"#,
    ] {
        let file = raw_parts(&format!("{header}{xml_text}"), &part(&source, "styles.xml"));
        let next = file
            .set("/S/B2", props! {Key::wire("font.bold")=>true})
            .must();
        assert!(xml(&next).contains(&format!(
            r#"<calcext:conditional-formats xmlns:calcext="{CALC}""#
        )));
        assert_eq!(next.query("cf").must().count(), 2);
    }
}

// Hand-written producer XML can contain a preamble and whitespace that
// the compact authoring API deliberately doesn't generate.
pub(super) fn raw_parts(content: &str, styles: &str) -> super::File {
    use std::io::Write as _;
    let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    let source = input("", "", "", "", "");
    for (name, text) in [
        ("mimetype", "application/vnd.oasis.opendocument.spreadsheet"),
        ("content.xml", content),
        ("styles.xml", styles),
        (
            "META-INF/manifest.xml",
            &part(&source, "META-INF/manifest.xml"),
        ),
    ] {
        writer
            .start_file(
                name,
                zip::write::SimpleFileOptions::default()
                    .compression_method(zip::CompressionMethod::Stored),
            )
            .unwrap();
        writer.write_all(text.as_bytes()).unwrap();
    }
    litchi_ops::open_bytes(writer.finish().unwrap().into_inner()).must()
}

#[test]
fn conventional_formula_declarations_with_spaces_are_not_duplicated() {
    let source = input(&mapped("a", MAP), "", ROWS, EXT, "");
    let decl = r#"xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2""#;
    let content = xml(&source).replace(&format!(" {decl}"), "");
    for separator in [" =", "= ", " = ", "\n= "] {
        let spaced = decl.replace('=', separator);
        for owner in ["<style:style ", "<office:document-content "] {
            let xml_text = content.replacen(owner, &format!("{owner}{spaced} "), 1);
            let file = raw_parts(&xml_text, &part(&source, "styles.xml"));
            let next = file
                .set("/S/cf[1]", props! {Key::wire("value")=>"10"})
                .must();
            let text = xml(&next);
            assert_eq!(
                text.matches("urn:oasis:names:tc:opendocument:xmlns:of:1.2")
                    .count(),
                1,
                "{text}"
            );
            assert_eq!(text.matches("&gt;10").count(), 2);
            assert_eq!(next.query("cf").must().count(), 1);
        }
    }
}

#[test]
fn fallback_compares_named_styles_with_the_original_spelling() {
    let file = input(&mapped("a", MAP), "", ROWS, EXT, "");
    let source = xml(&file)
        .replace(
            "<office:spreadsheet>",
            &format!(r#"<office:spreadsheet xmlns:t="{TABLE}">"#),
        )
        .replace("Good", "Litchi_CF_1");
    for (name, want) in [
        (r#"style:name="Litchi_CF_1""#, "Litchi_CF_1"),
        (
            r#"style:name="Encoded" style:display-name="Litchi_CF_1""#,
            "Default",
        ),
    ] {
        let style = format!(
            r##"<style:style {name} xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" style:family="table-cell"><style:table-cell-properties fo:background-color="#FF0000"/></style:style>"##
        );
        let styles = part(&file, "styles.xml").replace(
            r#"<style:style style:name="Good" style:family="table-cell"/>"#,
            &style,
        );
        let content = if want == "Default" {
            source.replace(
                r#"style:apply-style-name="Litchi_CF_1""#,
                r#"style:apply-style-name="Encoded""#,
            )
        } else {
            source.clone()
        };
        let file = with_parts(&content, &styles);
        let changed = file
            .set("/S/cf[1]", props! {Key::wire("value")=>"9"})
            .must();
        assert!(xml(&changed).contains(&format!(r#"calcext:apply-style-name="{want}""#)));
        assert_eq!(part(&changed, "styles.xml"), styles);
        let equal_fill = file
            .set("/S/cf[1]", props! {Key::wire("fill")=>"#FF0000"})
            .must();
        assert_ne!(part(&equal_fill, "styles.xml"), styles);
    }
}

#[test]
fn a_noncompact_property_child_cannot_block_a_threshold_edit() {
    let style = mapped(
        "a",
        &format!(
            r#"<style:text-properties xmlns:fo = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:font-weight="bold"/>{MAP}"#
        ),
    );
    let file = input(&mapped("a", MAP), "", ROWS, EXT, "");
    let source = xml(&file).replace(&mapped("a", MAP), &style);
    let file = raw_parts(&source, &part(&file, "styles.xml"));
    let mut set = BatchItem::new("set");
    set.path = Some("/S/cf[1]".into());
    set.props = Some(Props::from_props(props! {Key::wire("value")=>"10"}).must());
    let next = file.apply(&set).must();
    let content = xml(next.file());
    assert!(content.contains("calcext:value=\"&gt;10\""));
    assert_eq!(next.file().query("cf").must().count(), 1);
    assert!(content.contains("fo:font-weight=\"bold\""));
    if content.contains(MAP) {
        assert_eq!(next.value().warnings.len(), 1);
    }
}

fn with_mapped_child(child: &str, catalog: &str) -> super::File {
    let file = input(&mapped("a", MAP), "", ROWS, catalog, "");
    raw_parts(
        &xml(&file).replace(MAP, &format!("{child}{MAP}")),
        &part(&file, "styles.xml"),
    )
}

#[test]
fn removing_the_last_rule_clears_spaced_mapped_properties() {
    use litchi_ops::{BatchMode, ItemResult};
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/S/cf[1]".into());
    for (tag, key, value) in [
        ("text", "font-weight", "bold"),
        ("table-cell", "background-color", "#00cc00"),
    ] {
        let child = format!(
            r#"<style:{tag}-properties xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" fo:{key} = "{value}"/>"#
        );
        for catalog in ["", EXT] {
            let file = with_mapped_child(&child, catalog);
            let check = |f: &super::File| {
                let text = xml(f);
                assert!(!text.contains("<style:map"), "{text}");
                assert!(text.contains(&format!(r#"fo:{key}="{value}""#)));
                assert_eq!(super::reopen(f, true).query("cf").must().count(), 0);
            };
            let result = file.apply(&remove).must();
            assert!(result.value().changed && result.value().warnings.is_empty());
            check(result.file());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let mut set = BatchItem::new("set");
                set.path = Some("/S/B2".into());
                set.props = Some(Props::from_props(props! {Key::wire("value")=>"51"}).must());
                let mut after = set.clone();
                after.path = Some("/S/C2".into());
                let result = file.batch([set, remove.clone(), after], mode).must();
                assert!(
                    matches!(&result.value()[1], ItemResult::Applied(done) if done.changed && done.warnings.is_empty())
                );
                check(result.file());
            }
        }
    }
}

#[test]
fn a_stale_map_cannot_survive_a_successful_rule_edit() {
    // Unknown children are kept verbatim. The compact writer cannot
    // copy this child, so no part of a conflicting edit can be published.
    for catalog in ["", EXT] {
        let file = with_mapped_child(r#"<style:opaque style:value = "keep"/>"#, catalog);
        let original = file.to_bytes().must();
        assert!(file.remove("/S/cf[1]").is_err());
        assert!(
            file.set("/S/cf[1]", props! {Key::wire("value")=>"9"})
                .is_err()
        );
        assert!(
            file.add("/S", super::comparison("A1", "greaterThan", "7", "#FF0000"))
                .is_err()
        );
        use litchi_ops::{BatchMode, ItemResult};
        let mut remove = BatchItem::new("remove");
        remove.path = Some("/S/cf[1]".into());
        let mut set = BatchItem::new("set");
        set.path = Some("/S/B1".into());
        set.props = Some(Props::from_props(props! {Key::wire("value")=>"11"}).must());
        let items = [set, remove];
        let err = file.batch(&items, BatchMode::Atomic).err().unwrap();
        assert_eq!(err.item(), Some(1));
        assert!(err.message().contains("S.A1"), "{}", err.message());
        let best = file.batch(&items, BatchMode::BestEffort).must();
        assert!(matches!(&best.value()[1], ItemResult::Failed(e) if e.item() == Some(1)));
        assert_eq!(best.file().query("cf").must().count(), 1);
        assert_eq!(file.to_bytes().must(), original);
    }
}
