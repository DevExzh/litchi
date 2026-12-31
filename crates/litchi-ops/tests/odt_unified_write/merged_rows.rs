//! Structural edits to rows of merged Writer tables.
use super::{CELL, ROW, TABLE, flat_table, flat_xml, open, prop, reopen, text};
use litchi_ops::{BatchItem, BatchMode, NewNode, Placement};

const SECOND: &str = "/body/tbl[1]/tr[2]";
const COLUMNS: &str = r#"<table:table-column table:number-columns-repeated="3"/>"#;
const TOP: &str = r#"<table:table-row><table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="3" xml:id="original"><text:p>anchor</text:p><table:table table:name="Nested"><table:table-column/><table:table-row><table:table-cell><text:p>nested</text:p></table:table-cell></table:table-row></table:table></table:table-cell><table:covered-table-cell/><table:table-cell><text:p>top</text:p></table:table-cell></table:table-row>"#;
const BELOW: &str = r#"<table:table-row><table:covered-table-cell table:number-columns-repeated="2"/><table:table-cell><text:p>below</text:p></table:table-cell></table:table-row>"#;

#[test]
fn removing_a_merge_origin_keeps_its_content_once_and_shrinks_both_axes_correctly() {
    let src = flat_table(
        "",
        COLUMNS,
        &format!("<table:table-header-rows>{TOP}</table:table-header-rows>{BELOW}{BELOW}"),
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let mut remove = BatchItem::new("remove");
        remove.path = Some(ROW.into());
        let result = src.batch([remove], mode).unwrap();
        let saved = reopen(result.file());
        assert_eq!(prop(&saved, CELL, "rowspan").as_deref(), Some("2"));
        assert_eq!(prop(&saved, CELL, "colspan").as_deref(), Some("2"));
        assert_eq!(prop(&saved, ROW, "header").as_deref(), Some("false"));
        let xml = flat_xml(&saved);
        assert_eq!(xml.matches("original").count(), 1);
        assert_eq!(xml.matches("anchor").count(), 1);
        assert!(xml.contains("nested") && !xml.contains(">top<"));
        assert!(xml.contains(BELOW));
        assert!(!xml.contains("table-header-rows"));
        let restored = result.patch().inverse().apply(result.file()).unwrap();
        assert_eq!(restored.to_bytes().unwrap(), src.to_bytes().unwrap());
    }
}

#[test]
fn delete_repeated_continuations_and_insert_inside_a_merge() {
    let repeated = BELOW.replacen(
        "<table:table-row>",
        r#"<table:table-row table:number-rows-repeated="2">"#,
        1,
    );
    let src = flat_table("", COLUMNS, &format!("{TOP}{repeated}"));
    let added = src
        .add(
            TABLE,
            NewNode::wire("row").at(Placement::before(SECOND).unwrap()),
        )
        .unwrap();
    let saved = reopen(&added.file);
    assert_eq!(prop(&saved, CELL, "rowspan").as_deref(), Some("4"));
    for (col, covered) in [(1, "true"), (2, "true"), (3, "false")] {
        assert_eq!(
            prop(&saved, &format!("{SECOND}/tc[{col}]"), "covered").as_deref(),
            Some(covered)
        );
    }
    let back = reopen(&saved.remove(SECOND).unwrap());
    assert_eq!(prop(&back, CELL, "rowspan").as_deref(), Some("3"));
    let shortened = reopen(&back.remove(SECOND).unwrap());
    assert!(!flat_xml(&shortened).contains("number-rows-spanned"));
    assert_eq!(prop(&shortened, CELL, "colspan").as_deref(), Some("2"));
}

#[test]
fn remove_horizontal_merge_in_existing_package() {
    use super::list_regressions::part;

    let src = open("odt/table-cell-column-span.odt");
    let saved = reopen(&src.remove(ROW).unwrap());
    assert_eq!(prop(&saved, TABLE, "rows").as_deref(), Some("4"));
    assert_eq!(text(&saved, CELL), text(&src, &format!("{SECOND}/tc[1]")));
    for name in ["META-INF/manifest.xml", "styles.xml"] {
        assert_eq!(part(&src, name), part(&saved, name));
    }
}

#[test]
fn hidden_content_cannot_be_overwritten_by_promotion() {
    let hidden = BELOW.replace(
        r#"repeated="2"/>"#,
        r#"repeated="2"><text:p>hidden</text:p></table:covered-table-cell>"#,
    );
    let src = flat_table("", COLUMNS, &format!("{TOP}{hidden}{BELOW}"));
    assert!(src.remove(ROW).is_err());
    assert!(flat_xml(&src).contains("hidden"));
}

#[test]
fn two_origins_share_one_repeated_placeholder() {
    let merged =
        r#"<table:table-cell table:number-rows-spanned="3"><text:p>A</text:p></table:table-cell>"#;
    let origin = format!(
        r#"<table:table-row><table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="3"><text:p>A</text:p></table:table-cell><table:covered-table-cell/>{}</table:table-row>"#,
        merged.replace(">A<", ">B<")
    );
    let tail = r#"<table:table-row><table:covered-table-cell table:number-columns-repeated="3"/></table:table-row>"#;
    let repeated = tail.replacen(
        "<table:table-row>",
        r#"<table:table-row table:number-rows-repeated="2">"#,
        1,
    );
    let src = flat_table("", COLUMNS, &format!("{origin}{repeated}"));
    let saved = reopen(&src.remove(ROW).unwrap());
    assert_eq!(text(&saved, CELL), "A");
    assert_eq!(text(&saved, "/body/tbl[1]/tr[1]/tc[3]"), "B");
    assert_eq!(prop(&saved, TABLE, "rows").as_deref(), Some("2"));
    assert_eq!(flat_xml(&saved).matches("number-rows-spanned").count(), 2);
    assert!(flat_xml(&saved).contains(tail));
}

#[test]
fn removing_the_last_plain_header_keeps_the_body_merge() {
    let header = r#"<table:table-header-rows><table:table-row><table:table-cell table:number-columns-repeated="3"/></table:table-row></table:table-header-rows>"#;
    let src = flat_table("", COLUMNS, &format!("{header}{TOP}{BELOW}{BELOW}"));
    let saved = reopen(&src.remove(ROW).unwrap());
    assert_eq!(prop(&saved, ROW, "header").as_deref(), Some("false"));
    let xml = flat_xml(&saved);
    assert!(!xml.contains("table-header-rows"));
    assert!(xml.contains(TOP));
}

#[test]
fn remove_a_group_of_rows_against_the_original_grid() {
    let src = flat_table(
        "",
        COLUMNS,
        &format!("<table:table-header-rows>{TOP}{BELOW}</table:table-header-rows>{BELOW}"),
    );
    let saved = reopen(&src.remove("/body/tbl[1]/tr[header=true]").unwrap());
    assert_eq!(prop(&saved, TABLE, "rows").as_deref(), Some("1"));
    let xml = flat_xml(&saved);
    assert!(xml.contains("anchor"));
    assert!(!xml.contains("number-rows-spanned"));
}

#[test]
fn replay_after_inserting_beside_repeated_covered_cells() {
    let src = flat_table("", COLUMNS, &format!("{TOP}{BELOW}{BELOW}"));
    let added = src
        .add(
            TABLE,
            NewNode::wire("row").at(Placement::before(SECOND).unwrap()),
        )
        .unwrap();
    let dump = added.file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.to_string().contains("merged cells"))
            .count(),
        1
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let blank = litchi_ops::create(super::FileFormat::Odt).unwrap();
        let replay = blank.batch(dump.items(), mode).unwrap();
        assert_eq!(prop(replay.file(), TABLE, "rows").as_deref(), Some("4"));
        assert_eq!(text(replay.file(), CELL), "anchor\nnested");
        assert_eq!(
            text(replay.file(), &format!("{CELL}/tbl[1]/tr[1]/tc[1]")),
            "nested"
        );
        assert_eq!(text(replay.file(), "/body/tbl[1]/tr[4]/tc[3]"), "below");
    }
}

#[test]
fn horizontal_merges_move_intact_and_inserted_rows_split_a_vertical_merge() {
    let existing = open("odt/table-cell-column-span.odt");
    let saved = reopen(
        &existing
            .move_to(ROW, Placement::after(SECOND).unwrap())
            .unwrap(),
    );
    assert_eq!(
        prop(&saved, &format!("{SECOND}/tc[1]"), "colspan").as_deref(),
        Some("3")
    );

    let plain = r#"<table:table-row><table:table-cell table:number-columns-repeated="3"/></table:table-row>"#;
    let src = flat_table("", COLUMNS, &format!("{TOP}{BELOW}{BELOW}{plain}"));
    let last = "/body/tbl[1]/tr[4]";
    for place in [
        Placement::before(SECOND).unwrap(),
        Placement::after(ROW).unwrap(),
    ] {
        let moved = reopen(&src.move_to(last, place).unwrap());
        assert_eq!(prop(&moved, CELL, "rowspan"), None);
        assert_eq!(
            prop(&moved, "/body/tbl[1]/tr[3]/tc[1]", "rowspan").as_deref(),
            Some("2")
        );
        assert_eq!(flat_xml(&moved).matches("anchor").count(), 1);
    }
    assert!(src.move_to(last, Placement::before(ROW).unwrap()).is_ok());
}

#[test]
fn promotion_cannot_rebind_a_producer_extension() {
    let top = TOP
        .replace(
            "<table:table-row>",
            r#"<table:table-row xmlns:ext="urn:a">"#,
        )
        .replace("anchor", "<ext:tag/>anchor");
    let below = BELOW.replace(
        "<table:table-row>",
        r#"<table:table-row xmlns:ext="urn:b">"#,
    );
    let src = flat_table("", COLUMNS, &format!("{top}{below}{BELOW}"));
    assert!(src.remove(ROW).is_err());
    assert!(flat_xml(&src).contains("<ext:tag/>anchor"));
}

#[test]
fn first_row_promotion_keeps_the_space_between_runs_and_all_other_cells() {
    let top = TOP.replace(
        "anchor",
        "<text:span>A</text:span> <text:span>B</text:span>",
    );
    let below = BELOW.replace(
        "repeated=\"2\"/>",
        "repeated=\"2\"><text:p text:style-name=\"Default\"/></table:covered-table-cell>",
    );
    let src = flat_table(
        r#"<style:style style:name="Default" style:family="paragraph"/>"#,
        COLUMNS,
        &format!("{top}{below}{BELOW}"),
    );
    let file = reopen(&src.remove(ROW).unwrap());
    assert!(text(&file, CELL).starts_with("A B"));
    assert_eq!(prop(&file, CELL, "colspan").as_deref(), Some("2"));
    assert_eq!(text(&file, &format!("{ROW}/tc[3]")), "below");
    assert!(flat_xml(&file).contains("<text:span>A</text:span> <text:span>B</text:span>"));
}
