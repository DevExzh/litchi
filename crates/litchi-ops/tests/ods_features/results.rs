//! Cached OpenFormula results travel with the same splices as their references.

use super::{File, Must, NewNode, part, prop, structure::packed};
use litchi_ops::{BatchItem, BatchMode, Placement};

fn cell(formula: &str, n: u32) -> String {
    let f = if formula.is_empty() {
        String::new()
    } else {
        format!(r#" table:formula="of:={formula}""#)
    };
    format!(
        r#"<table:table-cell{f} office:value-type="float" office:value="{n}" calcext:value-type="float"><text:p>{n}</text:p></table:table-cell>"#
    )
}

fn sheet(refs: &str, names: &str) -> File {
    let rows = (1..=6)
        .map(|i| {
            format!(
                "<table:table-row>{}{}{}{}</table:table-row>",
                cell("", i),
                cell("", 10 * i),
                cell("ROW()", i),
                cell("COLUMN()", 4)
            )
        })
        .collect::<String>();
    packed(&format!(r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" office:version="1.3"><office:body><office:spreadsheet><table:table table:name="Data"><table:table-column table:number-columns-repeated="4"/>{rows}</table:table><table:table table:name="Refs">{refs}</table:table>{names}</office:spreadsheet></office:body></office:document-content>"#)).must()
}

fn pos(i: usize) -> Placement<'static> {
    Placement::Position(litchi_core::Position::new(i))
}

fn cache(file: &File, path: &str) -> Option<String> {
    prop(file, path, "cachedValue")
}

#[test]
fn lookups_and_dimensions_clear_while_direct_sums_keep_their_display() {
    let stable = cell("SUM([Data.A1:.A6])", 21).replace(">21<", ">21.00<");
    let refs = format!(
        "<table:table-row>{}{}{}{}{stable}</table:table-row>",
        cell("MATCH(4;[Data.A1:.A6];0)", 4),
        cell("INDEX([Data.A1:.A6];4)", 4),
        cell("ROWS([Data.A1:.A6])", 6),
        cell("COUNTBLANK([Data.A1:.A6])", 0)
    );
    let file = sheet(&refs, "");
    let changed = file
        .add("/Data", NewNode::wire("row").at(pos(2)))
        .must()
        .file;
    for path in ["/Refs/A1", "/Refs/B1", "/Refs/C1", "/Refs/D1", "/Data/C4"] {
        assert_eq!(cache(&changed, path), None, "{path}");
    }
    let xml = part(&changed, "content.xml");
    assert!(xml.contains(&stable.replace("A6", "A7")));
    assert!(xml.contains(&cell("COLUMN()", 4)));
    assert!(xml.contains(r#"table:formula="of:=MATCH(4;[Data.A1:.A7];0)""#));
    let cut = file.remove("/Data/row[3]").must();
    assert_eq!(cache(&cut, "/Refs/A1"), None);
    assert_eq!(cache(&cut, "/Refs/B1"), None);
    assert_eq!(cache(&cut, "/Refs/E1"), None);
    let moved = file.move_to("/Data/row[1]", pos(4)).must();
    assert_eq!(cache(&moved, "/Refs/A1"), None);
}

#[test]
fn indirect_reads_names_intersections_and_chains_lose_both_caches() {
    let names = r#"<table:named-expressions><table:named-expression table:name="NOff" table:base-cell-address="$Data.$A$1" table:expression="of:=OFFSET([$Data.$B$1];4;0)"/><table:named-range table:name="Values" table:base-cell-address="$Data.$A$1" table:cell-range-address="$Data.$A$2:.$A$6"/></table:named-expressions>"#;
    let refs = format!(
        "<table:table-row>{}{}{}{}</table:table-row><table:table-row>{}{}{}{}</table:table-row>",
        cell("[.B1]+1", 51),
        cell("SUM(NOff)", 50),
        cell("INDIRECT(&quot;Data.B5&quot;)", 50),
        cell("SUM([.A1:.C1])", 151),
        cell("[Data.A2:.A6]*1", 2),
        cell("ABS(Values)", 2),
        cell("ROW([Data.A2])", 2),
        cell("SUM(Values)", 20)
    );
    let file = sheet(&refs, names);
    let changed = file
        .add("/Data", NewNode::wire("row").at(pos(1)))
        .must()
        .file;
    for path in [
        "/Refs/A1", "/Refs/B1", "/Refs/C1", "/Refs/D1", "/Refs/A2", "/Refs/B2",
    ] {
        assert_eq!(cache(&changed, path), None, "{path}");
    }
    let xml = part(&changed, "content.xml");
    assert!(!xml.contains("151"));
    assert!(xml.contains(&cell("SUM(Values)", 20)));
    assert_eq!(cache(&changed, "/Refs/C2"), None);
}

#[test]
fn column_changes_matrix_followers_and_repeated_cells() {
    let matrix=cell("TRANSPOSE([Data.A1:.D1])",1).replace(" table:formula",r#" table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="4" table:formula"#);
    let repeats = cell("COLUMNS([$Data.$A$1:.$D$1])", 4).replace(
        " table:formula",
        r#" table:number-columns-repeated="3" table:formula"#,
    );
    let refs = format!(
        r#"<table:table-row>{matrix}{}</table:table-row><table:table-row>{}</table:table-row><table:table-row>{}</table:table-row><table:table-row>{}</table:table-row><table:table-row table:number-rows-repeated="3">{repeats}</table:table-row>"#,
        cell("[.A2]+1", 11),
        cell("", 10),
        cell("", 1),
        cell("", 4)
    );
    let file = sheet(&refs, "");
    let changed = file
        .add("/Data", NewNode::wire("col").at(pos(1)))
        .must()
        .file;
    let xml = part(&changed, "content.xml");
    let refs = xml.split("table:name=\"Refs\"").nth(1).unwrap();
    assert!(!refs.contains(">10<") && !refs.contains(">11<"), "{refs}");
    assert!(refs.contains("number-rows-repeated=\"3\""));
    assert_eq!(cache(&changed, "/Refs/C7"), None);
    assert_eq!(cache(&changed, "/Data/E1"), None);
    assert_eq!(cache(&file.remove("/Data/col[C]").must(), "/Data/C1"), None);
}

#[test]
fn ordered_inserts_match_single_edits_and_undo_exactly() {
    let file = sheet(
        &format!(
            "<table:table-row>{}{}</table:table-row>",
            cell("INDEX([Data.A1:.A6];4;1)", 4),
            cell("[.A1]+1", 5)
        ),
        "",
    );
    let add = |i| {
        let mut item = BatchItem::new("add");
        item.parent = Some("/Data".into());
        item.kind = Some("row".into());
        item.index = Some(i);
        item
    };
    // The first insert makes INDEX select text, the second selects a blank.
    let original = part(&file, "content.xml").replacen(
        &cell("", 3),
        r#"<table:table-cell office:value-type="string"><text:p>text</text:p></table:table-cell>"#,
        1,
    );
    let file = packed(&original).must();
    let items = [1, 3].map(add);
    let mut single = file.clone();
    for item in items.clone() {
        single = single.apply(item).must().file().clone();
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let group = file.batch(items.clone(), mode).must();
        assert_eq!(
            part(group.file(), "content.xml"),
            part(&single, "content.xml")
        );
        assert_eq!(cache(group.file(), "/Refs/A1"), None);
        assert_eq!(
            group
                .patch()
                .inverse()
                .apply(group.file())
                .must()
                .to_bytes()
                .must(),
            file.to_bytes().must()
        );
    }
}

#[test]
fn a_changed_result_on_an_interior_sheet_reaches_a_three_dimensional_sum() {
    let other = format!("<table:table-row>{}</table:table-row>", cell("", 5));
    let refs = format!(
        "{other}</table:table><table:table table:name=\"Mid\"><table:table-row>{}</table:table-row></table:table><table:table table:name=\"More\">{other}<table:table-row>{}{}</table:table-row>",
        cell("INDEX([Data.A1:.A6];4;1)", 4),
        cell("SUM([Refs.A1:More.A1])", 14),
        cell("[.A2]+1", 15)
    );
    let file = sheet(&refs, "");
    let changed = file
        .add("/Data", NewNode::wire("row").at(pos(2)))
        .must()
        .file;
    assert_eq!(cache(&changed, "/Mid/A1"), None);
    assert_eq!(cache(&changed, "/More/A2"), None);
    assert_eq!(cache(&changed, "/More/B2"), None);
}

#[test]
fn a_relative_name_and_a_repeated_lookup_cannot_share_an_assumed_value() {
    let names = r#"<table:named-expressions><table:named-expression table:name="Prior" table:base-cell-address="$Data.$A$2" table:expression="of:=[$Data.A1]"/></table:named-expressions>"#;
    let repeated = cell("INDEX([Data.A1:.A6];4;1)", 4).replace(
        " table:formula",
        r#" table:number-columns-repeated="2" table:formula"#,
    );
    let refs = format!(
        "<table:table-row>{repeated}</table:table-row><table:table-row table:number-rows-repeated=\"3\"/><table:table-row>{}</table:table-row>",
        cell("Prior+1", 5)
    );
    let file = sheet(&refs, names);
    let changed = file
        .add("/Data", NewNode::wire("row").at(pos(2)))
        .must()
        .file;
    for path in ["/Refs/A1", "/Refs/B1", "/Refs/A5"] {
        assert_eq!(cache(&changed, path), None, "{path}");
    }
}

#[test]
fn compound_calls_never_publish_a_partial_result() {
    let refs = format!(
        "<table:table-row>{}{}{}</table:table-row>",
        cell("ROWS([Data.A1:.A5])*COLUMNS([Data.A1:.C1])", 15),
        cell("ROWS([Data.A1:.A9])/ROWS([Data.B1:.B3])", 3),
        cell("[.A1]+1", 16)
    );
    let file = sheet(&refs, "");
    let changed = file
        .add("/Data", NewNode::wire("row").at(pos(1)))
        .must()
        .file;
    for path in ["/Refs/A1", "/Refs/B1", "/Refs/C1"] {
        assert_eq!(cache(&changed, path), None, "{path}");
    }
    let xml = part(&changed, "content.xml");
    let refs = xml.split("table:name=\"Refs\"").nth(1).unwrap();
    assert!(
        !refs.contains("office:value") && !refs.contains("<text:p>"),
        "{refs}"
    );
}

#[test]
fn formatted_results_lose_both_representations_and_retain_styles() {
    let decimal = cell("INDEX([Data.A1:.A6];4)", 4)
        .replace(">4<", ">4.00<")
        .replace(
            " table:formula",
            r#" table:style-name="decimals" table:formula"#,
        );
    let units = cell("MATCH(1;[$Data.$A$1:.$A$6];0)", 1)
        .replace(">1<", ">001 pcs<")
        .replace(
            " table:formula",
            r#" table:style-name="units" table:formula"#,
        );
    let still = cell("ROW()", 1).replace(" office:value=", "   office:value=");
    let file = sheet(
        &format!("<table:table-row>{decimal}{units}{still}</table:table-row>"),
        "",
    );
    let changed = file
        .add("/Data", NewNode::wire("row").at(pos(2)))
        .must()
        .file;
    for path in ["/Refs/A1", "/Refs/B1"] {
        assert_eq!(cache(&changed, path), None, "{path}");
    }
    let xml = part(&changed, "content.xml");
    for style in ["decimals", "units"] {
        assert!(xml.contains(&format!(r#"table:style-name="{style}""#)));
    }
    assert!(!xml.contains("001 pcs") && !xml.contains("4.00"));
    assert!(xml.contains(&still));
    let moved = file
        .add("/Refs", NewNode::wire("row").at(pos(0)))
        .must()
        .file;
    assert_eq!(cache(&moved, "/Refs/C2"), None);
}

#[test]
fn reading_an_updated_formula_is_different_from_reading_its_value() {
    let shown = r#"<table:table-cell table:formula="of:=FORMULA([.A1])" office:value-type="string" office:string-value="=Data.A4"><text:p>=Data.A4</text:p></table:table-cell>"#;
    let refs = format!(
        "<table:table-row>{}{shown}{}{}</table:table-row>",
        cell("[Data.A4]", 4),
        cell("LEN([.B1])", 8),
        cell("[.A1]+1", 5)
    );
    let file = sheet(&refs, "");
    let changed = file
        .add("/Data", NewNode::wire("row").at(pos(2)))
        .must()
        .file;
    assert_eq!(cache(&changed, "/Refs/A1").as_deref(), Some("4"));
    assert_eq!(cache(&changed, "/Refs/B1"), None);
    assert_eq!(cache(&changed, "/Refs/C1"), None);
    assert_eq!(cache(&changed, "/Refs/D1").as_deref(), Some("5"));
    assert!(!part(&changed, "content.xml").contains("=Data.A4"));
}

#[test]
fn only_direct_arguments_ignore_implicit_intersection() {
    let names = r#"<table:named-expressions><table:named-range table:name="NR" table:base-cell-address="$Data.$A$1" table:cell-range-address="$Data.$B$2:.$B$6"/></table:named-expressions>"#;
    let forms = [
        ("SUM([Data.$B$2:.$B$6]*1)", 40),
        ("MAX(1;[Data.B2:.B6]+0)", 40),
        ("AND([Data.B2:.B6]&gt;35)", 1),
        ("SUM(NR+1)", 41),
        ("PRODUCT(-[Data.B2:.B6])*(-1)", 40),
        ("SUMSQ(2*[Data.B2:.B6])", 6400),
        ("MEDIAN([Data.B2:.B6]%)*100", 40),
        ("COLUMNS([Data.B2:.B6]+1)", 0),
        ("[.A4]+1", 41),
    ];
    let cells = forms.map(|(f, n)| cell(f, n)).concat();
    let direct = cell("SUM([Data.B2:.B6])", 200);
    let refs = format!(
        r#"<table:table-row table:number-rows-repeated="3"/><table:table-row>{cells}{direct}</table:table-row>"#
    );
    let file = sheet(&refs, names);
    for (sheet, row) in [("/Data", 4), ("/Refs", 5)] {
        let changed = file.add(sheet, NewNode::wire("row").at(pos(0))).must().file;
        for col in 'A'..='I' {
            assert_eq!(
                cache(&changed, &format!("/Refs/{col}{row}")),
                None,
                "{sheet} {col}"
            );
        }
        assert_eq!(
            cache(&changed, &format!("/Refs/J{row}")).as_deref(),
            Some("200")
        );
    }
}

#[test]
fn conditional_aggregates_can_read_beyond_their_last_argument() {
    let names = r#"<table:named-expressions><table:named-expression table:name="Totals" table:base-cell-address="$Data.$A$1" table:expression="of:=SUMIF([$Refs.$A$2:.$A$7];&quot;&gt;3&quot;;[$Data.$A$1])"/></table:named-expressions>"#;
    let mut refs = format!(
        "<table:table-row>{}{}{}{}{}</table:table-row>",
        cell("SUMIF([.A2:.A7];&quot;&gt;3&quot;;[Data.A1])", 15),
        cell("AVERAGEIF([.A2:.A7];&quot;&gt;3&quot;;[Data.B1:.B2])", 50),
        cell("SUMIF([.A2:.D2];&quot;&gt;1&quot;;[Data.A1])", 15),
        cell("Totals+1", 16),
        cell("[.A1]+1", 16)
    );
    refs.push_str(&format!(
        "<table:table-row>{}{}{}{}</table:table-row>",
        cell("", 1),
        cell("", 2),
        cell("", 3),
        cell("", 4)
    ));
    for i in 2..=6 {
        refs.push_str(&format!(
            "<table:table-row>{}</table:table-row>",
            cell("", i)
        ));
    }
    let file = sheet(&refs, names);
    for kind in ["row", "col"] {
        let changed = file
            .add("/Data", NewNode::wire(kind).at(pos(1)))
            .must()
            .file;
        for col in 'A'..='E' {
            assert_eq!(
                cache(&changed, &format!("/Refs/{col}1")),
                None,
                "{kind} {col}"
            );
        }
    }
}

#[test]
fn dynamic_readers_notice_a_name_that_grows_beyond_the_stored_data() {
    let names = r#"<table:named-expressions><table:named-range table:name="LongArea" table:base-cell-address="$Data.$A$1" table:cell-range-address="$Data.$A$1:.$A$40"/></table:named-expressions>"#;
    let refs = format!(
        "<table:table-row>{}{}</table:table-row>",
        cell("ROWS(INDIRECT(&quot;LongArea&quot;))", 40),
        cell("[.A1]+1", 41)
    );
    let changed = sheet(&refs, names)
        .add("/Data", NewNode::wire("row").at(pos(19)))
        .must()
        .file;
    assert!(part(&changed, "content.xml").contains("$A$41"));
    assert_eq!(cache(&changed, "/Refs/A1"), None);
    assert_eq!(cache(&changed, "/Refs/B1"), None);
}

#[test]
fn lookup_reads_beyond_a_short_result_vector_and_invalidates_its_dependents() {
    let mut refs = format!(
        "<table:table-row>{}{}{}{}{}</table:table-row>",
        cell("LOOKUP(6;[.A2:.A7];[Data.B1:.B2])", 60),
        cell("[.A1]+1", 61),
        cell("LOOKUP(2;[.A2:.A3];[Data.B1:.B2])", 20),
        cell("LOOKUP(5;[.A2:.A7])", 5),
        cell("SUM(LOOKUP(4;[.A2:.D2];[Data.A1:.B1]))", 4)
    );
    refs.push_str(&format!(
        "<table:table-row>{}{}{}{}</table:table-row>",
        cell("", 1),
        cell("", 2),
        cell("", 3),
        cell("", 4)
    ));
    for n in 2..=6 {
        refs.push_str(&format!(
            "<table:table-row>{}</table:table-row>",
            cell("", n)
        ));
    }
    let file = sheet(&refs, "");
    for (kind, index, path) in [("row", 3, "/Refs/A1"), ("col", 2, "/Refs/E1")] {
        let changed = file
            .add("/Data", NewNode::wire(kind).at(pos(index)))
            .must()
            .file;
        assert_eq!(cache(&changed, path), None, "{kind}");
        if kind == "row" {
            assert_eq!(cache(&changed, "/Refs/B1"), None);
        }
        assert_eq!(cache(&changed, "/Refs/C1").as_deref(), Some("20"));
        assert_eq!(cache(&changed, "/Refs/D1").as_deref(), Some("5"));
    }
}

const SALES: &str = r#"<table:database-ranges><table:database-range table:name="Sales" table:target-range-address="Data.A3:Data.C8"/></table:database-ranges>"#;

fn sales(formulas: &str, names: &str) -> File {
    let data = (1..=12)
        .map(|i| {
            format!(
                "<table:table-row>{}{}{}</table:table-row>",
                cell("", i),
                cell("", 10 * i),
                cell("", 100 * i)
            )
        })
        .collect::<String>();
    let original = part(&sheet("", ""), "content.xml");
    let (header, _) = original.split_once("<table:table-row>").unwrap();
    packed(&format!(r#"{header}{data}</table:table><table:table table:name="Refs"><table:table-row>{formulas}</table:table-row></table:table>{names}{SALES}</office:spreadsheet></office:body></office:document-content>"#)).must()
}

#[test]
fn database_ranges_are_absolute_inputs_across_sheets() {
    let formulas = [
        cell("ROWS(Sales)", 6),
        cell("SUM(sAlEs)", 3663),
        cell("COUNTBLANK(SALES)", 0),
        cell("INDEX(Sales;4;1)", 6),
        cell("VLOOKUP(5;Sales;3;0)", 500),
        cell("[.A1]*2", 12),
        cell("Total+1", 3664),
        cell("COLUMNS($$Sales)", 3),
    ]
    .concat();
    let names = r#"<table:named-expressions><table:named-expression table:name="Total" table:base-cell-address="$Data.$A$1" table:expression="of:=SUM(Sales)"/></table:named-expressions>"#;
    let file = sales(&formulas, names);
    let inserted = file
        .add("/Data", NewNode::wire("row").at(pos(4)))
        .must()
        .file;
    let xml = part(&inserted, "content.xml");
    assert!(xml.contains("Data.A3:Data.C9"));
    assert!(xml.contains(&cell("SUM(sAlEs)", 3663)));
    assert!(xml.contains(&cell("Total+1", 3664)));
    for col in ['A', 'C', 'D', 'E', 'F'] {
        assert_eq!(cache(&inserted, &format!("/Refs/{col}1")), None, "{col}");
    }
    let removed = file.remove("/Data/row[5]").must();
    for col in ['A', 'B', 'D', 'E', 'F', 'G'] {
        assert_eq!(cache(&removed, &format!("/Refs/{col}1")), None, "{col}");
    }
    let wide = file
        .add("/Data", NewNode::wire("col").at(pos(1)))
        .must()
        .file;
    for col in ['C', 'E', 'H'] {
        assert_eq!(cache(&wide, &format!("/Refs/{col}1")), None, "{col}");
    }
    assert_eq!(cache(&wide, "/Refs/A1").as_deref(), Some("6"));
}

#[test]
fn local_then_global_definitions_shadow_database_names() {
    let local = r#"<table:named-expressions><table:named-range table:name="sALes" table:base-cell-address="$Data.$A$1" table:cell-range-address="$Data.$A$1:.$A$2"/></table:named-expressions>"#;
    let other = format!(
        r#"</table:table-row>{local}</table:table><table:table table:name="Third"><table:table-row>{}"#,
        cell("ROWS(SALES)", 6) + &cell("ROWS(Refs.Sales)", 2) + &cell("ROWS('refs'.SALES)", 2)
    );
    let f = sales(&(cell("ROWS(Sales)", 2) + &other), "");
    let out = f.add("/Data", NewNode::wire("row").at(pos(4))).must().file;
    assert_eq!(cache(&out, "/Refs/A1").as_deref(), Some("2"));
    assert_eq!(cache(&out, "/Third/A1"), None);
    assert_eq!(cache(&out, "/Third/B1").as_deref(), Some("2"));
    assert_eq!(cache(&out, "/Third/C1").as_deref(), Some("2"));

    let f = sales(&cell("ROWS(Sales)", 2), local);
    let out = f.add("/Data", NewNode::wire("row").at(pos(4))).must().file;
    assert_eq!(cache(&out, "/Refs/A1").as_deref(), Some("2"));
    let f = sales(
        &cell("Sales", 7),
        r#"<table:named-expressions><table:named-expression table:name="SALES" table:base-cell-address="$Data.$A$1" table:expression="of:=7"/></table:named-expressions>"#,
    );
    let out = f.remove("/Data/row[5]").must();
    assert_eq!(cache(&out, "/Refs/A1").as_deref(), Some("7"));
}

#[test]
fn deleting_the_last_database_row_invalidates_column_counts_too() {
    let source = sales(&cell("COLUMNS(Sales)", 3), "");
    let xml = part(&source, "content.xml").replace("Data.A3:Data.C8", "Data.A3:Data.C3");
    let out = packed(&xml).must().remove("/Data/row[3]").must();
    assert_eq!(cache(&out, "/Refs/A1"), None);
    assert!(!part(&out, "content.xml").contains("table:name=\"Sales\""));
}

#[test]
fn unresolved_names_and_labels_expire_but_literals_do_not() {
    let names = r#"<table:named-expressions><table:named-expression table:name="Through" table:base-cell-address="$Data.$A$1" table:expression="of:=SUM(Missing)"/></table:named-expressions>"#;
    let unsafe_inputs = [
        cell("SUM(Missing)", 9),
        cell("Through+1", 10),
        cell("'Quarterly sales'", 9),
        cell("[.A1]+1", 10),
        cell("Other.Unknown", 1),
        cell("IFERROR(#REF!;Mystery)", 9),
        cell("IFERROR(#MYSTERY!;9)", 9),
        cell("IFERROR(#N/AnotherName;9)", 9),
    ]
    .concat();
    let stable = [
        cell("IF(TRUE;1;FALSE)", 1),
        cell("LEN(&quot;Quarterly sales&quot;)", 15),
        cell("LOG10 (100)", 2),
        cell("IFERROR(#N/A;9)", 9),
        cell("IFERROR(#DIV/0!;9)", 9),
        cell("IFERROR(#REF!;9)", 9),
        cell("IFERROR(#NAME?;9)", 9),
        cell("IFERROR(#VALUE!;9)", 9),
        cell("IFERROR(#NUM!;9)", 9),
        cell("IFERROR(#NULL!;9)", 9),
    ]
    .concat();
    let file = sales(&(unsafe_inputs + &stable), names);
    let out = file
        .add("/Data", NewNode::wire("row").at(pos(4)))
        .must()
        .file;
    for col in 'A'..='H' {
        assert_eq!(cache(&out, &format!("/Refs/{col}1")), None, "{col}");
    }
    assert!(part(&out, "content.xml").contains(&stable));
}

fn set(
    path: &'static str,
    key: &'static str,
    value: impl Into<litchi_ops::PropValue<'static>>,
) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(litchi_ops::Props::from_wire([(key, value)]));
    item
}

#[test]
fn changed_inputs_reach_names_and_other_sheets_without_discarding_unrelated_results() {
    let formulas = [
        cell("SUM(Sales)", 3663),
        cell("Total+1", 3664),
        cell("[.B1]+1", 3665),
        cell("ROWS(Sales)", 6),
        cell("SUM([Data.B:.B])", 780),
        cell("SUM([Data.A:.A])", 78),
        cell("SUM([Data.A5:.A6])", 11),
        cell("SUM([Data.A3:.A4])", 7),
        cell("ROW([Data.A4])", 4),
        cell("SUM(Region)", 7),
        cell("INDIRECT(&quot;Data.A4&quot;)", 4),
        cell("INDIRECT(&quot;Data.B4&quot;)", 40),
    ]
    .concat();
    let names = r#"<table:named-expressions><table:named-expression table:name="Total" table:base-cell-address="$Data.$A$1" table:expression="of:=SUM(sales)"/><table:named-range table:name="Region" table:base-cell-address="$Data.$A$1" table:cell-range-address="$Data.$A$3:.$A$4"/></table:named-expressions>"#;
    let file = sales(&formulas, names);
    for edit in [
        set("/Data/A4", "value", 99),
        set("/Data/A4", "clear", true),
        set("/Data/A4", "formula", "2+3"),
    ] {
        let edited = file.apply(edit.clone()).must();
        for col in ['A', 'B', 'C', 'F', 'H', 'J', 'K'] {
            assert_eq!(
                cache(edited.file(), &format!("/Refs/{col}1")),
                None,
                "{col}"
            );
        }
        for (col, value) in [
            ('D', "6"),
            ('E', "780"),
            ('G', "11"),
            ('I', "4"),
            ('L', "40"),
        ] {
            assert_eq!(
                cache(edited.file(), &format!("/Refs/{col}1")).as_deref(),
                Some(value),
                "{col}"
            );
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let group = file
                .batch([set("/Data/A5", "value", 5), edit.clone()], mode)
                .must();
            assert_eq!(
                part(group.file(), "content.xml"),
                part(edited.file(), "content.xml")
            );
            assert_eq!(
                group
                    .patch()
                    .inverse()
                    .apply(group.file())
                    .must()
                    .to_bytes()
                    .must(),
                file.to_bytes().must()
            );
        }
    }
}

#[test]
fn moving_copying_renaming_and_dropping_tabs_clear_only_affected_results() {
    let refs = format!(
        r#"<table:table-row>{}</table:table-row></table:table><table:table table:name="Third"><table:table-row>{}</table:table-row>"#,
        [
            cell("SHEETS()", 3),
            cell("SHEET()", 2),
            cell("SHEET([Third.A1])", 3),
            cell("SUM([Data.A1:Third.A1])", 9),
            cell("SHEETS([Data.A1:Third.A1])", 3),
            cell("[Third.A1]", 5),
            cell("INDIRECT(&quot;Third.A1&quot;)", 5),
            cell("[.C1]*2", 6),
        ]
        .concat(),
        cell("", 5),
    );
    let file = sheet(&refs, &SALES.replace("Data.A3:Data.C8", "Data.A3:Data.B5"));
    let moved = file.move_to("/Third", pos(0)).must();
    for c in ['B', 'C', 'D', 'E', 'H'] {
        assert_eq!(cache(&moved, &format!("/Refs/{c}1")), None, "{c}");
    }
    assert_eq!(cache(&moved, "/Refs/A1").as_deref(), Some("3"));
    assert_eq!(cache(&moved, "/Refs/F1").as_deref(), Some("5"));
    let renamed = file.apply(set("/Third", "name", "Renamed")).must();
    assert_eq!(cache(renamed.file(), "/Refs/G1"), None);
    assert_eq!(cache(renamed.file(), "/Refs/F1").as_deref(), Some("5"));
    let mut copy = BatchItem::new("add");
    copy.parent = Some("/".into());
    copy.from = Some("/Third".into());
    let copied = file.apply(copy).must();
    assert_eq!(cache(copied.file(), "/Refs/A1"), None);
    assert_eq!(cache(copied.file(), "/Refs/B1").as_deref(), Some("2"));
    let short = sheet(
        &format!(
            "<table:table-row>{}{}</table:table-row>",
            cell("SHEETS()", 2),
            cell("SHEET()", 2)
        ),
        "",
    );
    let dropped = short.remove("/Data").must();
    assert_eq!(cache(&dropped, "/Refs/A1"), None);
    assert_eq!(cache(&dropped, "/Refs/B1"), None);
}

#[test]
fn refused_cell_names_its_wire_item_even_after_noops_and_other_sheets() {
    let bad = r#"<table:table-row><table:table-cell table:formula="of:=NA()" office:value-type="string" calcext:value-type="error"><text:p>#N/A</text:p></table:table-cell></table:table-row>"#;
    let file = sheet(bad, "");
    let items = [
        set("/Data/A2", "value", 2),
        set("/Data/B1", "value", 55),
        set("/Refs/A1", "value", 77),
        set("/Data/B2", "value", 44),
    ];
    assert_eq!(
        file.batch(&items, BatchMode::Atomic).unwrap_err().item(),
        Some(2)
    );
    let best = file.batch(&items, BatchMode::BestEffort).must();
    assert!(matches!(&best.value()[2], litchi_ops::ItemResult::Failed(e) if e.item()==Some(2)));
    assert_eq!(
        prop(best.file(), "/Data/B2", "value").as_deref(),
        Some("44")
    );
}

#[test]
fn a_supplied_result_belongs_to_its_place_in_the_batch() {
    use litchi_ops::{Key, Props};
    let file = sheet(
        &format!(
            "<table:table-row>{}</table:table-row>",
            cell("[Data.A1]*2", 2)
        ),
        "",
    );
    let value = Key::wire("value");
    let formula = Key::wire("formula");
    for props in [
        Props::new()
            .with(value.clone(), 6)
            .with(formula.clone(), "[Data.A1]*2"),
        Props::new()
            .with(formula.clone(), "[Data.A1]*2")
            .with(value.clone(), 6),
    ] {
        let mut supplied = BatchItem::new("set");
        supplied.path = Some("/Refs/A1".into());
        supplied.props = Some(props);
        let change = set("/Data/A1", "value", 3);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let forward = file.batch([&change, &supplied], mode).must();
            if mode == BatchMode::Atomic {
                assert_eq!(forward.diagnostics().commits(), 1);
            }
            assert_eq!(cache(forward.file(), "/Refs/A1").as_deref(), Some("6"));
            let reverse = file.batch([&supplied, &change], mode).must();
            assert_eq!(cache(reverse.file(), "/Refs/A1"), None);
        }
    }
}

#[test]
fn many_supplied_results_share_one_edit_across_sheets() {
    use litchi_ops::Key;
    let file = sheet("<table:table-row/>", "");
    let mut items = vec![set("/Data/A1", "value", 7)];
    for r in 1..=200 {
        let mut item = set("/Refs/A1", "formula", "[Data.A1]*2");
        item.path = Some(format!("/Refs/A{r}").into());
        item.props.as_mut().unwrap().push(Key::wire("value"), 14);
        items.push(item);
    }
    let batch = file.batch(&items, BatchMode::Atomic).must();
    assert_eq!(batch.diagnostics().commits(), 1);
    assert_eq!(cache(batch.file(), "/Refs/A200").as_deref(), Some("14"));
    items.rotate_left(1);
    let batch = file.batch(&items, BatchMode::Atomic).must();
    assert_eq!(batch.diagnostics().commits(), 1);
    assert_eq!(cache(batch.file(), "/Refs/A200"), None);
}

#[test]
fn a_matrix_has_one_origin_even_for_relative_inputs() {
    let anchor = cell("[Data.A1:.A2]*2",2).replace(" table:formula",r#" table:number-matrix-rows-spanned="2" table:number-matrix-columns-spanned="1" table:formula"#);
    let file = sheet(
        &format!(
            "<table:table-row>{anchor}{}</table:table-row><table:table-row>{}</table:table-row>",
            cell("SUM([.A1:.A2])", 6),
            cell("", 4)
        ),
        "",
    );
    for at in ["/Data/B3", "/Data/A2"] {
        let edited = file.apply(set(at, "value", 99)).must();
        let changed = at == "/Data/A2";
        assert_eq!(cache(edited.file(), "/Refs/A1").is_none(), changed);
        assert_eq!(cache(edited.file(), "/Refs/B1").is_none(), changed);
        assert_eq!(
            part(edited.file(), "content.xml")
                .rsplit_once("table:name=\"Refs\"")
                .unwrap()
                .1
                .contains(&cell("", 4)),
            !changed
        );
    }
}

#[test]
fn an_external_reference_does_not_read_the_local_grid() {
    let ext = "['file:///missing.ods'#$Data.A1]";
    let plain = cell(ext, 77);
    let mixed = cell(&format!("{ext}+[Data.A1]"), 78);
    let addin = cell("[1]!custom([Data.A1])", 9);
    let file = sheet(
        &format!("<table:table-row>{plain}{mixed}{addin}</table:table-row>"),
        "",
    );
    for at in ["/Data/B2", "/Data/A1"] {
        let edited = file.apply(set(at, "value", 42)).must();
        assert!(part(edited.file(), "content.xml").contains(&plain));
        assert_eq!(cache(edited.file(), "/Refs/B1").is_none(), at == "/Data/A1");
        assert_eq!(cache(edited.file(), "/Refs/C1").is_none(), at == "/Data/A1");
    }
}

#[test]
fn conditional_sums_read_the_projected_rectangle_only() {
    for function in ["SUMIF", "AVERAGEIF"] {
        let sum = function == "SUMIF";
        let total = if sum { 50 } else { 25 };
        let refs = format!(
            "<table:table-row>{}</table:table-row>",
            [
                cell(
                    &format!("{function}([Data.A1:.A3];&quot;&gt;1&quot;;[Data.B1:.B3])"),
                    total
                ),
                cell(
                    &format!("{function}([Data.A1:.A3];&quot;&gt;1&quot;;[Data.B1])"),
                    total
                ),
                cell(
                    &format!("{function}([Data.A1:.A3];&quot;&gt;1&quot;;[Data.B1:.B6])"),
                    total
                ),
                cell("[.B1]*2", total * 2),
                cell(
                    &format!("{function}([Data.A1:.A3];&quot;&gt;0&quot;)"),
                    if sum { 6 } else { 2 }
                ),
            ]
            .concat()
        );
        let file = sheet(&refs, "");
        for at in ["/Refs/G1", "/Data/B5", "/Data/B3", "/Data/A2"] {
            let edited = file.apply(set(at, "value", 99)).must();
            for col in 'A'..='E' {
                let hit = at == "/Data/A2" || at == "/Data/B3" && col != 'E';
                let path = format!("/Refs/{col}1");
                assert_eq!(
                    cache(edited.file(), &path),
                    if hit { None } else { cache(&file, &path) },
                    "{function} {at} {path}"
                );
            }
        }
    }
}

#[test]
fn an_intersection_reads_only_its_operands() {
    let f = cell("SUM([Data.A1:.B2]![Data.B1:.B3])", 30);
    let file = sheet(&format!("<table:table-row>{f}</table:table-row>"), "");
    for at in ["/Data/B4", "/Data/B1"] {
        let edited = file.apply(set(at, "value", 98)).must();
        assert_eq!(cache(edited.file(), "/Refs/A1").is_none(), at == "/Data/B1");
    }
}

#[test]
fn removing_a_sheet_removes_its_database_input() {
    let file = sales(&(cell("SUM(Sales)", 3663) + &cell("[.A1]+1", 3664)), "");
    let out = file.remove("/Data").must();
    assert_eq!(cache(&out, "/Refs/A1"), None);
    assert_eq!(cache(&out, "/Refs/B1"), None);
}

#[test]
fn a_projection_into_an_external_file_cannot_extend_into_local_cells() {
    let ext = "['file:///missing.ods'#$Data.B1]";
    let file = sheet(
        &format!(
            "<table:table-row>{}{}</table:table-row>",
            cell(&format!("SUMIF([Data.A1:.A3];1;{ext})"), 10),
            cell(&format!("AVERAGEIF({ext};1;{ext})"), 1)
        ),
        "",
    );
    for at in ["/Data/B1", "/Data/A1"] {
        let edited = file.apply(set(at, "value", 42)).must();
        assert_eq!(cache(edited.file(), "/Refs/A1").is_none(), at == "/Data/A1");
        assert_eq!(cache(edited.file(), "/Refs/B1").as_deref(), Some("1"));
    }
}

#[test]
fn a_broken_reference_has_no_cell_dependency() {
    let names = r##"<table:named-expressions><table:named-range table:name="Gone" table:base-cell-address="$Data.$A$1" table:cell-range-address="#REF!"/></table:named-expressions>"##;
    let file = sheet(
        &format!(
            "<table:table-row>{}{}</table:table-row>",
            cell("IFERROR(Gone;9)", 9),
            cell("IFERROR([.#REF!];[Data.B1])", 10)
        ),
        names,
    );
    for at in ["/Data/A1", "/Data/B1"] {
        let edited = file.apply(set(at, "value", 42)).must();
        assert_eq!(cache(edited.file(), "/Refs/A1").as_deref(), Some("9"));
        assert_eq!(cache(edited.file(), "/Refs/B1").is_none(), at == "/Data/B1");
    }
}

#[test]
fn intersections_of_names_keep_unrelated_results() {
    let names = r#"<table:named-expressions><table:named-range table:name="Part" table:base-cell-address="$Data.$A$1" table:cell-range-address="$Data.$A$3:.$A$4"/></table:named-expressions>"#;
    let file = sales(&cell("SUM(Sales!Part)", 7), names);
    for at in ["/Data/A1", "/Data/A3"] {
        let out = file.apply(set(at, "value", 99)).must();
        assert_eq!(cache(out.file(), "/Refs/A1").is_none(), at == "/Data/A3");
    }
}

#[test]
fn moving_a_sheet_can_change_which_part_of_a_cycle_calc_evaluates_first() {
    let subtotal = r#"<table:table-cell table:formula="of:=SUBTOTAL(109;Sales)" office:value-type="string" office:string-value="" calcext:value-type="error"><text:p>Err:522</text:p></table:table-cell>"#;
    let file = sales(
        &format!("{subtotal}{}{}", cell("COUNT([.A1])", 0), cell("2+3", 5)),
        "",
    );
    let xml =
        part(&file, "content.xml").replacen(&cell("", 3), &cell("MATCH(5;[Refs.A1:.C1];0)", 3), 1);
    let book = packed(&xml).must();
    let moved = book.move_to("/Refs", pos(0)).must();
    for path in ["/Refs/A1", "/Refs/B1", "/Data/A3"] {
        assert_eq!(cache(&moved, path), None, "{path}");
    }
    assert_eq!(cache(&moved, "/Refs/C1").as_deref(), Some("5"));
}

#[test]
fn deleting_the_last_input_preserves_the_formula_and_invalidates_its_readers() {
    let refs = format!(
        "<table:table-row>{}{}{}{}{}</table:table-row>",
        cell("IFERROR([$Data.$A$2];7)", 2),
        cell("[.A1]+1", 3),
        cell("LOG10 (Data.A2)", 1),
        cell("SUM([Data.A2:.B2])", 22),
        cell("SUM([Data.A2:.A4])", 9),
    );
    let file = sheet(&refs, "");
    for (path, row) in [("/Data/row[2]", true), ("/Data/col[A]", false)] {
        let mut item = BatchItem::new("remove");
        item.path = Some(path.into());
        let single = file.remove(path).must();
        let xml = part(&single, "content.xml");
        assert!(xml.contains("IFERROR([.#REF!];7)"));
        assert!(xml.contains("LOG10 (#REF!)"));
        assert!(xml.contains("SUM([.#REF!])"));
        assert!(xml.contains(if row {
            "SUM([Data.A2:.A3])"
        } else {
            "SUM([Data.A2:.A2])"
        }));
        for addr in ["A1", "B1", "C1", "D1", "E1"] {
            assert_eq!(
                cache(&single, &format!("/Refs/{addr}")),
                None,
                "{path} {addr}"
            );
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edit = file.batch([item.clone()], mode).must();
            assert_eq!(part(edit.file(), "content.xml"), xml);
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
        let next = single
            .add("/Data", NewNode::wire("row").at(pos(0)))
            .must()
            .file;
        assert!(part(&next, "content.xml").contains("IFERROR([.#REF!];7)"));
    }
}
