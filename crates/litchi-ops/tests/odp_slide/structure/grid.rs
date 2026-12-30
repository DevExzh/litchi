//! Row and column style inheritance in framed tables.
use super::{BatchItem, FLAT, exercise, presentations, xml};

const TABLE: &str = "/slide[1]/table[1]";
const ROW: &str = "/slide[1]/table[1]/tr[1]";
const COL: &str = "/slide[1]/table[1]/col[1]";

fn deck(covered: &str, body: &str) -> String {
    let table = format!(
        r#"<d:frame><t:table xmlns:t="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><t:table-column t:style-name="wide" t:number-columns-repeated="2"/><t:table-row t:style-name="high" t:default-cell-style-name="blue"><t:table-cell t:number-rows-spanned="2" t:number-columns-spanned="2">{body}</t:table-cell><t:covered-table-cell{covered}/></t:table-row><t:table-row t:default-cell-style-name="white"><t:covered-table-cell{covered}/><t:covered-table-cell/></t:table-row></t:table></d:frame>"#
    );
    FLAT.replace("<p:notes>", &format!("{table}<p:notes>"))
}

fn remove(path: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("remove");
    item.path = Some(path.into());
    item
}

#[test]
fn promoted_anchor_retains_its_default_fill() {
    for file in presentations(&deck("", "<text:p>Blue</text:p>")) {
        let after = exercise(&file, &[remove(ROW)]);
        assert!(xml(&after).contains(r#"t:style-name="blue"><text:p>Blue"#));
    }
}

#[test]
fn promotion_accepts_covered_cell_styles_but_protects_payloads() {
    for attr in [r#" t:style-name="bg-none""#, r#" t:style-name="""#] {
        for file in presentations(&deck(attr, "<text:p>Here</text:p>")) {
            for path in [ROW, COL] {
                let after = exercise(&file, &[remove(path)]);
                assert_eq!(xml(&after).matches(">Here<").count(), 1);
            }
        }
    }
    for file in presentations(&deck(r#" xml:lang="fr""#, "<text:p>Here</text:p>")) {
        assert!(file.remove(ROW).is_err());
    }
}

#[test]
fn inserting_a_column_row_or_cell_inherits_dimensions() {
    for file in presentations(&deck("", "<text:p>Text</text:p>")) {
        for (kind, parent, style) in [
            ("col", TABLE, "wide"),
            ("tc", ROW, "wide"),
            ("tr", TABLE, "high"),
        ] {
            let mut add = BatchItem::new("add");
            add.parent = Some(parent.into());
            add.kind = Some(kind.into());
            if kind == "tr" {
                add.index = Some(0);
            }
            let raw = xml(&exercise(&file, &[add]));
            assert_eq!(
                raw.matches(&format!("t:style-name=\"{style}\"")).count(),
                2,
                "{kind}"
            );
            assert_eq!(raw.matches("number-columns-repeated").count(), 1);
        }
    }
}

#[test]
fn promotion_keeps_indented_source_content() {
    let body = "\n   <text:p>Here</text:p>\n  ";
    for file in presentations(&deck("", body)) {
        for path in [ROW, COL] {
            assert!(xml(&exercise(&file, &[remove(path)])).contains(body));
        }
    }
}
