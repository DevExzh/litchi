//! What a dump keeps when a value or a formula has no place in the copy.
use super::super::{File, FileFormat, flat_xml};
use super::{MODES, prop};
use litchi_ops::{Key, create};

const NOTE: &str = r#"<text:note text:id="n1" text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>note</text:p></text:note-body></text:note>"#;

fn number(value: u32, shown: &str, formula: &str) -> String {
    let formula = match formula {
        "" => String::new(),
        formula => format!(r#" table:formula="ooow:{formula}""#),
    };
    format!(
        r#"<table:table-cell{formula} office:value-type="float" office:value="{value}"><text:p>{shown}</text:p></table:table-cell>"#
    )
}

/// A table `T` with these cells in one row, and a formula on it in `Other`.
fn document(cells: &str, columns: usize, formula: &str) -> File {
    let table = super::super::flat_table(
        "",
        &format!(r#"<table:table-column table:number-columns-repeated="{columns}"/>"#),
        &format!("<table:table-row>{cells}</table:table-row>"),
    );
    let other = format!(
        r#"<table:table table:name="Other"><table:table-column/><table:table-row>{}</table:table-row></table:table></office:text>"#,
        number(5, "5", formula)
    );
    let xml = flat_xml(&table).replace("</office:text>", &other);
    super::super::open_bytes(xml.into_bytes()).unwrap()
}

/// The value and the formula of each of `paths` after a replay.
fn copied(source: &File, paths: &[&str]) -> Vec<(Option<String>, Option<String>)> {
    let dump = source.dump().unwrap();
    let [atomic, best_effort] = MODES.map(|mode| {
        let copy = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        let read = |path: &&str| {
            (
                prop(copy.file(), path, "value"),
                prop(copy.file(), path, "formula"),
            )
        };
        paths.iter().map(read).collect::<Vec<_>>()
    });
    assert_eq!(atomic, best_effort);
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.to_string().contains("unsupported Writer value"))
    );
    atomic
}

const RESULT: &str = "/body/tbl[2]/tr[1]/tc[1]";

#[test]
fn a_cell_with_a_note_keeps_its_text_and_no_value() {
    let cells = number(1, &format!("1{NOTE}"), "") + &number(2, "2", "");
    let source = document(&cells, 2, "1+4");
    let copy = copied(
        &source,
        &[
            "/body/tbl[1]/tr[1]/tc[1]",
            "/body/tbl[1]/tr[1]/tc[2]",
            RESULT,
        ],
    );
    assert_eq!(copy[0].0, None);
    assert_eq!(copy[1].0.as_deref(), Some("2"));
    assert!(copy[2].1.is_some());
}

#[test]
fn a_formula_without_one_of_its_inputs_becomes_a_value() {
    let cells = number(1, "1,00 kg", "") + &number(2, "2", "");
    let source = document(&cells, 2, "&lt;T.A1&gt;+&lt;T.B1&gt;");
    let copy = copied(&source, &["/body/tbl[1]/tr[1]/tc[1]", RESULT]);
    assert_eq!(copy[0].0, None);
    assert_eq!(copy[1], (Some("5".to_owned()), None));
}

#[test]
fn a_formula_does_not_follow_the_names_of_a_table_that_loses_its_merges() {
    let merged = number(1, "1", "").replacen(
        "<table:table-cell",
        r#"<table:table-cell table:number-columns-spanned="2""#,
        1,
    ) + "<table:covered-table-cell/>"
        + &number(2, "2", "")
        + &number(3, "3", "");
    let source = document(&merged, 4, "&lt;T.B1&gt;+3");
    let copy = copied(&source, &["/body/tbl[1]/tr[1]/tc[3]", RESULT]);
    assert_eq!(copy[0].0.as_deref(), Some("2"));
    assert_eq!(copy[1], (Some("5".to_owned()), None));
}

/// Sections beside many comments reach the limits before the cells do.
#[test]
fn values_and_formulas_leave_the_rest_of_a_full_dump_as_it_is() {
    let mut body = String::new();
    for i in 0..700 {
        body += &format!(
            r#"<text:p>k{i}<office:annotation><dc:creator xmlns:dc="http://purl.org/dc/elements/1.1/">A</dc:creator><text:p>c{i}</text:p></office:annotation></text:p><text:section text:name="S{i}"><text:h text:outline-level="1">h{i}</text:h><table:table table:name="T{i}"><table:table-column/><table:table-row>{}</table:table-row></table:table></text:section>"#,
            number(7, "7", "")
        );
        if i % 7 == 6 {
            body += &format!(
                r#"<table:table table:name="F{i}"><table:table-column/><table:table-row>{}</table:table-row></table:table>"#,
                number(7, "7", &format!("&lt;T{}.A1&gt;", i - 3))
            );
        }
    }
    let empty = super::super::flat_table(
        "",
        "<table:table-column/>",
        &format!("<table:table-row>{}</table:table-row>", number(1, "1", "")),
    );
    let typed = flat_xml(&empty).replace("</office:text>", &(body + "</office:text>"));
    let plain = typed
        .replace(r#" office:value-type="float" office:value="7""#, "")
        .replace(r#" office:value-type="float" office:value="1""#, "");
    let plain = plain
        .split(" table:formula=\"")
        .enumerate()
        .map(|(i, part)| {
            if i == 0 {
                part
            } else {
                part.split_once('"').unwrap().1
            }
        })
        .collect::<String>();
    let dumps = [typed, plain].map(|xml| {
        super::super::open_bytes(xml.into_bytes())
            .unwrap()
            .dump()
            .unwrap()
    });
    for kind in ["section", "heading", "comment", "table"] {
        let [typed, plain] = dumps.each_ref().map(|dump| {
            dump.items()
                .iter()
                .filter(|i| i.kind.as_deref() == Some(kind))
                .count()
        });
        assert_eq!(typed, plain, "{kind}");
    }
    assert!(dumps[0].items().iter().any(|item| {
        let props = item.props.as_ref();
        props.is_some_and(|p| p.get(Key::wire("value")).is_some())
    }));
    for mode in MODES {
        create(FileFormat::Odt)
            .unwrap()
            .batch(dumps[0].items(), mode)
            .unwrap();
    }
}
