//! A dump replays merge markers in document order, whatever layout the
//! merged cells carry.
use super::{XML, bytes_with_xml, items};
use litchi_ops::{BatchMode, File};

const DOWN: &str = r#"<w:vMerge w:val="restart"/>"#;
const DOWN_NEXT: &str = "<w:vMerge/>";
const ACROSS: &str = r#"<w:hMerge w:val="restart"/>"#;
const ACROSS_NEXT: &str = "<w:hMerge/>";
/// Direct cell layouts, in the order the schema gives these elements.
const LAYOUTS: [&str; 4] = [
    r#"<w:tcMar><w:left w:w="40" w:type="dxa"/></w:tcMar>"#,
    r#"<w:textDirection w:val="btLr"/>"#,
    r#"<w:vAlign w:val="center"/>"#,
    r#"<w:tcMar><w:top w:w="10" w:type="dxa"/></w:tcMar><w:vAlign w:val="bottom"/>"#,
];

fn table<S: AsRef<str>>(rows: &[Vec<S>]) -> String {
    let grid = r#"<w:gridCol w:w="2000"/>"#.repeat(rows[0].len());
    let mut xml = format!("<w:tbl><w:tblPr/><w:tblGrid>{grid}</w:tblGrid>");
    for row in rows {
        xml.push_str("<w:tr>");
        for properties in row {
            xml.push_str(r#"<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>"#);
            xml.push_str(properties.as_ref());
            xml.push_str("</w:tcPr><w:p><w:r><w:t>text</w:t></w:r></w:p></w:tc>");
        }
        xml.push_str("</w:tr>");
    }
    xml + "</w:tbl><w:p/>"
}

/// Replays the dump and compares every cell of every table with the source.
fn assert_replays(tables: &[(String, usize, usize)]) {
    let body: String = tables.iter().map(|(xml, ..)| xml.as_str()).collect();
    let source =
        litchi_ops::open_bytes(bytes_with_xml(&XML.replace("<w:sectPr/>", &body))).unwrap();
    let dump = source.dump().unwrap();
    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
    let json = serde_json::to_string(&dump).unwrap();
    let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
        .unwrap()
        .batch(items(&json), BatchMode::Atomic)
        .unwrap()
        .into_file();
    let read = |file: &File, path: &str| {
        const KEYS: [&str; 7] = [
            "vmerge",
            "hmerge",
            "valign",
            "textDirection",
            "padding.left",
            "padding.top",
            "width",
        ];
        let node = file.get(path).unwrap();
        node.view()
            .format()
            .unwrap()
            .filter(|p| KEYS.contains(&p.key()))
            .map(|p| (p.key().to_owned(), p.value().to_string()))
            .collect::<Vec<_>>()
    };
    for (t, (_, rows, columns)) in tables.iter().enumerate() {
        for r in 1..=*rows {
            for c in 1..=*columns {
                let path = format!("/body/tbl[{}]/tr[{r}]/tc[{c}]", t + 1);
                assert_eq!(read(&replay, &path), read(&source, &path), "{path}");
            }
        }
    }
    assert_eq!(
        serde_json::to_string(&replay.dump().unwrap()).unwrap(),
        json
    );
}

#[test]
fn a_layout_on_a_continued_cell_keeps_its_merge_after_the_first_cell() {
    for layout in LAYOUTS {
        let down = format!("{DOWN_NEXT}{layout}");
        assert_replays(&[(table(&[vec![DOWN, ""], vec![&down, ""]]), 2, 2)]);
        let across = format!("{ACROSS_NEXT}{layout}");
        assert_replays(&[(table(&[vec![ACROSS, &across, ""]]), 1, 3)]);
    }
}

#[test]
fn long_and_mixed_merges_replay_in_several_tables() {
    let valign = LAYOUTS[2];
    let long: Vec<_> = (0..40)
        .map(|r| match r % 5 {
            0 => vec![DOWN.to_owned(), String::new()],
            1 | 3 => vec![format!("{DOWN_NEXT}{valign}"), valign.to_owned()],
            _ => vec![DOWN_NEXT.to_owned(), String::new()],
        })
        .collect();
    assert_replays(&[(table(&long), 40, 2)]);

    let columns: Vec<_> = (0..4)
        .map(|r| {
            (0..3)
                .map(|c| {
                    let marker = if r == 0 { DOWN } else { DOWN_NEXT };
                    let layout = if (r + c) % 2 == 1 { LAYOUTS[c] } else { "" };
                    format!("{marker}{layout}")
                })
                .collect::<Vec<_>>()
        })
        .collect();
    let across = vec![
        vec![ACROSS.to_owned(), format!("{ACROSS_NEXT}{valign}")],
        vec![valign.to_owned(), String::new()],
    ];
    assert_replays(&[
        (table(&columns), 4, 3),
        (table(&[vec![valign, ""]]), 1, 2),
        (table(&across), 2, 2),
        (table(&columns), 4, 3),
    ]);
}
