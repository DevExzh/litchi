use super::*;
use litchi_ops::{BatchMode, Key};
use std::fmt::Write as _;

fn source(body: &str) -> File {
    let xml = format!(r#"<worksheet xmlns="{MAIN}">{body}</worksheet>"#);
    open_bytes_owner(package_with(false, &xml), false)
}

fn replay(file: &File) -> String {
    let dump = file.dump().unwrap();
    let result = create(FileFormat::Xlsx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let bytes = result.file().to_bytes().unwrap();
    String::from_utf8(member(&bytes, "xl/worksheets/sheet1.xml")).unwrap()
}

fn layout(rows: &[usize], columns: usize, values: bool) -> File {
    let mut xml = String::new();
    if columns > 0 {
        xml.push_str("<cols>");
        for i in 1..=columns {
            write!(
                xml,
                r#"<col min="{i}" max="{i}" width="{}" customWidth="1"/>"#,
                10 + i % 2
            )
            .unwrap();
        }
        xml.push_str("</cols>");
    }
    xml.push_str("<sheetData>");
    let mut i = 0;
    for (band, &count) in rows.iter().enumerate() {
        for _ in 0..count {
            i += 1;
            write!(
                xml,
                r#"<row r="{i}" ht="{}" customHeight="1">"#,
                18 + band % 2
            )
            .unwrap();
            if values && i % 1000 == 0 {
                write!(xml, r#"<c r="A{i}"><v>{i}</v></c>"#).unwrap();
            }
            xml.push_str("</row>");
        }
    }
    xml.push_str("</sheetData>");
    source(&xml)
}

#[test]
fn consecutive_bands_are_split_by_expansion_and_keep_their_cells() {
    for bands in [&[10001][..], &[3500, 3500, 3500], &[65537]] {
        let book = layout(bands, 0, true);
        let dump = book.dump().unwrap();
        let heights = dump
            .items()
            .iter()
            .filter(|i| {
                i.props
                    .as_ref()
                    .is_some_and(|p| p.get(Key::wire("height")).is_some())
            })
            .count();
        assert_eq!(
            heights,
            bands.iter().map(|n| n.div_ceil(65536)).sum::<usize>()
        );
        assert!(dump.warnings().is_empty());
        let sheet = replay(&book);
        assert_eq!(sheet.matches(" ht=").count(), bands.iter().sum::<usize>());
        assert_eq!(
            sheet.matches("<v>").count(),
            bands.iter().sum::<usize>() / 1000
        );
    }
}
#[test]
fn disjoint_breaks_at_the_same_position_warn_once_per_axis() {
    let breaks = r#"<brk id="8" min="0" max="2" man="1"/><brk id="8" min="4" max="9" man="1"/><brk id="12" min="1" max="3" man="1"/>"#;
    let file = source(&format!(
        "<sheetData/><rowBreaks count=\"3\" manualBreakCount=\"3\">{breaks}</rowBreaks><colBreaks count=\"3\" manualBreakCount=\"3\">{breaks}</colBreaks>"
    ));
    let sheet = replay(&file);
    assert_eq!(sheet.matches("<brk ").count(), 4);
    let dump = file.dump().unwrap();
    for kind in ["rowbreak", "colbreak"] {
        let path = format!("/sheet[1]/{kind}[2]");
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains(&path))
                .count(),
            1
        );
    }
}
