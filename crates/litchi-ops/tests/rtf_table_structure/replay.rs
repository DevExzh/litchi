//! Replaying a body preserves the position of each table.
use super::*;

fn replay(input: &[u8]) -> File {
    let source = open_bytes(input.to_vec()).unwrap();
    let dump = source.dump().unwrap();
    let blank = create(FileFormat::Rtf).unwrap();
    let result = blank.batch(dump.into_items(), BatchMode::Atomic).unwrap();
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        blank.to_bytes().unwrap()
    );
    result.into_file()
}

fn offsets(input: &[u8]) -> Vec<usize> {
    let p = litchi_rtf::Package::from_bytes(input).unwrap();
    (0..p.tables().len())
        .map(|i| p.table_body_offset(i).unwrap())
        .collect()
}

#[test]
fn table_positions_survive_a_dump() {
    let row = r"\trowd\cellx1440\pard\intbl a,b\cell\row ";
    for (content, expected) in [
        (format!(r"{row}\pard end\par"), vec![0]),
        (format!(r"{row}\pard\par {row}\pard end\par"), vec![0, 0]),
        (
            format!(r"\pard x\par {row}\pard m\par {row}\pard after\par"),
            vec![2, 4],
        ),
        (
            format!(r"\pard x\par {row}\pard\par\par {row}\pard z\par"),
            vec![2, 3],
        ),
    ] {
        let input = format!(r"{{\rtf1\ansi {content}}}");
        let file = replay(input.as_bytes());
        assert_eq!(offsets(&file.to_bytes().unwrap()), expected, "{input}");
        assert!(cells(&file).iter().all(|c| c == "a,b"));
    }
}

#[test]
fn word_table_precedes_after_table_marker() {
    let input =
        include_bytes!("../../../../test-data/microsoft-office/word/word-tables-layout.rtf");
    let file = replay(input);
    let bytes = file.to_bytes().unwrap();
    let doc = litchi_rtf::Package::from_bytes(&bytes).unwrap();
    let offset = doc.table_body_offset(0).unwrap();
    assert!(doc.text()[..offset].contains("TABLE_SECTION_START"));
    assert!(doc.text()[offset..].contains("AFTER_TABLE_MARKER"));
}

#[test]
fn other_stories_are_not_body_tables() {
    for story in ["header", "footer", "footnote", "endnote"] {
        let input = format!(
            r"{{\rtf1\ansi{{\{story} \trowd\cellx2000\pard\intbl other\cell\row\pard\par}}\pard body\par}}"
        );
        let source = open_bytes(input.as_bytes().to_vec()).unwrap();
        let dump = source.dump().unwrap();
        assert!(
            dump.items()
                .iter()
                .all(|i| i.kind.as_deref() != Some("table")),
            "{story}"
        );
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("RTF tables")),
            "{story}"
        );
        assert!(cells(&replay(input.as_bytes())).is_empty());
    }
}

#[test]
fn rich_cells_warn_once() {
    for content in [
        r"{\b bold}",
        r"\qc centered",
        r"{\field{\*\fldinst HYPERLINK url}{\fldrslt link}}",
        r"{\*\bkmkstart q}a{\*\bkmkend q}",
        r"{\pict\pngblip\picw10\pich10 89504e470d0a1a0a}",
        r"a{\footnote\pard f}",
    ] {
        let row = format!(r"\trowd\cellx2000\pard\intbl {content}\cell\row ");
        let input = format!(r"{{\rtf1\ansi {row}\pard\par {row}}}");
        let source = open_bytes(input.as_bytes().to_vec()).unwrap();
        let dump = source.dump().unwrap();
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains("RTF tables"))
                .count(),
            1,
            "{content}"
        );
    }
}

#[test]
fn contiguous_rows_from_different_stories_do_not_become_a_body_table() {
    let input=br"{\rtf1\ansi\trowd\cellx1440\pard\intbl body\cell\row {\header\trowd\cellx1440\pard\intbl header\cell\row\pard\par}}";
    let file = open_bytes(input.to_vec()).unwrap();
    let dump = file.dump().unwrap();
    assert!(!dump.warnings().is_empty());
    assert!(cells(&replay(input)).len() <= 1);
}
