//! Each input is a named mutation of a tracked DOC.
//! Byte offsets are decimal, replacement bytes are hexadecimal. The
//! optional larger template includes a further CFB sector for the index.

pub(super) const MATRICES: &[(&str, &str)] = &[
    ("paragraphs", include_str!("paragraphs.cases")),
    ("styles", include_str!("styles.cases")),
    ("tables", include_str!("tables.cases")),
    ("annotations", include_str!("annotations.cases")),
    ("sequences", include_str!("sequences.cases")),
    ("ranges", include_str!("ranges.cases")),
    ("spans", include_str!("spans.cases")),
    ("layers", include_str!("layers.cases")),
    ("paper", include_str!("paper.cases")),
    ("color", include_str!("color.cases")),
    ("mix", include_str!("mix.cases")),
    ("new", include_str!("new.cases")),
    ("locale", include_str!("locale.cases")),
    ("join", include_str!("join.cases")),
    ("tab", include_str!("tab.cases")),
    ("resets", include_str!("resets.cases")),
    ("strike", include_str!("strike.cases")),
    ("script", include_str!("script.cases")),
    ("families", include_str!("families.cases")),
    ("operands", include_str!("operands.cases")),
    ("writer", include_str!("writer.cases")),
    ("languages", include_str!("langtrial.cases")),
    ("east_asian", include_str!("mini.cases")),
    ("field_boundaries", include_str!("field_boundaries.cases")),
    ("decorations", include_str!("decorations.cases")),
    ("switches", include_str!("switches.cases")),
    ("paragraph_marks", include_str!("paragraph_marks.cases")),
];

pub(super) fn case(row: &str) -> (&str, Vec<u8>) {
    let mut columns = row.split('\t');
    let name = columns.next().unwrap();
    let template = columns.next().unwrap();
    let source: &[u8] = match template {
        "Writer" | "WriterLarge" => {
            include_bytes!("../../../../test-data/ole/doc/underline/blue.doc")
        },
        "NoHeadFoot" => include_bytes!("../../../../test-data/ole/doc/NoHeadFoot.doc"),
        "table-merged-cells" => {
            include_bytes!("../../../../test-data/ole/doc/table-merged-cells.doc")
        },
        "HeaderFooterUnicode" => {
            include_bytes!("../../../../test-data/ole/doc/HeaderFooterUnicode.doc")
        },
        "word6-no-table-stream" => {
            include_bytes!("../../../../test-data/ole/doc/word6-no-table-stream.doc")
        },
        "lists-margins" => include_bytes!("../../../../test-data/ole/doc/lists-margins.doc"),
        "hyperlink" => include_bytes!("../../../../test-data/ole/doc/hyperlink.doc"),
        "image-comment-at-char" => {
            include_bytes!("../../../../test-data/ole/doc/image-comment-at-char.doc")
        },
        "commented-table" => include_bytes!("../../../../test-data/ole/doc/commented-table.doc"),
        _ => panic!("unknown DOC template {template}"),
    };
    let mut bytes = source.to_vec();
    if template == "WriterLarge" {
        bytes.resize(9728, 0);
    }
    for patch in columns
        .next()
        .unwrap()
        .split_whitespace()
        .filter(|p| *p != "-")
    {
        let (offset, hex) = patch.split_once('=').unwrap();
        let start = offset.parse::<usize>().unwrap();
        assert!(hex.len().is_multiple_of(2));
        for (i, pair) in hex.as_bytes().chunks_exact(2).enumerate() {
            bytes[start + i] = u8::from_str_radix(std::str::from_utf8(pair).unwrap(), 16).unwrap();
        }
    }
    (name, bytes)
}
