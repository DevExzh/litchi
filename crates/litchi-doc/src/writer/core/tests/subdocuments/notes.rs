use super::super::support::*;

#[test]
fn test_footnotes() {
    let mut writer = Builder::new();
    let entry = FootnoteEntry::new(0u32, "This is a footnote", 1u16);
    writer.add_footnote(entry);
    assert_eq!(writer.footnotes.len(), 1);
    assert_eq!(writer.footnotes[0].entry.text, "This is a footnote");
}

#[test]
fn test_endnotes() {
    let mut writer = Builder::new();
    let entry = FootnoteEntry::new(0u32, "This is an endnote", 1u16);
    writer.add_endnote(entry);
    assert_eq!(writer.endnotes.len(), 1);
    assert_eq!(writer.endnotes[0].entry.text, "This is an endnote");
}

#[test]
fn note_entries_keep_compact_mark_values() {
    let mut writer = Builder::new();
    writer.add_footnote(FootnoteEntry::new(1, "one", 1));
    assert!(
        size_of_val(&writer.footnotes[0])
            <= size_of::<FootnoteEntry>() + 3 * 24 + 2 * size_of::<usize>()
    );
}

#[test]
fn note_overrides_share_the_style_without_changing_the_next_mark() {
    use crate::writer::footnotes::MarkFormat;
    use litchi_core::VerticalPosition;
    let base = CharacterFormatting {
        superscript: Some(true),
        font_name: Some("Arial".into()),
        font_size: Some(32),
        bold: Some(true),
        italic: Some(true),
        color: Some((10, 20, 30)),
        ..Default::default()
    };
    let mut expected = base.clone();
    let shared: std::sync::Arc<_> = base.into();
    let plain = MarkFormat {
        base: Some(shared.clone()),
        color: Some(None),
        vertical: Some(VerticalPosition::Normal),
        size: Some(20),
        bold: Some(false),
        ..Default::default()
    };
    let mut fonts = FontTableBuilder::new();
    expected.bold = Some(false);
    expected.color = None;
    expected.superscript = None;
    expected.font_size = Some(20);
    assert_eq!(
        plain.encode(false, &mut fonts).unwrap(),
        build_chpx_grpprl(&expected, &mut fonts).unwrap()
    );
    let next = MarkFormat {
        base: Some(shared.clone()),
        ..Default::default()
    };
    let mut expected = (*shared).clone();
    expected.special = Some(true);
    assert_eq!(
        next.encode(true, &mut fonts).unwrap(),
        build_chpx_grpprl(&expected, &mut fonts).unwrap()
    );
    assert_eq!(shared.special, None);
    assert_eq!(shared.font_size, Some(32));
}
