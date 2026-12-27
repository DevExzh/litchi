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
fn note_entries_keep_handles_instead_of_inline_character_formats() {
    let mut writer = Builder::new();
    writer.add_footnote(FootnoteEntry::new(1, "one", 1));
    assert!(
        size_of_val(&writer.footnotes[0])
            <= size_of::<FootnoteEntry>() + 3 * size_of::<usize>()
    );
}
