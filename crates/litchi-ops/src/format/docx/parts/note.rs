//! Registry of footnote and endnote properties.

use super::{Access, Constraint, Entry, PartSetter, S, ValueType, paragraph, read, rsa, run};

// `/footnotes/footnote[N]` and `/endnotes/endnote[N]` (`FootnoteToNode`).
const fn note_run(name: &'static str, from: &'static str, setter: S) -> Entry<PartSetter> {
    let mut entry = run(name, from, setter);
    if matches!(setter, S::RunColor | S::RunUnderline) {
        entry.access = Access::Set(PartSetter::Run(setter));
    }
    entry.clear = false;
    entry
}

// Underline is settable, but a note's properties list it no more than
// before; a write still checks it through the internal projection.
const fn note_run_write_only(
    name: &'static str,
    from: &'static str,
    setter: S,
) -> Entry<PartSetter> {
    let mut entry = note_run(name, from, setter);
    entry.spec.access.get = false;
    entry
}

const fn note_slot(mut entry: Entry<PartSetter>) -> Entry<PartSetter> {
    entry.clear = false;
    entry.spec.access.get = false;
    entry
}

crate::registry::registry! {
    pub(crate) NOTE_PROPS, NOTE_REGISTRY: PartSetter {
    read("id", ValueType::Int),
    rsa("text", ValueType::Text, PartSetter::Text, Constraint::None),
    note_run("font", "font.latin", S::RunFontLatin),
    note_run("size", "size", S::RunSize),
    note_run("bold", "bold", S::RunBold),
    note_run("italic", "italic", S::RunItalic),
    note_run("color", "color", S::RunColor),
    note_run_write_only("underline", "underline", S::RunUnderline),
    note_slot(paragraph("direction", "direction", S::ParagraphDirection)),
    note_slot(paragraph("align", "align", S::ParagraphAlign)),
    note_slot(run("font.cs", "font.cs", S::RunFontComplexScript)),
    note_slot(run("font.ea", "font.ea", S::RunFontEastAsia)),
    note_slot(run("font.latin", "font.latin", S::RunFontLatin)),
    note_slot(run("bold.cs", "bold.cs", S::RunBoldComplexScript)),
    note_slot(run("italic.cs", "italic.cs", S::RunItalicComplexScript)),
    note_slot(run("size.cs", "size.cs", S::RunSizeComplexScript)),
    }
}
