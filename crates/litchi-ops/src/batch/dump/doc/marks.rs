//! Replay what stands between the runs of DOC text: fields, hyperlinks,
//! notes and page breaks. The text before the first of them is written with
//! the paragraphs of the body. The rest of the paragraph, the notes, and the
//! headers and footers follow it in reading order.
use super::super::{Command, Doc, ElementKind, doc_layout, paragraph_excluded};
use super::pictures::Plan;
use super::runs::{Fonts, properties, record_fonts};
use super::{Key, Node, Out, PropValue, Props, SemanticLimits, warn};
use crate::batch::BatchItem;
use crate::error::Result;
use crate::format::doc::marks as read;
use litchi_doc::FieldText;
use std::collections::HashMap;

/// Text that takes no place in a `text` value.
const MARKS: [char; 12] = [
    '\u{1}', '\u{2}', '\u{5}', '\u{8}', '\u{b}', '\u{c}', '\u{e}', '\u{13}', '\u{14}', '\u{15}',
    '\u{1e}', '\u{1f}',
];

/// What the replay leaves out, each named once.
const FIELD: u8 = 1;
const LOOK: u8 = 2;
const OBJECT: u8 = 4;
pub(super) const DRAWINGS: &str = "dump skipped DOC drawings in the text";
const NOTE: u8 = 8;
const SECTION: u8 = 16;
const CONTENTS: u8 = 32;

const LOST: [(u8, &str); 6] = [
    (
        FIELD,
        "dump writes the text of DOC fields that hold or cross other content without their instructions",
    ),
    (
        LOOK,
        "dump skipped formatting of DOC fields that differs from the text before them",
    ),
    (OBJECT, DRAWINGS),
    (
        NOTE,
        "dump skipped DOC notes with a mark of their own or outside the body paragraphs",
    ),
    (
        SECTION,
        "dump skipped DOC section settings or stories that cannot be replayed",
    ),
    (
        CONTENTS,
        "dump writes DOC tables of contents without their entries; refresh the replayed file",
    ),
];

/// A note of the source: its reference, and the command that adds it.
struct Note {
    at: u32,
    endnote: bool,
    /// The index of the command and the number of the note on replay.
    added: Option<(usize, usize)>,
}

#[derive(Default)]
struct Source {
    fields: HashMap<u32, FieldText>,
    notes: Vec<Note>,
}

type Slots = Vec<(usize, &'static str)>;

#[derive(Default)]
pub(in crate::batch::dump) struct Marks {
    pub(in crate::batch::dump) tables: super::tables::Tables,
    /// The replay of a first dump was too large.
    pub(in crate::batch::dump) skip: bool,
    /// How many section breaks to write. Text runs on over the others.
    pub(in crate::batch::dump) sections: usize,
    pub(in crate::batch::dump) lead: Option<Lead>,
    items: Vec<BatchItem<'static>>,
    paragraphs: super::paragraphs::Paragraphs,
    anchors: super::comments::Anchors,
    /// Whether the source stores headers or footers for first and for even
    /// pages and does not show them.
    unused: [bool; 2],
    breaks: usize,
    hidden_titles: Vec<usize>,
    slots: [Option<Slots>; 2],
    /// Read with the first paragraph that has marks.
    source: Option<Source>,
    /// The paragraph index and the instruction of each table of contents.
    contents: Vec<(usize, String)>,
    /// The end of the table of contents being skipped.
    until: u32,
    lost: u8,
    pub(in crate::batch::dump) header_drawings: bool,
}

enum Piece {
    Text(String, Props<'static>, Fonts),
    Add(&'static str, Props<'static>),
    Note(usize),
}

/// The text of a paragraph on replay before its first mark.
#[derive(Default)]
pub(in crate::batch::dump) struct Lead {
    pub(in crate::batch::dump) text: String,
    props: Props<'static>,
    fonts: Fonts,
}

pub(super) fn add(
    items: &mut Vec<BatchItem<'static>>,
    parent: &str,
    kind: &'static str,
    props: Props<'static>,
) {
    let mut item = BatchItem::new("add");
    item.parent = Some(parent.to_owned().into());
    item.kind = Some(kind.into());
    item.props = Some(props);
    items.push(item);
}

fn set(items: &mut Vec<BatchItem<'static>>, path: String, props: Props<'static>) {
    if props.is_empty() {
        return;
    }
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(props);
    items.push(item);
}

fn text(value: impl Into<PropValue<'static>>) -> Props<'static> {
    Props::new().with(Key::wire("text"), value.into())
}

/// The font of each script by its own key. Only the first run of a body
/// paragraph takes the list of all of them.
fn scripts(mut props: Props<'static>) -> Props<'static> {
    let mut fonts = Vec::new();
    props.retain(&mut |_, value| match value {
        PropValue::List(names) => {
            fonts = std::mem::take(names).into();
            false
        },
        _ => true,
    });
    let keys = ["font.ascii", "font.ea", "font.hAnsi", "font.cs"];
    for (key, name) in keys.into_iter().zip(fonts.into_iter().skip(1)) {
        if !name.is_empty() {
            props.push(Key::wire(key), name);
        }
    }
    props
}

/// Characters that a `text` value can hold, as Word shows them.
fn plain(c: char) -> Option<char> {
    match c {
        '\u{1e}' => Some('\u{2011}'),
        '\u{1f}' => Some('\u{ad}'),
        '\n' | '\r' => Some('\u{b}'),
        '\t' | '\u{b}' => Some(c),
        _ => (!c.is_control()).then_some(c),
    }
}

impl Source {
    fn read(doc: &crate::format::doc::Doc) -> Result<Self> {
        let reader = doc.reader()?;
        let mut source = Self {
            fields: read::outer_fields(doc)?,
            notes: Vec::new(),
        };
        for (endnote, notes) in [(false, reader.footnotes()?), (true, reader.endnotes()?)] {
            source.notes.extend(notes.iter().map(|note| Note {
                at: note.reference_position,
                endnote,
                added: None,
            }));
        }
        Ok(source)
    }
}

/// Whether a paragraph of the main story belongs to a table of contents,
/// which is written on its own. For another paragraph with marks, keep the
/// text before the first of them for the command that writes the paragraph.
pub(in crate::batch::dump) fn covers(
    out: &mut Out,
    paragraph: &crate::format::doc::Node<'_>,
    path: &str,
    index: usize,
    styles: &[String],
) -> Result<bool> {
    let Some(native) = paragraph.native_paragraph()? else {
        return Ok(false);
    };
    let content = native.text()?;
    let until = out.doc_marks.until;
    if paragraph.doc().parsed().comment_count() != 0
        && (until == 0 || native.cp_range().is_some_and(|r| r.start() > until))
    {
        out.doc_marks
            .anchors
            .record(paragraph.doc(), content, native.content_cp_range(), index);
    }
    if until == 0 && !content.contains(MARKS) {
        return Ok(false);
    }
    let start = native.cp_range().map_or(0, |range| range.start());
    if start <= until && until != 0 {
        return Ok(true);
    }
    out.doc_marks.until = 0;
    if !content.contains(MARKS) {
        return Ok(false);
    }
    if out.doc_marks.skip {
        out.doc_marks
            .tables
            .locations
            .record(path, content.matches('\u{1}').count());
        let current = paragraph.paragraph_text()?.unwrap_or_default();
        let text = read::result_text(&current);
        out.doc_marks.lead = Some(Lead {
            // Line breaks are commands of their own.
            text: text.replace('\n', " "),
            ..Lead::default()
        });
        return Ok(false);
    }
    let source = match out.doc_marks.source.take() {
        Some(source) => source,
        None => Source::read(paragraph.doc())?,
    };
    if let Some(field) = source.fields.get(&start)
        && read::keyword(&field.instruction).as_deref() == Some("TOC")
    {
        out.doc_marks
            .contents
            .push((index, read::visible(&field.instruction).into_owned()));
        out.doc_marks.until = field.field.end_cp;
        out.doc_marks.lost |= CONTENTS;
        out.doc_marks.source = Some(source);
        return Ok(true);
    }
    let pieces = pieces(out, paragraph, path, styles, &source);
    out.doc_marks.source = Some(source);
    let mut pieces = pieces?.into_iter().peekable();
    let lead = match pieces.next_if(|piece| matches!(piece, Piece::Text(..))) {
        Some(Piece::Text(text, props, fonts)) => Lead { text, props, fonts },
        _ => Lead::default(),
    };
    write(out, path, pieces);
    out.doc_marks.lead = Some(lead);
    Ok(false)
}

pub(in crate::batch::dump) fn paragraph_end(
    out: &mut Out,
    path: &str,
    props: Props<'static>,
) -> Props<'static> {
    if out.format == litchi_core::FileFormat::Doc && path.starts_with("/body/p[") {
        out.doc_marks.paragraphs.collect(path, 0, props)
    } else {
        props
    }
}

/// Format the first run of a paragraph, whose text the caller has written.
pub(in crate::batch::dump) fn format(out: &mut Out, path: &str, lead: Lead) {
    if !lead.text.is_empty() {
        record_fonts(out, &lead.props, &lead.fonts);
        out.set(&format!("{path}/r[1]"), lead.props);
    }
}

fn write(out: &mut Out, path: &str, pieces: impl Iterator<Item = Piece>) {
    for piece in pieces {
        match piece {
            Piece::Text(content, props, fonts) => {
                record_fonts(out, &props, &fonts);
                let mut all = text(content);
                all.extend(scripts(props));
                add(&mut out.doc_marks.items, path, "run", all);
            },
            Piece::Add(kind, props) => add(&mut out.doc_marks.items, path, kind, props),
            Piece::Note(index) => {
                let marks = &mut out.doc_marks;
                let Some(source) = &mut marks.source else {
                    continue;
                };
                let endnote = source.notes[index].endnote;
                let number = source
                    .notes
                    .iter()
                    .filter(|note| note.endnote == endnote && note.added.is_some())
                    .count()
                    + 1;
                source.notes[index].added = Some((marks.items.len(), number));
                let kind = if endnote { "endnote" } else { "footnote" };
                add(&mut marks.items, path, kind, text(""));
            },
        }
    }
}

/// A paragraph in the order of its text: runs that differ in formatting, and
/// the marks between them.
fn pieces(
    out: &mut Out,
    paragraph: &crate::format::doc::Node<'_>,
    path: &str,
    styles: &[String],
    source: &Source,
) -> Result<Vec<Piece>> {
    let mut pieces = Vec::new();
    // The field whose end is still to come, and its result as text.
    let mut open: Option<(u32, FieldText, Option<Props<'static>>)> = None;
    // Whether each field without a command of its own is at its instruction.
    let mut nested: Vec<bool> = Vec::new();
    let parent = Node::Doc(paragraph.clone());
    for child in super::super::children(&parent) {
        let child = child?;
        let Node::Doc(node) = &child else { continue };
        let Some(run) = node.run() else {
            out.skip(&child);
            continue;
        };
        let mut at = run.cp_range().map_or(0, |range| range.start());
        let content = run.text()?;
        let shown = content.chars().any(|c| plain(c).is_some());
        let hidden = nested.iter().any(|&instruction| instruction);
        let (props, fonts) = if shown && !hidden {
            properties(out, &parent, &child, path, styles)?
        } else {
            (Props::new(), [None; 5])
        };
        // The number of pieces when the last one is text of this run.
        let mut own_text = 0;
        for c in content.chars() {
            let cp = at;
            at += c.len_utf16() as u32;
            if let Some((end, field, look)) = &mut open {
                if cp > field.field.separator_cp.unwrap_or(*end) && cp < *end && look.is_none() {
                    *look = Some(props.clone());
                }
                if cp == *end
                    && let Some((_, field, look)) = open.take()
                {
                    let (piece, same) = command(&field, look.unwrap_or_default(), &pieces);
                    if !same {
                        out.doc_marks.lost |= LOOK;
                    }
                    pieces.push(piece);
                }
                continue;
            }
            match c {
                '\u{13}' => {
                    let field = source.fields.get(&cp);
                    let simple = field.filter(|field| {
                        let clear = |text: &str| {
                            !text.contains(|c| c != '\u{b}' && MARKS.contains(&c) || c == '\r')
                        };
                        clear(&read::visible(&field.instruction))
                            && !field.instruction.contains('\u{13}')
                            && !read::visible(&field.instruction).trim().is_empty()
                            && field.result.as_deref().is_none_or(clear)
                    });
                    match simple {
                        Some(field) if nested.is_empty() => {
                            open = Some((field.field.end_cp, field.clone(), None));
                        },
                        _ => {
                            out.doc_marks.lost |= FIELD;
                            nested.push(true);
                        },
                    }
                },
                '\u{14}' => {
                    if let Some(instruction) = nested.last_mut() {
                        *instruction = false;
                    }
                },
                '\u{15}' => {
                    nested.pop();
                },
                _ if nested.iter().any(|&instruction| instruction) => {},
                '\u{b}' | '\u{c}' | '\u{e}' => {
                    if c == '\u{c}' && read::ends_section(paragraph.doc(), cp)? {
                        let marks = &mut out.doc_marks;
                        let doc = paragraph.doc();
                        if marks.breaks < marks.sections
                            && path.starts_with("/body/p[")
                            && doc
                                .parsed()
                                .sections()
                                .get(marks.breaks)
                                .is_some_and(|s| s.end_cp == cp + 1)
                        {
                            let (props, lost) =
                                crate::format::doc::replay_section(doc, marks.breaks);
                            marks.breaks += 1;
                            if lost {
                                marks.lost |= SECTION;
                            }
                            pieces.push(Piece::Add("section", props));
                        } else {
                            marks.lost |= SECTION;
                        }
                    } else {
                        let kind = match c {
                            '\u{b}' => "line",
                            '\u{c}' => "page",
                            _ => "column",
                        };
                        pieces.push(Piece::Add(
                            "break",
                            Props::new().with(Key::wire("type"), kind),
                        ));
                    }
                },
                '\u{2}' => {
                    if let Some(index) = source.notes.iter().position(|note| note.at == cp) {
                        pieces.push(Piece::Note(index));
                    }
                },
                '\u{1}' if run.has_image() => {
                    out.doc_marks.tables.locations.record(path, 1);
                    if !nested.is_empty() {
                        continue;
                    }
                    if let Plan::Without(count) = &mut out.doc_marks.tables.plan {
                        *count += 1;
                        continue;
                    }
                    if let Some(props) = out
                        .doc_marks
                        .tables
                        .pictures
                        .props(paragraph.doc().parsed(), run)
                    {
                        pieces.push(Piece::Add("picture", props));
                    }
                },
                '\u{5}' => {},
                '\u{8}' if path.starts_with("/header[") => out.doc_marks.header_drawings = true,
                '\u{1}' | '\u{8}' => out.doc_marks.lost |= OBJECT,
                _ => {
                    let Some(c) = plain(c) else { continue };
                    let same = pieces.len() == own_text;
                    match pieces.last_mut() {
                        Some(Piece::Text(text, last, used))
                            if same || *last == props && *used == fonts =>
                        {
                            text.push(c);
                        },
                        _ => {
                            let mut own = props.clone();
                            if let Some(Piece::Text(_, last, _)) = preceding(&pieces)
                                && !switch_off(&mut own, last)
                            {
                                out.doc_marks.lost |= LOOK;
                            }
                            pieces.push(Piece::Text(c.to_string(), own, fonts));
                        },
                    }
                    own_text = pieces.len();
                },
            }
        }
    }
    Ok(pieces)
}

// Pictures may be cut to fit the replay budget. Format the following
// text relative to the run that would then precede it.
fn preceding(pieces: &[Piece]) -> Option<&Piece> {
    pieces
        .iter()
        .rev()
        .find(|p| !matches!(p, Piece::Add("picture", _)))
}

/// New text takes over the formatting of the text before it. Switch off what
/// only that has, and return whether this was possible.
fn switch_off(props: &mut Props<'static>, before: &Props<'static>) -> bool {
    let mut all = true;
    for (key, value) in before.iter() {
        if props.iter().any(|(own, _)| own == key) {
            continue;
        }
        let off = match (key.as_str(), value) {
            (_, PropValue::Bool(true)) => PropValue::Bool(false),
            (_, PropValue::Bool(false)) => continue,
            ("color", _) => "auto".into(),
            ("underline" | "highlight", _) => "none".into(),
            _ => {
                all = false;
                continue;
            },
        };
        props.push(key.clone(), off);
    }
    all
}

/// The command for a field and whether it keeps the formatting `look` of its
/// result.
fn command(field: &FieldText, look: Props<'static>, before: &[Piece]) -> (Piece, bool) {
    let shown: String = field
        .result
        .as_deref()
        .unwrap_or_default()
        .chars()
        .filter_map(plain)
        .collect();
    let own = |key: &str| look.iter().any(|(own, _)| own == key);
    if let Some(link) = field.hyperlink_field()
        && !shown.is_empty()
        && ["color", "underline", "rStyle"].into_iter().any(own)
        && link.target_frame().is_none()
        && (link.external_target().is_some() != link.bookmark().is_some())
    {
        let mut props = text(shown);
        for (key, value) in [
            ("url", link.external_target()),
            ("anchor", link.bookmark()),
            ("tooltip", link.screen_tip()),
        ] {
            if let Some(value) = value {
                props.push(Key::wire(key), value.to_owned());
            }
        }
        let mut same = true;
        for (key, value) in look {
            let known = matches!(
                key.as_str(),
                "font" | "size" | "bold" | "italic" | "color" | "underline" | "rStyle"
            ) && !matches!(value, PropValue::List(_));
            if known {
                props.push(key, value);
            } else {
                same = false;
            }
        }
        return (Piece::Add("hyperlink", props), same);
    }
    let same = shown.is_empty()
        || match preceding(before) {
            Some(Piece::Text(_, last, _)) => *last == look,
            _ => look.is_empty(),
        };
    let mut props = Props::new()
        .with(
            Key::wire("instruction"),
            read::visible(&field.instruction).trim().to_owned(),
        )
        .with(Key::wire("text"), shown);
    if field.field.end_flags.locked {
        props.push(Key::wire("fldLock"), true);
    }
    (Piece::Add("field", props), same)
}

/// Write a header, a footer or a note of the source.
pub(in crate::batch::dump) fn story(out: &mut Out, node: &Node<'_>, doc: &Doc) -> Result<()> {
    let Node::Doc(story) = node else {
        return Ok(());
    };
    if out.doc_marks.skip {
        out.doc_marks.tables.locations.omitted(story);
        return Ok(());
    }
    let kind = node.kind().as_str();
    let index = story.own_position().map_or(0, litchi_core::Position::get);
    let note = matches!(kind, "footnote" | "endnote");
    let (item, number) = if note {
        let added = out.doc_marks.source.as_ref().and_then(|source| {
            source
                .notes
                .iter()
                .filter(|note| note.endnote == (kind == "endnote"))
                .nth(index)?
                .added
        });
        match added {
            Some(added) => added,
            None => {
                out.doc_marks.lost |= NOTE;
                out.doc_marks.tables.locations.omitted(story);
                return Ok(());
            },
        }
    } else {
        let cache = &mut out.doc_marks.slots[usize::from(kind == "header")];
        let slots = match cache {
            Some(slots) => slots,
            None => cache.insert(crate::format::doc::header_slots(
                story.doc(),
                kind == "header",
            )?),
        };
        let Some((section, name)) = slots.get(index) else {
            out.doc_marks.tables.locations.omitted(story);
            return Ok(());
        };
        if *section > out.doc_marks.breaks {
            out.doc_marks.lost |= SECTION;
            out.doc_marks.tables.locations.omitted(story);
            return Ok(());
        }
        let props = Props::new().with(Key::wire("type"), *name);
        let item = out.doc_marks.items.len();
        let kind = if kind == "header" { "header" } else { "footer" };
        let parent = if out.doc_marks.breaks == 0 {
            "/".to_owned()
        } else {
            format!("/section[{}]", section + 1)
        };
        add(&mut out.doc_marks.items, &parent, kind, props);
        let [first, even] = read::page_switches(story.doc(), *section);
        // Adding one makes its pages differ, which the source may not do.
        match *name {
            "first" if !first && *section != 0 => out.doc_marks.hidden_titles.push(*section),
            "first" if !first => out.doc_marks.unused[0] = true,
            "even" if !even => out.doc_marks.unused[1] = true,
            _ => {},
        }
        // The first section has the first ones of the document.
        (item, index + 1)
    };
    let path = format!("/{kind}[{number}]");
    let mut paragraphs = super::super::children(node).collect::<Result<Vec<_>>>()?;
    if !note && paragraphs.len() > 1 {
        // The mark that ends a header or footer.
        paragraphs.pop();
    }
    for (at, paragraph) in paragraphs.iter().enumerate() {
        let Node::Doc(native) = paragraph else {
            continue;
        };
        let place = format!("{path}/p[{}]", at + 1);
        let source = match out.doc_marks.source.take() {
            Some(source) => source,
            None => Source::read(native.doc())?,
        };
        let pieces = pieces(out, native, &place, &doc.styles, &source);
        out.doc_marks.source = Some(source);
        let pieces = pieces?;
        let mut pieces = pieces.into_iter().peekable();
        let lead = pieces.next_if(|piece| matches!(piece, Piece::Text(..)));
        let (content, props) = match lead {
            Some(Piece::Text(content, props, fonts)) => {
                record_fonts(out, &props, &fonts);
                (content, props)
            },
            _ => (String::new(), Props::new()),
        };
        if at == 0 {
            if let Some(item) = out.doc_marks.items.get_mut(item) {
                let known = item.props.take().unwrap_or_default();
                let mut all: Props<'_> =
                    known.into_iter().filter(|(key, _)| key != "text").collect();
                all.push(Key::wire("text"), content);
                item.props = Some(all);
            }
        } else {
            add(&mut out.doc_marks.items, &path, "paragraph", text(content));
        }
        if let Some(binding) = native.list_binding()? {
            out.doc_lists.record(&place, binding);
        }
        let layout = out.props(
            paragraph,
            ElementKind::Paragraph,
            Command::Set,
            paragraph_excluded(out),
        )?;
        let layout = out
            .known_styles(paragraph, layout, &doc.styles)
            .into_iter()
            .filter(|(key, value)| {
                !doc_layout(key.as_str()) || doc.paragraph_defaults.get(key.clone()) != Some(value)
            })
            .collect();
        let layout = out
            .doc_marks
            .paragraphs
            .collect(&place, out.doc_marks.items.len(), layout);
        set(&mut out.doc_marks.items, place.clone(), layout);
        // The number of a note is a run before its text.
        let run = if note && at == 0 { 2 } else { 1 };
        set(
            &mut out.doc_marks.items,
            format!("{place}/r[{run}]"),
            scripts(props),
        );
        write(out, &place, pieces);
    }
    Ok(())
}

pub(super) fn final_layout(out: &mut Out, doc: &crate::format::doc::Doc) {
    let marks = &mut out.doc_marks;
    if marks.breaks + 1 != doc.parsed().sections().len() {
        marks.lost |= SECTION;
        return;
    }
    // Word can retain dimensions independent of the orientation flag.
    // Restore that flag with set when add would rotate the paper.
    for (i, section) in doc.parsed().sections()[..marks.breaks].iter().enumerate() {
        let page = &section.page;
        let landscape = page.orientation == litchi_doc::section::PageOrientation::Landscape;
        if page.width_twips != page.height_twips
            && (page.width_twips > page.height_twips) != landscape
        {
            let props = Props::new().with(
                Key::wire("orientation"),
                if landscape { "landscape" } else { "portrait" },
            );
            set(&mut marks.items, format!("/section[{}]", i + 1), props);
        }
    }
    let (props, skipped) = crate::format::doc::replay_section(doc, marks.breaks);
    if skipped {
        marks.lost |= SECTION;
    }
    set(
        &mut marks.items,
        format!("/section[{}]", marks.breaks + 1),
        props,
    );
}

// An appended break already creates the next empty paragraph. When the
// document ends with those paragraphs, use the grouped body insertion so
// replay keeps one pair of snapshots for the entire run of breaks.
pub(in crate::batch::dump) fn group_trailing_breaks(out: &mut Out) {
    let body = &mut out.items;
    let marks = &mut out.doc_marks;
    let count = marks.breaks;
    if count < 2 || count >= body.len() || count > marks.items.len() {
        return;
    }
    let keep = body.len() - count;
    let paragraph = |item: &BatchItem<'_>| {
        item.parent.as_deref() == Some("/body") && item.kind.as_deref() == Some("paragraph")
    };
    if !body[keep..]
        .iter()
        .all(|item| paragraph(item) && item.props.is_none())
    {
        return;
    }
    // A fresh DOC contains one paragraph before the first add.
    let first = 2 + body[..keep].iter().filter(|item| paragraph(item)).count();
    let breaks = &mut marks.items[..count];
    for (i, item) in breaks.iter().enumerate() {
        if item.kind.as_deref() != Some("section")
            || item.parent.as_deref() != Some(&format!("/body/p[{}]", first + i))
        {
            return;
        }
    }
    body.truncate(keep);
    for item in breaks {
        item.parent = Some("/body".into());
    }
}

/// Add the commands to the dump. Without sections, return whether they fit in
/// its replay. One with sections is tried by [`super::limits`] instead.
pub(in crate::batch::dump) fn finish(out: &mut Out, doc: &crate::format::doc::Doc) -> bool {
    let mut marks = std::mem::take(&mut out.doc_marks);
    out.doc_marks.tables.locations = std::mem::take(&mut marks.tables.locations);
    out.doc_marks.tables.plan = marks.tables.plan;
    out.doc_marks.header_drawings = marks.header_drawings && marks.lost & OBJECT == 0;
    if marks.skip {
        if doc.parsed().comment_count() != 0 {
            super::comments::skipped(
                out,
                doc.parsed().comment_count(),
                &[1, 2, 3],
                "because the body could not be restored",
            );
        }
        warn(
            out,
            "dump skipped DOC fields, links, notes, paragraph marks, breaks, headers and footers, which cannot replay with this body",
        );
        return true;
    }
    let mut stories = marks.items;
    let appended = stories
        .iter()
        .take_while(|item| {
            item.parent.as_deref() == Some("/body") && item.kind.as_deref() == Some("section")
        })
        .count();
    let off = |key| Props::new().with(Key::wire(key), false);
    if marks.unused[0] {
        set(&mut stories, "/section[1]".to_owned(), off("titlePage"));
    }
    if marks.unused[1] {
        set(&mut stories, "/".to_owned(), off("evenAndOddHeaders"));
    }
    for id in marks.hidden_titles {
        set(
            &mut stories,
            format!("/section[{}]", id + 1),
            off("titlePage"),
        );
    }
    // The last first, so that none moves a paragraph that is named later.
    let has_contents = !marks.contents.is_empty();
    for (index, instruction) in marks.contents.into_iter().rev() {
        let props = Props::new()
            .with(Key::wire("instruction"), instruction.trim().to_owned())
            .with(Key::wire("text"), crate::format::doc::CONTENTS_PLACEHOLDER);
        add(&mut stories, "/body", "field", props);
        if let Some(item) = stories.last_mut() {
            item.index = i32::try_from(index).ok();
        }
    }
    let start = out.items.len();
    let checked = marks.breaks == 0 && !stories.is_empty();
    out.items.append(&mut stories);
    let limits = SemanticLimits::default();
    if checked
        && (out.items.len() > limits.max_operations()
            || super::estimated_history(out, &Props::new(), &limits) > limits.max_snapshot_bytes())
    {
        if marks.tables.pictures.any() {
            out.doc_marks.tables.plan = Plan::Retry;
            return true;
        }
        return false;
    }
    marks.paragraphs.emit(out, start, appended);
    let pictures = marks.tables.pictures.any();
    let check = marks.tables.finish(out);
    if doc.parsed().comment_count() != 0 && out.doc_marks.tables.plan != Plan::Retry {
        if has_contents || appended != 0 || marks.breaks + 1 != doc.parsed().sections().len().max(1)
        {
            super::comments::skipped(
                out,
                doc.parsed().comment_count(),
                &[1, 2, 3],
                "because the body paragraph positions changed",
            );
        } else {
            marks.anchors.emit(doc, out, pictures);
        }
    }
    if pictures && out.doc_marks.tables.plan != Plan::Retry {
        let comments = out
            .items
            .last()
            .is_some_and(|i| i.kind.as_deref() == Some("comment"));
        if check || comments && !super::limits::certainly_fits(&out.items) {
            out.doc_marks.tables.plan = if super::pictures::all_fit(out) {
                Plan::Checked
            } else {
                Plan::Retry
            };
        }
    }
    for (bit, message) in LOST {
        if marks.lost & bit != 0 || bit == OBJECT && marks.header_drawings {
            warn(out, message);
        }
    }
    true
}
