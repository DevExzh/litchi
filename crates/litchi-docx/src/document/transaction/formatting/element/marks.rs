//! Inline range markers and absolute position tabs, in paragraph order.

use std::collections::HashMap;
use std::ops::Range;
use std::sync::Arc;

use litchi_core::{Position, xml::ReaderOrigin};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{NsReader, events::Event};

use super::super::{invalid, seed_namespaces};
use super::{
    Edit, ElementPath, ElementStep, Error, Refusal, Result, not_found, refusal, replace_range,
};
use crate::namespace::{is_wordprocessing_namespace, word_attribute_value};
use crate::picture_spans::with_attribute;

/// A paragraph marker or a tab within a run.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum Kind {
    /// End of a bookmark.
    BookmarkEnd,
    /// Start of an editing permission.
    PermStart,
    /// End of an editing permission.
    PermEnd,
    /// Absolute position tab in a run.
    Ptab,
}

/// Legal editor groups (`ST_EdGrp`).
pub const GROUPS: &[&str] = &[
    "none",
    "everyone",
    "administrators",
    "contributors",
    "editors",
    "owners",
    "current",
];
/// Legal position tab alignments (`ST_PTabAlignment`).
pub const ALIGNMENTS: &[&str] = &["left", "center", "right"];
/// Origins for a position tab (`ST_PTabRelativeTo`).
pub const BASES: &[&str] = &["margin", "indent"];
/// Position tab leaders (`ST_PTabLeader`).
pub const LEADERS: &[&str] = &["none", "dot", "hyphen", "middleDot", "underscore"];

impl Kind {
    fn local(self) -> &'static str {
        match self {
            Self::BookmarkEnd => "bookmarkEnd",
            Self::PermStart => "permStart",
            Self::PermEnd => "permEnd",
            Self::Ptab => "ptab",
        }
    }
}

// [MS-OE376] 2.1.363(a), 2.1.364(a) and 2.1.365 limit Word columns
// and permission ids to 32 bits. Edits use the nonnegative range.
fn check_number(value: i64) -> Result<i64> {
    if (0..=i64::from(i32::MAX)).contains(&value) {
        Ok(value)
    } else {
        Err(refusal(Refusal::MarkNumber))
    }
}

/// The attributes of an inline mark. Unspecified values stay unchanged on set.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct Properties {
    /// Identifier shared by the two range boundaries.
    pub id: Option<i64>,
    /// Bookmark start name used to resolve a missing identifier on insertion.
    pub name: Option<String>,
    /// Editing group allowed in the range.
    pub ed_grp: Option<String>,
    /// User allowed in the range.
    pub ed: Option<String>,
    /// First table column, zero based.
    pub col_first: Option<i64>,
    /// Last table column, zero based.
    pub col_last: Option<i64>,
    /// Position tab alignment.
    pub align: Option<String>,
    /// Tab positioning base.
    pub relative_to: Option<String>,
    /// Tab leader.
    pub leader: Option<String>,
}

/// A single edit, addressed by direct run on insertion and mark ordinal otherwise.
#[derive(Debug, Clone, Copy)]
#[non_exhaustive]
pub enum Change<'a> {
    /// Insert before this run or append to the paragraph.
    Insert(Option<Position>, &'a Properties),
    /// Change the supplied attributes of one mark.
    Set(Position, &'a Properties),
    /// Remove just this mark. A matching range boundary remains in place,
    /// so a later insertion can close or reopen the range around the same text.
    Remove(Position),
}

struct Span {
    start: usize,
    tag_end: usize,
    removal: Range<usize>,
    prefix: String,
    keys: Vec<(String, String)>,
    value: Properties,
}

// Only direct paragraph children and their direct runs are addressed. In
// particular, a text box in a drawing has its own paragraphs and ranges.
fn scan(xml: &[u8], inherited: &[(Option<Vec<u8>>, Vec<u8>)], kind: Kind) -> Result<Vec<Span>> {
    let mut reader = NsReader::from_reader(xml);
    seed_namespaces(&mut reader, inherited).map_err(|()| invalid("invalid paragraph namespace"))?;
    let mut spans: Vec<Span> = Vec::new();
    let mut depth = 0usize;
    let mut run = None;
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = reader
            .read_resolved_event()
            .map_err(|_| invalid("invalid paragraph XML"))?;
        let word = is_wordprocessing_namespace(&ns);
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Eof => break,
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if depth == 1
                    && let Some((open, content)) = run.take()
                    && let Some(span) = spans.last_mut()
                    && span.removal == (content..start)
                {
                    // Only take the run with its tab when it holds nothing else.
                    span.removal = open..reader.buffer_position() as usize;
                }
            },
            Event::Start(tag) | Event::Empty(tag) => {
                let local = tag.local_name();
                if depth == 1 && word && !empty && local.as_ref() == b"r" {
                    run = Some((start, reader.buffer_position() as usize));
                }
                let here = if kind == Kind::Ptab {
                    depth == 2 && run.is_some()
                } else {
                    depth == 1
                };
                if word && here && local.as_ref() == kind.local().as_bytes() {
                    let attr = |key: &[u8]| {
                        word_attribute_value(&tag, key, reader.decoder(), reader.resolver())
                    };
                    let number =
                        |key: &[u8]| attr(key).map(|v| v.and_then(|s| s.trim().parse().ok()));
                    let mut value = Properties::default();
                    if kind == Kind::Ptab {
                        value.align = attr(b"alignment")?;
                        value.relative_to = attr(b"relativeTo")?;
                        value.leader = attr(b"leader")?;
                    } else {
                        value.id = number(b"id")?;
                        if kind == Kind::PermStart {
                            value.ed_grp = attr(b"edGrp")?;
                            value.ed = attr(b"ed")?;
                            value.col_first = number(b"colFirst")?;
                            value.col_last = number(b"colLast")?;
                        }
                    }
                    let prefix = tag
                        .name()
                        .prefix()
                        .map(|p| String::from_utf8_lossy(p.into_inner()).into_owned())
                        .unwrap_or_default();
                    let mut keys = Vec::new();
                    for attr in tag.checked_attributes() {
                        let key = attr.map_err(|_| invalid("invalid mark attribute"))?.key;
                        let (ns, local) = reader.resolver().resolve_attribute(key);
                        if is_wordprocessing_namespace(&ns)
                            || matches!(ns, quick_xml::name::ResolveResult::Unbound)
                        {
                            keys.push((
                                String::from_utf8_lossy(local.as_ref()).into_owned(),
                                String::from_utf8_lossy(key.as_ref()).into_owned(),
                            ));
                        }
                    }
                    let tag_end = reader.buffer_position() as usize;
                    if !empty {
                        reader
                            .read_to_end(tag.name())
                            .map_err(|_| invalid("invalid inline marker"))?;
                    }
                    spans.push(Span {
                        prefix,
                        keys,
                        start,
                        tag_end,
                        removal: start..reader.buffer_position() as usize,
                        value,
                    });
                    continue;
                }
                if !empty {
                    depth += 1;
                }
            },
            _ => {},
        }
    }
    Ok(spans)
}

impl crate::Paragraph {
    /// Read direct paragraph markers or tabs in direct runs, in document order.
    ///
    /// # Errors
    /// Returns an error for invalid paragraph markup or namespace bindings.
    pub fn inline_marks(&self, kind: Kind) -> Result<Vec<Properties>> {
        let local = kind.local().as_bytes();
        if !self
            .xml_bytes()
            .windows(local.len())
            .any(|word| word == local)
        {
            return Ok(Vec::new());
        }
        Ok(scan(&self.self_contained_xml()?, &[], kind)?
            .into_iter()
            .map(|s| s.value)
            .collect())
    }
}

// The id identifies a range permission within the document (ECMA-376
// §17.13.7.2). Check starts in other stories, including nested text boxes.
// No insertion point means end markers in this part cannot pair with the new start.
pub(crate) fn check_part(xml: &[u8], props: &Properties, paragraph: &ElementPath) -> Result<()> {
    if xml
        .windows(b"permStart".len())
        .any(|word| word == b"permStart")
    {
        resolve_id(xml, None, Kind::PermStart, props).map_err(|e| at_paragraph(e, paragraph))?;
    }
    Ok(())
}

// ECMA-376 §17.13.6 and §17.13.7 pair boundaries by id in story order.
// Track ends even after the insertion point to prevent duplicate closes.
fn resolve_id(xml: &[u8], insertion: Option<usize>, kind: Kind, props: &Properties) -> Result<i64> {
    let offset = insertion.unwrap_or_default();
    let bookmark = kind == Kind::BookmarkEnd;
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let mut candidates = HashMap::new();
    if props.id.is_none() && (!bookmark || props.name.is_none()) {
        return Err(bad_value());
    }

    loop {
        let pos = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("invalid marker offset"))?;
        let (ns, event) = reader
            .read_resolved_event()
            .map_err(|_| invalid("invalid story XML"))?;
        let tag = match event {
            Event::Eof => break,
            Event::Start(tag)
                if insertion.is_some()
                    && is_wordprocessing_namespace(&ns)
                    && tag.local_name().as_ref() == b"txbxContent" =>
            {
                reader
                    .read_to_end(tag.name())
                    .map_err(|_| invalid("invalid text box XML"))?;
                continue;
            },
            Event::Start(tag) | Event::Empty(tag) if is_wordprocessing_namespace(&ns) => tag,
            _ => continue,
        };
        let start = match (bookmark, tag.local_name().as_ref()) {
            (true, b"bookmarkStart") | (false, b"permStart") => true,
            (true, b"bookmarkEnd") | (false, b"permEnd") => false,
            _ => continue,
        };
        let attr =
            |key: &[u8]| word_attribute_value(&tag, key, reader.decoder(), reader.resolver());
        let Some(id) = attr(b"id")?.and_then(|s| s.trim().parse::<i64>().ok()) else {
            continue;
        };
        if id < 0 || props.id.is_some_and(|wanted| wanted != id) {
            continue;
        }
        if kind == Kind::PermStart {
            if start {
                return Err(refusal(Refusal::DuplicatePermission));
            }
            if pos < offset {
                return Err(refusal(Refusal::PermissionOrder));
            }
            continue;
        }
        if !start && props.id.is_some() {
            return Err(refusal(Refusal::ClosedRange));
        }
        let matches = start
            && pos < offset
            && (props.id.is_some()
                || bookmark && props.name.is_some() && attr(b"name")? == props.name);
        // An id with two starts or an existing end is unavailable.
        candidates
            .entry(id)
            .and_modify(|pos| *pos = None)
            .or_insert(matches.then_some(pos));
    }
    if kind == Kind::PermStart {
        return props.id.ok_or_else(bad_value);
    }
    candidates
        .into_iter()
        .filter_map(|(id, pos)| Some((pos?, id)))
        .max()
        .map(|(_, id)| id)
        .ok_or_else(|| refusal(Refusal::MissingRangeStart))
}

fn at_paragraph(mut error: Error, paragraph: &ElementPath) -> Error {
    if let Error::Refused { position, .. } = &mut error
        && let Some(ElementStep::Paragraph(p)) = paragraph.steps().last()
    {
        *position = p.get();
    }
    error
}

fn bad_value() -> Error {
    refusal(Refusal::InvalidPropertyValue)
}

impl Properties {
    // ECMA-376 §17.13.7.2 requires both column bounds when either is supplied.
    fn check_columns(&self, old: &Self) -> Result<()> {
        if self.col_first.is_none() && self.col_last.is_none() {
            return Ok(());
        }
        match (
            self.col_first.or(old.col_first),
            self.col_last.or(old.col_last),
        ) {
            (Some(first), Some(last)) if first <= last => Ok(()),
            _ => Err(refusal(Refusal::PermissionColumns)),
        }
    }

    fn apply(
        &self,
        kind: Kind,
        mut tag: Vec<u8>,
        prefix: &str,
        keys: &[(String, String)],
        inserting: bool,
    ) -> Result<Vec<u8>> {
        let mut set = |key: &str, value: &str| -> Result<()> {
            let name = keys
                .iter()
                .find(|(local, _)| local == key)
                .map_or_else(|| format!("{prefix}:{key}"), |(_, name)| name.clone());
            if name.starts_with(':') {
                return Err(refusal(Refusal::MarkPrefix));
            }
            tag = with_attribute(&tag, &name, value).ok_or_else(bad_value)?;
            Ok(())
        };
        if self.name.is_some() && kind != Kind::BookmarkEnd {
            return Err(bad_value());
        }
        if self.id.is_some() && (!inserting || kind == Kind::Ptab) {
            return Err(bad_value());
        }
        if let Some(ed) = &self.ed {
            if kind != Kind::PermStart || ed.is_empty() {
                return Err(bad_value());
            }
            super::validate_authored_text(ed).map_err(super::refusal)?;
            crate::properties::validate_attribute_size(ed)?;
            set("ed", ed)?;
        }
        for (key, col) in [("colFirst", self.col_first), ("colLast", self.col_last)] {
            if let Some(col) = col {
                if kind != Kind::PermStart || col < 0 {
                    return Err(bad_value());
                }
                set(key, &col.to_string())?;
            }
        }
        // ECMA-376 §17.3.3.23 stores tab alignment in w:alignment.
        let tab = kind == Kind::Ptab && inserting;
        if tab && self.align.is_none() {
            return Err(bad_value());
        }
        for (key, value, allowed) in [
            ("edGrp", self.ed_grp.as_deref(), GROUPS),
            ("alignment", self.align.as_deref(), ALIGNMENTS),
            (
                "relativeTo",
                self.relative_to.as_deref().or(tab.then_some("margin")),
                BASES,
            ),
            (
                "leader",
                self.leader.as_deref().or(tab.then_some("none")),
                LEADERS,
            ),
        ] {
            if let Some(value) = value {
                let owner = if key == "edGrp" {
                    Kind::PermStart
                } else {
                    Kind::Ptab
                };
                if kind != owner || !allowed.contains(&value) {
                    return Err(bad_value());
                }
                set(key, value)?;
            }
        }
        Ok(tag)
    }
}

impl Edit {
    /// Insert, update or remove a paragraph mark and return its zero-based position.
    /// Removing a boundary leaves the other boundary and all intervening content intact.
    /// This tree pairs boundaries within its story.
    ///
    /// # Errors
    /// Refuses missing targets, invalid attributes and unpaired or duplicate ends.
    pub fn edit_inline_mark(
        &mut self,
        paragraph: &ElementPath,
        kind: Kind,
        change: Change<'_>,
    ) -> Result<Position> {
        self.change_mark(paragraph, kind, change)
            .map_err(|e| at_paragraph(e, paragraph))
    }

    fn change_mark(
        &mut self,
        paragraph: &ElementPath,
        kind: Kind,
        change: Change<'_>,
    ) -> Result<Position> {
        let (located, inherited) = self.element_with_scope(paragraph, b"p")?;
        let before = self.element_bytes(located)?;
        let spans = scan(&before, &inherited, kind)?;
        if let Change::Insert(_, props) | Change::Set(_, props) = change {
            for number in [props.id, props.col_first, props.col_last]
                .into_iter()
                .flatten()
            {
                check_number(number)?;
            }
        }
        let position = match change {
            Change::Set(pos, _) | Change::Remove(pos) => pos,
            Change::Insert(at, props) => {
                let offset = match at {
                    Some(run) => {
                        super::locate(
                            &self.projected,
                            paragraph.child(ElementStep::Run(run)).steps(),
                        )?
                        .start
                    },
                    None => located.end,
                };
                props.check_columns(&Properties::default())?;
                let id = if kind == Kind::Ptab {
                    None
                } else {
                    Some(check_number(resolve_id(
                        self.main_xml(),
                        Some(offset),
                        kind,
                        props,
                    )?)?)
                };
                let position = spans
                    .iter()
                    .filter(|s| located.start + s.start < offset)
                    .count();
                self.insert_run_markup_at(paragraph, at, |prefix| {
                    if prefix.is_empty() {
                        return Err(refusal(Refusal::MarkPrefix));
                    }
                    let mut mark = Vec::new();
                    super::open(&mut mark, prefix, kind.local());
                    if let Some(id) = id {
                        super::attribute(&mut mark, prefix, "id", &id.to_string());
                    }
                    mark.extend_from_slice(b"/>");
                    let qualifier = std::str::from_utf8(prefix).map_err(|_| bad_value())?;
                    let mark = props.apply(kind, mark, qualifier, &[], true)?;
                    if kind != Kind::Ptab {
                        return Ok(mark);
                    }
                    let mut run = Vec::new();
                    super::open(&mut run, prefix, "r");
                    run.push(b'>');
                    run.extend_from_slice(&mark);
                    super::close(&mut run, prefix, "r");
                    Ok(run)
                })?;
                return Ok(Position::new(position));
            },
        };
        let span = spans.get(position.get()).ok_or_else(not_found)?;
        let after = if let Change::Set(_, props) = change {
            if !matches!(kind, Kind::PermStart | Kind::Ptab) {
                return Err(bad_value());
            }
            props.check_columns(&span.value)?;
            let tag = props.apply(
                kind,
                before[span.start..span.tag_end].to_vec(),
                &span.prefix,
                &span.keys,
                false,
            )?;
            replace_range(&before, span.start, span.tag_end, &tag)?
        } else {
            replace_range(&before, span.removal.start, span.removal.end, &[])?
        };
        self.replace_element(paragraph, &before, &Arc::new(after))?;
        Ok(position)
    }
}
