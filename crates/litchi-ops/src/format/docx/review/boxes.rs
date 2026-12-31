//! Review the two stories Word stores for one text box as a unit.

use super::{Arc, Code, HashMap, R, Range, Result, bad_xml, bulk, splice, unsupported, word};
use litchi_core::xml::ReaderOrigin;
use litchi_docx::{SemanticLimits, revision::Revision};
use litchi_ooxml_common::{mce, private::in_scope_declarations};
use quick_xml::{
    NsReader,
    events::{
        BytesStart, Event,
        attributes::{AttrError, Attribute},
    },
    name::ResolveResult,
};

pub(super) fn possible(xml: &[u8], records: &[Revision]) -> bool {
    records.iter().any(Revision::touches_text_box)
        && memchr::memmem::find(xml, b"AlternateContent").is_some()
}

// Use the same branch selection as get/query. Even identical revision IDs
// can occur in both branches, or in a neighbouring paragraph.
pub(super) fn active(xml: &[u8], raw: &[Revision]) -> Result<Vec<u32>> {
    let origin = ReaderOrigin::of(xml);
    let offsets = raw
        .iter()
        .map(|r| {
            r.source_offset()
                .and_then(|n| origin.offset(n as u64))
                .and_then(|n| u32::try_from(n).ok())
                .ok_or_else(|| unsupported("the tracked revision has no source position"))
        })
        .collect::<Result<Vec<_>>>()?;
    mce::active_offsets(
        xml,
        &offsets,
        &litchi_docx::parts::document_part::visible_document_capabilities(),
        &Default::default(),
    )
    .map_err(|e| litchi_docx::Error::from(e).into())
}

pub(in crate::format::docx) struct Story {
    pub span: Range<usize>,
    pub xml: Arc<Vec<u8>>,
    head: usize,
    tail: usize,
}

impl Story {
    // The existing reviewer accepts a stand-alone Word story. Give it
    // exactly the bindings at txbxContent and publish only the interior.
    pub(in crate::format::docx) fn read(
        reader: &mut NsReader<&[u8]>,
        tag: &BytesStart<'_>,
        source: &[u8],
        empty: bool,
        writing: bool,
    ) -> Result<Self> {
        let scope =
            mce::InScopeNamespaces::from_declarations(in_scope_declarations(reader.resolver()));
        let qname = tag.name();
        let prefix = &qname.as_ref()[..qname.as_ref().len() - tag.local_name().as_ref().len()];
        let name = [
            prefix,
            if writing {
                b"document".as_slice()
            } else {
                b"hdr"
            },
        ]
        .concat();
        let header = [b"<".as_slice(), &name, b">"].concat();
        let mut xml = scope
            .make_self_contained(&header, &Default::default())
            .map_err(litchi_docx::Error::from)?
            .into_owned();
        if writing {
            xml.extend_from_slice(&[b"<".as_slice(), prefix, b"body>"].concat());
        }
        let head = xml.len();
        let span = if empty {
            reader.buffer_position()..reader.buffer_position()
        } else {
            reader.read_to_end(tag.name()).map_err(bad_xml)?
        };
        let bom = ReaderOrigin::of(source).skipped();
        let span = span.start as usize + bom..span.end as usize + bom;
        xml.extend_from_slice(&source[span.clone()]);
        let tail = xml.len();
        if writing {
            xml.extend_from_slice(&[b"</".as_slice(), prefix, b"body>"].concat());
        }
        xml.extend_from_slice(b"</");
        xml.extend_from_slice(&name);
        xml.push(b'>');
        let tail = xml.len() - tail;
        Ok(Self {
            span,
            xml: Arc::new(xml),
            head,
            tail,
        })
    }

    pub(in crate::format::docx) fn interior<'a>(&self, result: &'a [u8]) -> Result<&'a [u8]> {
        if result.len() < self.head + self.tail
            || !result.starts_with(&self.xml[..self.head])
            || !result.ends_with(&self.xml[self.xml.len() - self.tail..])
        {
            return Err(unsupported("the edit crossed a story boundary"));
        }
        Ok(&result[self.head..result.len() - self.tail])
    }

    fn original(&self, at: usize) -> usize {
        self.span.start + (at - self.head)
    }
}

// Compare both stories in lockstep. Word renumbers change IDs and omits
// editing-session and paragraph identifiers in the VML copy. Keep the
// original spelling of each copy when applying the resulting selections.
fn attributes<'a>(
    tag: &'a BytesStart<'_>,
    range: bool,
    redundant_space: bool,
) -> impl Iterator<Item = std::result::Result<Attribute<'a>, AttrError>> {
    let declares_word = tag.name().prefix().is_some_and(|p| p.into_inner() == b"w");
    let name = tag.local_name();
    let marker = matches!(
        name.as_ref(),
        b"ins" | b"del" | b"moveFrom" | b"moveTo" | b"cellIns" | b"cellDel" | b"cellMerge"
    ) || name.as_ref().ends_with(b"Change");
    tag.attributes()
        .with_checks(false)
        .clone()
        .filter(move |a| {
            !a.as_ref().is_ok_and(|a| {
                let k = a.key.as_ref();
                (marker || range)
                    && a.key.local_name().as_ref() == b"id"
                    && a.key.prefix() == tag.name().prefix()
                    || redundant_space && k == b"xml:space" && a.value.as_ref() == b"preserve"
                    || declares_word && k == b"xmlns:w"
                    || k.starts_with(b"w:rsid")
                    || matches!(k, b"w14:paraId" | b"w14:textId")
            })
        })
}

// Word numbers the range endpoints independently in each branch. Preserve
// their pairing even for crossing ranges and repeated names in other families.
#[derive(Default)]
struct Ranges {
    left: HashMap<(Vec<u8>, String), Option<String>>,
    right: std::collections::HashSet<(Vec<u8>, String)>,
}

impl Ranges {
    fn same(&mut self, a: &BytesStart<'_>, b: &BytesStart<'_>, is_word: bool, rest: &[u8]) -> bool {
        let local = a.local_name();
        let name = local.as_ref();
        let range = is_word
            && name != b"proofErr"
            && litchi_docx::revision::authoring::is_paragraph_anchor(name);
        // Word can omit xml:space when both ends are literal, non-space
        // characters. Keep the attribute significant at a reference or CDATA.
        let plain = |c: &u8| !c.is_ascii_whitespace() && !matches!(c, b'&' | b';');
        let redundant = is_word
            && matches!(name, b"t" | b"delText" | b"instrText" | b"delInstrText")
            && rest.first().is_some_and(plain)
            && memchr::memchr(b'<', rest).is_some_and(|n| {
                rest[..n].last().is_some_and(plain) && rest[n..].starts_with(b"</")
            });
        if !attributes(a, range, redundant).eq(attributes(b, range, redundant)) {
            return false;
        }
        if !range {
            return true;
        }
        let id = |tag: &BytesStart<'_>| {
            let attr = tag.attributes().with_checks(false).find_map(|a| {
                a.ok().filter(|a| {
                    a.key.local_name().as_ref() == b"id" && a.key.prefix() == tag.name().prefix()
                })
            })?;
            let value = attr
                .normalized_value(quick_xml::XmlVersion::Explicit1_0)
                .ok()?;
            litchi_docx::revision::authoring::normalize_integer(&value).ok()
        };
        let (Some(x), Some(y)) = (id(a), id(b)) else {
            return false;
        };
        if let Some(family) = name.strip_suffix(b"Start") {
            self.left
                .insert((family.to_vec(), x), Some(y.clone()))
                .is_none()
                && self.right.insert((family.to_vec(), y))
        } else {
            name.strip_suffix(b"End").is_some_and(|family| {
                self.left
                    .get_mut(&(family.to_vec(), x))
                    .and_then(Option::take)
                    == Some(y)
            })
        }
    }
}

type Selection = HashMap<usize, R>;

// Word may compact only the DrawingML choice when saving a file from
// another application. Keep offsets in each original copy, including its
// own whitespace. Never discard whitespace in a text slot.
fn next_event<'a>(reader: &mut NsReader<&'a [u8]>, text: bool) -> Result<(usize, Event<'a>)> {
    loop {
        let at = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(bad_xml)?;
        if !text
            && matches!(&event,Event::Text(t) if t.contains(&b'\n') && t.iter().all(u8::is_ascii_whitespace))
        {
            continue;
        }
        return Ok((at, event));
    }
}

/// Verify both stories before editing either one. An empty selection only
/// checks correspondence, for a writer preparing new changes.
pub(in crate::format::docx) fn pair(
    a: &Story,
    b: &Story,
    selected: &Selection,
) -> Result<[Selection; 2]> {
    let mut ranges = Ranges::default();
    let mut text = false;
    let mut left = NsReader::from_reader(a.xml.as_slice());
    let mut right = NsReader::from_reader(b.xml.as_slice());
    left.config_mut().expand_empty_elements = true;
    right.config_mut().expand_empty_elements = true;
    left.read_event().map_err(bad_xml)?;
    right.read_event().map_err(bad_xml)?;
    let (mut x, mut y) = (Selection::new(), Selection::new());
    loop {
        let (i, l) = next_event(&mut left, text)?;
        let (j, r) = next_event(&mut right, text)?;
        match (&l, &r) {
            (Event::Start(t), Event::Start(u)) | (Event::Empty(t), Event::Empty(u))
                if t.name() == u.name()
                    && left.resolver().resolve_element(t.name()).0
                        == right.resolver().resolve_element(u.name()).0
                    && ranges.same(
                        t,
                        u,
                        word(left.resolver().resolve_element(t.name()).0),
                        &a.xml[left.buffer_position() as usize..],
                    ) =>
            {
                text = matches!(l, Event::Start(_))
                    && matches!(
                        t.local_name().as_ref(),
                        b"t" | b"delText" | b"instrText" | b"delInstrText"
                    );
                if !selected.is_empty()
                    && let Some(&kind) = selected
                        .get(&a.original(i))
                        .or_else(|| selected.get(&b.original(j)))
                {
                    x.insert(i, kind);
                    y.insert(j, kind);
                }
            },
            (Event::Eof, Event::Eof) if ranges.left.values().all(Option::is_none) => {
                return Ok([x, y]);
            },
            (Event::Start(_) | Event::Empty(_), _) => break,
            (Event::End(x), Event::End(y)) if x == y => text = false,
            _ if l == r => {},
            _ => break,
        }
    }
    Err(unsupported(
        "the DrawingML and VML copies have different changes",
    ))
}

pub(in crate::format::docx) struct Pair<'a> {
    pub number: usize,
    pub copies: &'a [Story],
    pub paired: bool,
    start: usize,
    pub(in crate::format::docx) owners: &'a [usize],
}

/// Visit the copies of each logical text box in document order. Word groups
/// several boxes under a single choice and repeats that order in the fallback.
/// Unequal counts make the whole group ambiguous. Never pair a partial prefix.
pub(in crate::format::docx) fn for_each_pair(
    source: &[u8],
    writing: bool,
    visit: &mut dyn FnMut(Pair<'_>) -> Result<()>,
) -> Result<()> {
    let mut reader = NsReader::from_reader(source);
    let mut depth = 0usize;
    let mut branches = Vec::new();
    let mut stories = Vec::<Story>::new();
    let mut number = 0;
    let mut start = 0;
    let mut owners = Vec::new();
    let origin = ReaderOrigin::of(source);
    loop {
        let at = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| unsupported("invalid review offset"))?;
        let e = reader.read_event().map_err(bad_xml)?;
        let name = match &e {
            Event::Start(t) | Event::Empty(t) => t.name(),
            Event::End(t) => t.name(),
            Event::Eof => break,
            _ => continue,
        };
        let (ns, local) = reader.resolver().resolve_element(name);
        if !matches!(&ns, ResolveResult::Bound(n) if n.as_ref()==mce::NAMESPACE.as_bytes()) {
            if depth == 0 && matches!(local.as_ref(), b"ins" | b"del") && word(ns.clone()) {
                match e {
                    Event::Start(_) => owners.push(at),
                    Event::End(_) => {
                        owners.pop();
                    },
                    _ => {},
                }
                continue;
            }
            if (depth != 0 || writing)
                && local.as_ref() == b"txbxContent"
                && word(ns)
                && let Event::Start(t) | Event::Empty(t) = &e
            {
                let story = Story::read(
                    &mut reader,
                    t,
                    source,
                    matches!(e, Event::Empty(_)),
                    writing,
                )?;
                if depth == 0 {
                    visit(Pair {
                        number: 0,
                        copies: std::slice::from_ref(&story),
                        paired: false,
                        start: at,
                        owners: &owners,
                    })?;
                } else {
                    stories.push(story);
                }
            }
            continue;
        }
        match (local.as_ref(), &e) {
            (b"AlternateContent", Event::Start(_)) => {
                if depth == 0 {
                    start = at;
                }
                depth += 1;
            },
            (b"Choice", Event::Start(_) | Event::Empty(_)) => branches.push((true, stories.len())),
            (b"Fallback", Event::Start(_) | Event::Empty(_)) => {
                branches.push((false, stories.len()))
            },
            (b"AlternateContent", Event::End(_)) if depth > 0 => {
                depth -= 1;
                if depth != 0 {
                    continue;
                }

                let copies = std::mem::take(&mut stories);
                let middle = copies.len() / 2;
                let paired =
                    branches == [(true, 0), (false, middle)] && copies.len().is_multiple_of(2);
                branches.clear();
                if copies.is_empty() {
                    continue;
                }
                let mut emit = |copies: &[Story]| {
                    number += 1;
                    visit(Pair {
                        number,
                        copies,
                        paired,
                        start,
                        owners: &owners,
                    })
                };
                if !paired || middle == 1 {
                    emit(&copies)?;
                } else {
                    let mut choice = copies;
                    let fallback = choice.split_off(middle);
                    for (a, b) in choice.into_iter().zip(fallback) {
                        emit(&[a, b])?;
                    }
                }
            },
            _ => {},
        }
    }
    Ok(())
}

pub(super) struct Prepared {
    pub xml: Arc<Vec<u8>>,
    pub ordinals: HashMap<usize, usize>,
}

pub(super) fn settle(
    review: &mut bulk::Review<'_>,
    source: &Arc<Vec<u8>>,
    limits: &SemanticLimits,
    selected: &mut Selection,
    accept: bool,
    trial: &mut bulk::Trial,
    part: &str,
) -> Result<Prepared> {
    let mut prepared = Prepared {
        xml: source.clone(),
        ordinals: HashMap::new(),
    };
    let hidden = std::mem::take(&mut review.hidden);
    if selected.is_empty() && hidden.is_empty() || !review.boxes {
        return Ok(prepared);
    }
    let mut edits = Vec::new();
    let mut positions = selected.keys().copied().collect::<Vec<_>>();
    positions.sort_unstable();
    let inside = |s: &Story| {
        let from = positions.partition_point(|&p| p < s.span.start);
        &positions[from..positions.partition_point(|&p| p < s.span.end)]
    };
    let mut boxes = Vec::new();
    for_each_pair(source, false, &mut |group| {
        let Pair {
            number,
            copies,
            paired,
            start,
            owners,
        } = group;
        if boxes.last() != Some(&start) {
            boxes.push(start);
        }
        if !owners.iter().any(|at| positions.binary_search(at).is_ok())
            && !copies.iter().any(|s| {
                !inside(s).is_empty()
                    || hidden
                        .get(hidden.partition_point(|&p| p < s.span.start))
                        .is_some_and(|&p| p < s.span.end)
            })
        {
            return Ok(());
        }
        let checkpoint = edits.len();
        let mut pending = None;
        let result: Result<()> = (|| {
            if !paired {
                return Err(unsupported(
                    "the text box has no unique DrawingML and VML pair",
                ));
            }
            let mut targets = pair(&copies[0], &copies[1], selected)?;
            for (i, s) in copies.iter().enumerate() {
                if targets[i].is_empty() {
                    continue;
                }
                trial.blocked.clear();
                trial.collect = i == 0 && review.all && owners.is_empty();
                let first = review
                    .doc
                    .review_xml(&s.xml, limits, &targets[i], accept, trial);
                let retry = trial.collect && !trial.blocked.is_empty();
                trial.collect = false;
                let xml = match first {
                    Err(error) if retry && error.code() == Code::UnsupportedCapability => {
                        // Exclude the same unsafe chain on both sides. Its raw
                        // offsets differ, even when the text is identical.
                        let mut blocked = Selection::new();
                        for (at, _) in trial.blocked.drain(..) {
                            let Some(&kind) = targets[i].get(&at) else {
                                return Err(error);
                            };
                            blocked.insert(s.original(at), kind);
                        }
                        let skip = pair(&copies[0], &copies[1], &blocked)?;
                        for (set, excluded) in targets.iter_mut().zip(skip) {
                            set.retain(|at, _| !excluded.contains_key(at));
                        }
                        pending = Some(error);
                        if targets[i].is_empty() {
                            continue;
                        }
                        review
                            .doc
                            .review_xml(&s.xml, limits, &targets[i], accept, trial)?
                    },
                    other => other?,
                };
                edits.push((s.span.clone(), xml[s.head..xml.len() - s.tail].to_vec()));
            }
            Ok(())
        })();
        if let Err(e) = result {
            edits.truncate(checkpoint);
            if e.code() != Code::UnsupportedCapability {
                return Err(e);
            }
            // A discarded run would also discard the conflicting copies.
            for at in owners {
                selected.remove(at);
            }
            review.pending_box(part, number, e)?;
        } else if let Some(error) = pending {
            review.pending_box(part, number, error)?;
        }
        for s in copies {
            for at in inside(s) {
                selected.remove(at);
            }
        }

        Ok(())
    })?;
    if selected.len() == positions.len() {
        trial.boxes = boxes;
        return Ok(prepared);
    }
    // Translate the remaining source positions by the exact splices, retaining
    // their original ordinals for diagnostics outside the boxes.
    // Paired edits of a group alternate between the two branches.
    edits.sort_unstable_by_key(|(span, _)| span.start);
    let translate = || {
        let mut offsets = edits.iter().peekable();
        let (mut removed, mut added) = (0, 0);
        move |at: usize| {
            while let Some((r, b)) = offsets.next_if(|(r, _)| r.end <= at) {
                removed += r.len();
                added += b.len();
            }
            at - removed + added
        }
    };
    // Both lists are sorted. Each cursor accounts only for earlier edits.
    let mut group_offset = translate();
    for start in &mut boxes {
        *start = group_offset(*start);
    }
    trial.boxes = boxes;
    let mut marker_offset = translate();
    let old = std::mem::take(selected);
    for (i, at) in positions.into_iter().enumerate() {
        let Some(&kind) = old.get(&at) else { continue };
        let new = marker_offset(at);
        selected.insert(new, kind);
        prepared.ordinals.insert(new, i + 1);
    }
    if !edits.is_empty() {
        prepared.xml = splice(source, edits, trial.budget)?;
    }
    Ok(prepared)
}

#[test]
fn a_revision_beside_an_unchanged_box_needs_no_pairing() {
    let change = r#"<w:ins w:id="1" w:author="A"><w:r><w:t>outside</w:t></w:r></w:ins>"#;
    for root in ["hdr", "document"] {
        for (before, inside, after, needed) in [
            (change, "", "", false),
            ("", "", change, false),
            ("", change, "", true),
            (r#"<w:ins w:id="2" w:author="B">"#, "", "</w:ins>", true),
        ] {
            let xml = format!(
                r#"<w:{root} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"><w:p>{before}<w:r><m:AlternateContent><m:Fallback><w:pict><w:txbxContent><w:p>{inside}</w:p></w:txbxContent></w:pict></m:Fallback></m:AlternateContent></w:r>{after}</w:p></w:{root}>"#
            );
            let raw = litchi_docx::revision::Reader::new(Default::default())
                .main_xml(xml.as_bytes())
                .unwrap();
            assert_eq!(possible(xml.as_bytes(), &raw), needed, "{xml}");
        }
    }
}
