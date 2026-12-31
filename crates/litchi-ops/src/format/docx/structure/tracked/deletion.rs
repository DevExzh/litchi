//! Tracked deletion keeps runs and their relationships in the document until
//! review. Select the physical runs before preparing any paragraph joins.

use super::{
    Docx, HashSet, Insertion, Kind, Node, Position, Props, Reader, Result, Snapshot,
    element::refusal, identifiers, main_part, mark, paragraph_at, unsupported,
};
use crate::{
    TargetArg,
    format::docx::{nav, write::Commit},
    transaction::SemanticLimits,
};
use litchi_core::xml::ReaderOrigin;
use litchi_docx::{
    BlockKind,
    revision::{
        RevisionType,
        authoring::{Disposition, content_splices},
    },
};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{events::Event, name::ResolveResult, reader::NsReader};
use std::ops::Range;

impl Docx {
    pub(crate) fn remove_tracked(
        &self,
        target: TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let parsed = Insertion::parse_for(props, super::Action::Remove)?;
        let rest = parsed.as_ref().map_or(props, |p| &p.props);
        if let Some((key, _)) = rest.iter().next() {
            return Err(unsupported(
                key.as_str(),
                "DOCX removal accepts only revision metadata",
            ));
        }
        let Some(meta) = parsed.and_then(|p| p.metadata) else {
            return self.remove_with_limits(target, limits);
        };
        let budget = limits.max_snapshot_bytes();
        let nodes = self.resolve_targets(&target)?;
        let editor = self.edit_with_snapshot_budget(budget)?;
        if nodes.iter().any(super::stories::secondary)
            && nodes
                .iter()
                .all(|n| matches!(n.kind, Kind::Paragraph | Kind::Run))
        {
            let result = meta.in_story(self, editor, &nodes, budget, &mut |tree, ctx| {
                let doc = tree.source();
                let revisions =
                    Reader::new(ctx.limits.revisions_value()).main_xml(doc.xml_bytes())?;
                remove(
                    &meta,
                    doc,
                    &nodes,
                    ctx.blocks,
                    ctx.preceding,
                    &revisions,
                    ctx.limits,
                    budget,
                    ctx.allocate,
                )
            });
            return self.owner().finish(result.map_err(|e| meta.refusal(e)));
        }
        let result = self.publish_main(editor, budget, nodes.len(), true, |xml, limits, doc, _| {
            let reader = Reader::new(limits.revisions_value());
            let revisions = reader.main_xml(xml)?;
            if !nodes.is_empty()
                && nodes
                    .iter()
                    .all(|n| matches!(n.kind, Kind::Row | Kind::Cell))
            {
                return super::table::remove(self, doc, &nodes, &meta, &revisions, &reader, budget);
            }
            let mut ids = identifiers(&revisions);
            let mut first = Some(ids(meta.id.as_ref())?);
            remove(
                &meta,
                doc,
                &nodes,
                &nav::load_body(self)?,
                0,
                &revisions,
                limits,
                budget,
                &mut || first.take().map_or_else(|| ids(None), Ok),
            )
        });
        self.owner().finish(result.map_err(|e| meta.refusal(e)))
    }
}

fn remove(
    meta: &super::Metadata,
    doc: &Snapshot,
    nodes: &[Node<'_>],
    blocks: &litchi_docx::Blocks,
    preceding: usize,
    revisions: &[litchi_docx::revision::Revision],
    limits: &litchi_docx::SemanticLimits,
    budget: usize,
    allocate: &mut dyn FnMut() -> Result<i64>,
) -> Result<std::sync::Arc<Vec<u8>>> {
    let secondary = super::stories::secondary(&nodes[0]);
    let xml = doc.xml_bytes();
    let origin = ReaderOrigin::of(xml);
    let own = revisions
        .iter()
        .filter(|r| r.author() == Some(&meta.author))
        .filter_map(|r| origin.offset(r.source_offset()? as u64))
        .collect();

    let mut changes = Changes {
        attributes: &meta.attributes(doc),
        own,
        edits: Vec::new(),
        deleted: HashSet::new(),
        allocate,
        field: None,
        xml,
        ns: doc.word_namespace().as_bytes(),
        origin,
    };
    let paragraphs = changes.select(doc, nodes, blocks, secondary, preceding)?;
    let mut edits = Vec::new();
    mark::delete(
        doc,
        &paragraphs,
        &changes.own,
        changes.attributes,
        changes.allocate,
        &mut edits,
        &mut changes.edits,
    )?;
    // Insert a new pPr before the deletion of the first run at the same offset.
    edits.extend(changes.edits);
    if edits.is_empty() {
        return Err(refusal("there is no text or paragraph break to delete"));
    }
    for (range, replacement) in &edits {
        if replacement.is_empty() && !range.is_empty() {
            check_cancellation(revisions, origin, range, &meta.author)?;
        }
    }
    let after = main_part::splice(xml, edits, budget)?;
    check_content(&after, limits, &changes.deleted)?;
    Ok(after)
}

pub(super) fn check_cancellation(
    revisions: &[litchi_docx::revision::Revision],
    origin: ReaderOrigin,
    range: &Range<usize>,
    author: &str,
) -> Result<()> {
    let offset = |r: &litchi_docx::revision::Revision| origin.offset(r.source_offset()? as u64);
    let first = revisions.partition_point(|r| offset(r).is_some_and(|at| at < range.start));
    for r in &revisions[first..] {
        let at = offset(r).ok_or_else(unsupported_target)?;
        if at >= range.end {
            break;
        }
        if !r.is_historical() && r.author() != Some(author) {
            return Err(refusal(
                "review the other author's changes inside this insertion before canceling it",
            ));
        }
    }
    Ok(())
}

/// Check the new wrappers with the same namespace and content rules as
/// rejection. Existing revisions outside the edit need no disposition.
pub(super) fn check_content(
    xml: &[u8],
    limits: &litchi_docx::SemanticLimits,
    ids: &HashSet<String>,
) -> Result<()> {
    let records = Reader::new(limits.revisions_value()).main_xml(xml)?;
    if ids.is_empty() {
        return Ok(());
    }
    let origin = ReaderOrigin::of(xml);
    let positions: Vec<_> = records
        .iter()
        .filter(|r| {
            matches!(
                r.revision_type(),
                RevisionType::Delete | RevisionType::Insert
            ) && ids.contains(r.id())
        })
        .filter_map(|r| origin.offset(r.source_offset()? as u64))
        .collect();
    if positions.len() != ids.len() {
        return Err(refusal("the revision has no unambiguous source position"));
    }
    content_splices(
        xml,
        &positions,
        false,
        Disposition::Reject,
        limits.tracked_revisions_value(),
    )
    .map_err(|e| match e {
        litchi_docx::Error::InvalidFormat(reason) => {
            let blocked = records.iter()
                .filter(|r| ids.contains(r.id()))
                .filter_map(|r| r.native_path())
                .find(|path| path.contains("/fldSimple[") || path.contains("/sdt[") || path.contains("/sdtContent["));
            let message = if let Some(path) = blocked {
                let owner = path.rsplit_once('/').map_or(path, |(parent, _)| parent);
                format!("the match at {owner} is inside a field or content control. Narrow the search to an editable paragraph")
            } else {
                format!("rejecting this edit cannot restore the selected content ({reason})")
            };
            crate::Error::new(crate::Code::UnsupportedCapability, message)
        },
        other => other.into(),
    })?;
    Ok(())
}

type Edits = Vec<(Range<usize>, Vec<u8>)>;

struct Changes<'a> {
    xml: &'a [u8],
    ns: &'a [u8],
    origin: ReaderOrigin,
    own: HashSet<usize>,
    attributes: &'a str,
    allocate: &'a mut dyn FnMut() -> Result<i64>,
    edits: Edits,
    deleted: HashSet<String>,
    field: Option<(bool, usize)>,
}

fn unsupported_target() -> crate::Error {
    refusal(
        "track removal of direct body paragraphs or their runs, outside controls and pending deletions",
    )
}

fn split_field() -> crate::Error {
    refusal("select the entire field for tracked removal")
}

impl<'a> Changes<'a> {
    fn position(&self, reader: &NsReader<&[u8]>) -> Result<usize> {
        self.origin
            .offset(reader.buffer_position())
            .ok_or_else(unsupported_target)
    }

    fn select(
        &mut self,
        doc: &Snapshot,
        nodes: &[Node<'_>],
        blocks: &litchi_docx::Blocks,
        secondary: bool,
        preceding: usize,
    ) -> Result<Vec<(Position, bool)>> {
        let mut targets = Vec::new();
        for node in nodes {
            let steps = node.address.steps();
            let skip = usize::from(
                secondary
                    && matches!(
                        steps[0].kind,
                        Kind::Footnotes | Kind::Endnotes | Kind::Comments | Kind::Body
                    ),
            );
            let [body, p, rest @ ..] = &steps[skip..] else {
                return Err(unsupported_target());
            };
            if !secondary && body.kind != Kind::Body || p.kind != Kind::Paragraph {
                return Err(unsupported_target());
            }
            let run = match rest {
                [] => None,
                [r] if r.kind == Kind::Run => Some(r.ordinal as usize),
                _ => return Err(unsupported_target()),
            };
            targets.push((p.ordinal, run));
        }
        targets.sort_unstable();

        let mut reader = NsReader::from_reader(self.xml);
        let mut paragraphs = Vec::new();
        for group in targets.chunk_by(|a, b| a.0 == b.0) {
            let block = blocks
                .nth(BlockKind::Paragraph, Position::new(group[0].0 as usize))
                .ok_or_else(unsupported_target)?;
            let position = if secondary {
                Position::new(
                    block
                        .direct_position()
                        .and_then(|p| p.get().checked_sub(preceding))
                        .ok_or_else(unsupported_target)?,
                )
            } else {
                block.transaction_position()?
            };
            let range = doc.element_range(&paragraph_at(position))?;
            let whole = group[0].1.is_none();
            let mut runs = HashSet::new();
            if !whole {
                // Compatibility processing can normalize or drop attributes.
                // Only the raw paragraph's run offsets address the splice.
                let paragraph = doc.paragraph(position).ok_or_else(unsupported_target)?;
                let mut count = 0;
                let mut requested = group.iter().peekable();
                for (index, start) in paragraph.addressable_run_starts()?.enumerate() {
                    count += 1;
                    if requested.next_if(|(_, n)| *n == Some(index)).is_some() {
                        runs.insert(range.start + start);
                    }
                }
                if requested.peek().is_some() {
                    return Err(unsupported_target());
                }
                if &self.xml[range.clone()] != block.xml_bytes()
                    && block
                        .paragraph()
                        .ok_or_else(unsupported_target)?
                        .addressable_run_starts()?
                        .count()
                        != count
                {
                    return Err(unsupported_target());
                }
            }
            loop {
                let at = self.position(&reader)?;
                let e = reader.read_event().map_err(mark::bad_xml)?;
                if at == range.start {
                    let mut cancelled = false;
                    if matches!(e, Event::Start(_)) {
                        cancelled = self.contents(&mut reader, whole, &mut runs, false, 0)?;
                    }
                    if whole {
                        paragraphs.push((position, cancelled));
                    }
                    break;
                }
                if at > range.start || matches!(e, Event::Eof) {
                    return Err(unsupported_target());
                }
                if let Event::Start(tag) | Event::Empty(tag) = e {
                    self.field_marker(&reader, &tag, false)?;
                }
            }
            if !runs.is_empty() {
                return Err(unsupported_target());
            }
        }
        if matches!(self.field, Some((true, _))) {
            return Err(split_field());
        }
        Ok(paragraphs)
    }

    fn field_marker(
        &mut self,
        reader: &NsReader<&[u8]>,
        tag: &quick_xml::events::BytesStart<'_>,
        selected: bool,
    ) -> Result<()> {
        if tag.local_name().as_ref() != b"fldChar" {
            return Ok(());
        }
        let ns = reader.resolver().resolve_element(tag.name()).0;
        if !matches!(&ns,ResolveResult::Bound(n) if n.as_ref()==self.ns) {
            return Ok(());
        }
        if self.field.is_some_and(|(active, _)| active != selected) {
            return Err(split_field());
        }
        for attr in tag.checked_attributes() {
            let attr = attr.map_err(|_| split_field())?;
            let (n, name) = reader.resolver().resolve_attribute(attr.key);
            if n == ns && name.as_ref() == b"fldCharType" {
                let value = attr
                    .decoded_and_normalized_value(
                        quick_xml::XmlVersion::Explicit1_0,
                        reader.decoder(),
                    )
                    .map_err(|_| split_field())?;
                match value.as_ref() {
                    "begin" => self.field.get_or_insert((selected, 0)).1 += 1,
                    "end" if let Some((_, depth)) = &mut self.field => {
                        *depth -= 1;
                        if *depth == 0 {
                            self.field = None;
                        }
                    },
                    "separate" if self.field.is_some() => {},
                    _ if !selected => {},
                    _ => return Err(split_field()),
                }
                return Ok(());
            }
        }
        Err(split_field())
    }

    fn open(&mut self) -> Result<String> {
        let id = (self.allocate)()?;
        self.deleted.insert(id.to_string());
        Ok(format!(r#"<w:del {} w:id="{id}">"#, self.attributes))
    }

    // A simple field cannot itself be a child of w:del. Spell it with
    // field delimiters so rejection restores the instruction and cached runs.
    fn simple_field(
        &mut self,
        reader: &mut NsReader<&'a [u8]>,
        tag: &quick_xml::events::BytesStart<'_>,
        at: usize,
        empty: bool,
    ) -> Result<()> {
        let mut instruction = None;
        let mut flags = String::new();
        for attr in tag.checked_attributes() {
            let attr = attr.map_err(|_| split_field())?;
            let (ns, key) = reader.resolver().resolve_attribute(attr.key);
            if !matches!(ns, ResolveResult::Bound(n) if n.as_ref()==self.ns) {
                return Err(unsupported_target());
            }
            let value = attr
                .decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, reader.decoder())
                .map_err(|_| split_field())?;
            let text = super::escape_xml(&value);
            match key.as_ref() {
                b"instr" => instruction = Some(text),
                b"dirty" => flags.push_str(&format!(r#" w:dirty="{text}""#)),
                b"fldLock" => flags.push_str(&format!(r#" w:fldLock="{text}""#)),
                _ => return Err(unsupported_target()),
            }
        }
        let instruction = instruction.ok_or_else(split_field)?;
        let start = self.open()?;
        let head = format!(
            r#"{start}<w:r><w:fldChar w:fldCharType="begin"{flags}/></w:r><w:r><w:delInstrText xml:space="preserve">{instruction}</w:delInstrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>"#
        );
        let mut end = self.position(reader)?;
        self.edits.push((at..end, head.into_bytes()));
        if !empty {
            loop {
                end = self.position(reader)?;
                let event = reader.read_event().map_err(mark::bad_xml)?;
                let paired = matches!(event, Event::Start(_));
                match event {
                    Event::End(_) => break,
                    Event::Start(r) | Event::Empty(r)
                        if r.local_name().as_ref() == b"r"
                            && matches!(reader.resolver().resolve_element(r.name()).0, ResolveResult::Bound(n) if n.as_ref()==self.ns) =>
                    {
                        if paired {
                            self.run(reader, true, true)?;
                        }
                    },
                    Event::Text(t) if t.iter().all(u8::is_ascii_whitespace) => {},
                    _ => return Err(unsupported_target()),
                }
            }
        }
        self.edits.push((
            end..self.position(reader)?,
            br#"<w:r><w:fldChar w:fldCharType="end"/></w:r></w:del>"#.to_vec(),
        ));
        Ok(())
    }

    // Descend only through containers that can legally own a w:del. Return
    // whether the entire contents were cancelled as the author's own addition.
    fn contents(
        &mut self,
        reader: &mut NsReader<&'a [u8]>,
        whole: bool,
        runs: &mut HashSet<usize>,
        own: bool,
        depth: usize,
    ) -> Result<bool> {
        if depth > 128 {
            return Err(unsupported_target());
        }
        let mut cancelled = false;
        let mut retained = false;
        let mut previous = None;
        loop {
            let at = self.position(reader)?;
            let event = reader.read_event().map_err(mark::bad_xml)?;
            let empty = matches!(event, Event::Empty(_));
            let tag = match event {
                Event::Start(e) | Event::Empty(e) => e,
                Event::End(_) => return Ok(cancelled && !retained),
                Event::Eof => return Err(unsupported_target()),
                _ => continue,
            };
            let (ns, name) = reader.resolver().resolve_element(tag.name());
            let local = if matches!(ns, ResolveResult::Bound(n) if n.as_ref()==self.ns) {
                name.as_ref()
            } else {
                b""
            };
            match local {
                b"fldSimple" if whole && !own => {
                    self.simple_field(reader, &tag, at, empty)?;
                    retained = true;
                },
                b"r" => {
                    let selected = whole || runs.remove(&at);
                    if self.field.is_some_and(|(active, _)| active != selected) {
                        return Err(split_field());
                    }
                    let track = selected && !own;
                    if track {
                        if previous == Some(at) {
                            self.edits.pop();
                        } else {
                            let start = self.open()?;
                            self.edits.push((at..at, start.into_bytes()));
                        }
                    }
                    if !empty {
                        self.run(reader, selected, track)?;
                    }
                    let end = self.position(reader)?;
                    if track {
                        self.edits.push((end..end, b"</w:del>".to_vec()));
                        previous = Some(end);
                    }
                    if selected && own {
                        cancelled = true;
                        self.edits.push((at..end, Vec::new()));
                    } else {
                        retained = true;
                    }
                },
                b"ins" | b"hyperlink" | b"smartTag" | b"customXml" | b"dir" | b"bdo" if !empty => {
                    let before = self.edits.len();
                    let inserted = local == b"ins" && self.own.contains(&at);
                    if self.contents(reader, whole, runs, inserted || own, depth + 1)? && inserted {
                        self.edits.truncate(before);
                        self.edits.push((at..self.position(reader)?, Vec::new()));
                        cancelled = true;
                    } else {
                        retained = true;
                    }
                },
                _ => {
                    if local != b"pPr" {
                        retained = true;
                        if whole
                            && !matches!(local, b"del" | b"smartTagPr" | b"customXmlPr")
                            && !litchi_docx::revision::authoring::is_paragraph_anchor(local)
                        {
                            return Err(match name.as_ref() {
                                b"oMath" | b"oMathPara" => refusal(
                                    "the paragraph contains an equation. Select text runs outside the equation",
                                ),
                                b"sdt" => refusal(
                                    "the paragraph contains a content control. Select text runs outside the control",
                                ),
                                b"commentRangeStart" | b"commentRangeEnd" => refusal(
                                    "the paragraph contains a comment range. Remove the comment first",
                                ),
                                _ => unsupported_target(),
                            });
                        }
                    }
                    if !empty {
                        reader.read_to_end(tag.name()).map_err(mark::bad_xml)?;
                    }
                },
            }
        }
    }

    fn run(&mut self, reader: &mut NsReader<&'a [u8]>, selected: bool, track: bool) -> Result<()> {
        loop {
            let at = self.position(reader)?;
            let event = reader.read_event().map_err(mark::bad_xml)?;
            let empty = matches!(event, Event::Empty(_));
            let tag = match event {
                Event::Start(e) | Event::Empty(e) => e,
                Event::End(_) => return Ok(()),
                Event::Eof => return Err(unsupported_target()),
                _ => continue,
            };
            self.field_marker(reader, &tag, selected)?;
            let (ns, name) = reader.resolver().resolve_element(tag.name());
            if selected
                && matches!(&ns,ResolveResult::Bound(n) if n.as_ref()==self.ns)
                && matches!(
                    name.as_ref(),
                    b"commentReference" | b"txbxContent" | b"ruby"
                )
            {
                return Err(match name.as_ref() {
                    b"commentReference" => {
                        refusal("the run contains a comment reference. Remove the comment first")
                    },
                    b"ruby" => refusal("the run contains a phonetic guide. Select a different run"),
                    _ => refusal("the run contains a text box. Select a different run"),
                });
            }
            let replacement = match name.as_ref() {
                b"t" => Some(b"delText".as_slice()),
                b"instrText" => Some(b"delInstrText".as_slice()),
                _ => None,
            };
            let start = at + 1 + tag.name().as_ref().len() - name.as_ref().len();
            let word = matches!(ns, ResolveResult::Bound(n) if n.as_ref()==self.ns);
            let span = if empty {
                None
            } else {
                Some(reader.read_to_end(tag.name()).map_err(mark::bad_xml)?)
            };
            if track
                && word
                && let Some(new) = replacement
            {
                self.edits
                    .push((start..start + name.as_ref().len(), new.to_vec()));
                if let Some(span) = span {
                    let end = self
                        .origin
                        .offset(span.end)
                        .ok_or_else(unsupported_target)?
                        + 1
                        + start
                        - at;
                    self.edits
                        .push((end..end + name.as_ref().len(), new.to_vec()));
                }
            }
        }
    }
}
