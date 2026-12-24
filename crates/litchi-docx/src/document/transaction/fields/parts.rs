//! Exact ranges of field contents. Delimiters can share a run with text
//! outside the field, and a field can have results in several paragraphs.

use crate::document::{NoteKind, substitute::OBJECT};
use std::ops::Range;

use super::{
    BytesStart, Field, Fields, Markup, NsReader, Refusal, ResolveResult, Scanner, escape,
    escaped_attribute, is_wordprocessing_namespace, with_attribute,
};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;

/// The quoted values on the field's opening tag. The attribute can use
/// another prefix for the same namespace and whitespace around the equals sign.
#[derive(Clone, Default)]
pub(super) struct Slots {
    instruction: Option<Range<usize>>,
    dirty: Option<Range<usize>>,
}

impl Slots {
    pub(super) fn read(reader: &NsReader<&[u8]>, element: &BytesStart<'_>) -> Self {
        let mut slots = Self::default();
        for attr in element.checked_attributes().flatten() {
            let slot = match attr.key.local_name().as_ref() {
                b"instr" => &mut slots.instruction,
                b"dirty" => &mut slots.dirty,
                _ => continue,
            };
            let (ns, _) = reader.resolver().resolve_attribute(attr.key);
            if is_wordprocessing_namespace(&ns) || matches!(ns, ResolveResult::Unbound) {
                // BytesStart begins just after '<', and the opening quote
                // is one byte before the borrowed, undecoded value.
                if let Some(at) = attr
                    .value
                    .as_ptr()
                    .addr()
                    .checked_sub(element.as_ref().as_ptr().addr())
                {
                    *slot = Some(at..at + attr.value.len() + 2);
                }
            }
        }
        slots
    }

    fn patch(&self, tag: &[u8], code: Option<&str>) -> Result<Vec<u8>, Refusal> {
        let mut values = [
            (self.instruction.as_ref(), b"instr".as_slice(), code),
            (self.dirty.as_ref(), b"dirty".as_slice(), Some("true")),
        ];
        if values[0].0.map(|r| r.start) < values[1].0.map(|r| r.start) {
            values.swap(0, 1);
        }
        let mut result = tag.to_vec();
        for (position, name, value) in values {
            let Some(value) = value else { continue };
            if let Some(range) = position {
                if range.end > result.len() {
                    return Err(Refusal::FieldInterior);
                }
                result.splice(
                    range.clone(),
                    format!("\"{}\"", escaped_attribute(value)).bytes(),
                );
            } else {
                result = with_attribute(&result, name, value).ok_or(Refusal::FieldInterior)?;
            }
        }
        Ok(result)
    }
}

type Splices = Vec<(usize, usize, Vec<u8>)>;

#[derive(Clone)]
pub(super) struct Part {
    range: Range<usize>,
    code: Option<Range<usize>>,
    marker: bool,
    removal: Range<usize>,
}

impl Part {
    pub(super) fn finish(&mut self, end: usize) {
        self.range.end = end;
        self.removal.end = end;
    }
}

impl Scanner<'_> {
    pub(super) fn open_result_item(
        &mut self,
        reader: &NsReader<&[u8]>,
        element: &BytesStart<'_>,
        word: bool,
        range: Range<usize>,
    ) -> super::Result<()> {
        let local = element.local_name();
        let name = local.as_ref();
        if word
            && matches!(name, b"footnoteReference" | b"endnoteReference")
            && let Some(id) =
                super::attribute(reader, element, b"id")?.and_then(|s| s.trim().parse().ok())
        {
            let kind = if name == b"footnoteReference" {
                NoteKind::Footnote
            } else {
                NoteKind::Endnote
            };
            self.out.notes.push((range.start, kind, id));
        }
        if self.simple.is_empty() && self.complex.is_empty() {
            return Ok(());
        }
        let object = if word {
            matches!(
                name,
                b"pict"
                    | b"drawing"
                    | b"object"
                    | b"footnoteReference"
                    | b"endnoteReference"
                    | b"delText"
                    | b"delInstrText"
                    | b"fldData"
            ) && (self.run_child() || name == b"fldData")
        } else if matches!(name, b"oMath" | b"oMathPara" | b"AlternateContent") {
            let (ns, _) = reader.resolver().resolve_element(element.name());
            matches!(ns,ResolveResult::Bound(ns) if matches!(ns.as_ref(),b"http://schemas.openxmlformats.org/officeDocument/2006/math"|b"http://purl.oclc.org/ooxml/officeDocument/math"|super::MARKUP_COMPATIBILITY))
        } else {
            false
        };
        if object {
            self.objects.push((self.depth, self.out.parts.len()));
            self.out.boundary(range);
        }
        Ok(())
    }

    pub(super) fn record_part(&mut self, local: &[u8], start: usize, end: usize) {
        if (self.simple.is_empty() && self.complex.is_empty() && local != b"fldChar")
            || !self.run_child()
        {
            return;
        }
        let Some(&open) = self.stack.last() else {
            return;
        };
        let code = match local {
            b"instrText" => self
                .instruction
                .as_ref()
                .map(|(_, content)| *content..start),
            b"fldChar" | b"t" | b"tab" | b"ptab" | b"br" | b"cr" | b"noBreakHyphen"
            | b"softHyphen" | b"sym" => None,
            _ => return,
        };
        self.out.parts.push(Part {
            range: open..end,
            removal: open..end,
            marker: local == b"fldChar",
            code,
        });
    }
}

impl Field {
    fn extent(&self) -> Option<Range<usize>> {
        match &self.markup {
            Markup::Simple(simple) => Some(simple.element.clone()),
            Markup::Complex { begin, stage } => {
                Some(begin.character.as_ref()?.start..stage.end()?.character.as_ref()?.end)
            },
        }
    }
}

impl Fields {
    pub(super) fn boundary(&mut self, range: Range<usize>) {
        self.parts.push(Part {
            removal: range.clone(),
            range,
            marker: true,
            code: None,
        });
    }

    /// Identifiers for which the field owns all remaining references.
    pub(crate) fn released_notes(&self, index: usize, kind: NoteKind) -> Vec<u32> {
        let Some(span) = self.fields.get(index).and_then(Field::extent) else {
            return Vec::new();
        };
        let mut keep = Vec::new();
        let mut ids = Vec::new();
        for &(at, k, id) in &self.notes {
            if k == kind {
                if span.contains(&at) {
                    ids.push(id)
                } else {
                    keep.push(id)
                }
            }
        }
        if !ids.is_empty() {
            ids.sort_unstable();
            ids.dedup();
            keep.sort_unstable();
            ids.retain(|id| keep.binary_search(id).is_err());
        }
        ids
    }

    // Remove dedicated runs as units. A shared marker run must keep
    // neighbouring text, other fields and any unrecognised children.
    pub(super) fn finish_run(&mut self, run: &super::OpenRun, close: usize, end: usize) {
        if let Some(part) = self.parts.last_mut()
            && part.range.end == close
            && (run.content == part.range.start
                || run
                    .properties
                    .as_ref()
                    .is_some_and(|r| r.start == run.content && r.end == part.range.start))
        {
            part.removal = run.start..end;
        }
    }

    fn parts(&self, span: Range<usize>) -> &[Part] {
        let first = self.parts.partition_point(|p| p.range.start < span.start);
        let last = self.parts.partition_point(|p| p.range.start < span.end);
        self.parts.get(first..last).unwrap_or_default()
    }

    pub(super) fn has_content(&self, span: Range<usize>) -> bool {
        !self.parts(span).is_empty()
    }

    // If both boundaries share one run, every byte of the cache must
    // belong to a known text item. In particular never erase inner markers.
    pub(super) fn check_shared(&self, span: &Range<usize>) -> Result<(), Refusal> {
        let mut at = span.start;
        for part in self.parts(span.clone()) {
            if part.range.start != at || part.code.is_some() || part.marker {
                return Err(Refusal::FieldInterior);
            }
            at = part.range.end;
        }
        if at != span.end {
            return Err(Refusal::FieldInterior);
        }
        Ok(())
    }

    pub(super) fn remove(&self, index: usize, splices: &mut Splices) -> Result<(), Refusal> {
        let field = self.fields.get(index).ok_or(Refusal::FieldNotFound)?;
        let span = field.extent().ok_or(Refusal::FieldInterior)?;
        // A simple field contributes its two tags separately. Range
        // boundaries and comment references in its result survive unwrapped.
        // A drawing can itself enclose runs, so consume only outermost items.
        let first = splices.len();
        let mut cursor = span.start;
        for part in self.parts(span.clone()) {
            if part.range.start >= cursor {
                splices.push((part.removal.start, part.removal.end, Vec::new()));
                cursor = part.range.end;
            }
        }
        if cursor < span.end {
            return Err(Refusal::FieldInterior);
        }
        let last = splices.len();
        for candidate in &self.fields[index..] {
            let Markup::Simple(simple) = &candidate.markup else {
                if candidate.extent().is_none_or(|r| r.start >= span.end) {
                    break;
                }
                continue;
            };
            if simple.element.start >= span.end {
                break;
            }
            if simple.close_start.is_some()
                && self.xml[simple.element.start..simple.start_tag_end]
                    .windows(5)
                    .any(|s| s == b"xmlns")
            {
                self.keep_bindings(simple, first..last, splices)?;
            }
        }
        Ok(())
    }

    // Unwrapping a simple field also removes any namespace declarations
    // it owns. Keep those bindings on surviving range anchors and runs.
    fn keep_bindings(
        &self,
        simple: &super::Simple,
        removed: Range<usize>,
        splices: &mut Splices,
    ) -> Result<(), Refusal> {
        use litchi_ooxml_common::mce::{InScopeNamespaces, Limits};
        let base = simple.element.start;
        let xml = &self.xml[simple.element.clone()];
        let limits = Limits::default();
        let scope = InScopeNamespaces::at_offset(xml, simple.start_tag_end - base, &limits)
            .map_err(|_| Refusal::FieldInterior)?;
        let tree = crate::part_scan::scan(xml, 1).map_err(|_| Refusal::FieldInterior)?;
        let mut bytes = 0;
        for child in tree.children(0) {
            let item = &tree.elements[child];
            let start = base + item.start;
            let end = base + item.tag_end;
            let cuts = &splices[removed.clone()];
            let at = cuts.partition_point(|(_, b, _)| *b <= start);
            if cuts.get(at).is_some_and(|(a, _, _)| *a <= start) {
                continue;
            }
            let tag = scope
                .make_self_contained(&self.xml[start..end], &limits)
                .map_err(|_| Refusal::FieldInterior)?;
            bytes += tag.len();
            if bytes > super::MAX_REPLACEMENT_TEXT_BYTES {
                return Err(Refusal::FieldInterior);
            }
            splices.push((start, end, tag.into_owned()));
        }
        Ok(())
    }

    /// Whether an instruction can be replaced without rewriting a nested field.
    #[must_use]
    pub fn accepts_instruction(&self, index: usize) -> bool {
        let Some(field) = self.fields.get(index) else {
            return false;
        };
        match &field.markup {
            Markup::Simple(_) => true,
            Markup::Complex { begin, stage } => {
                let Some(end) = stage.end() else { return false };
                let next = stage.separate().unwrap_or(end);
                let (Some(head), Some(tail)) = (&begin.character, &next.character) else {
                    return false;
                };
                !self.fields.get(index + 1).is_some_and(|child| {
                    child.parent == Some(index)
                        && child.extent().is_none_or(|r| r.start < tail.start)
                }) && self
                    .parts(head.end..tail.start)
                    .iter()
                    .any(|p| p.code.is_some())
            },
        }
    }

    // Text slots separated by direct child fields. A nested field in a
    // result is outside this span and never becomes part of the code.
    fn segments(&self, index: usize) -> Option<Vec<Range<usize>>> {
        let Markup::Complex { begin, stage } = &self.fields.get(index)?.markup else {
            return None;
        };
        let mut at = begin.character.as_ref()?.end;
        let end = stage.end()?;
        let stop = stage.separate().unwrap_or(end).character.as_ref()?.start;
        let mut spans = Vec::new();
        for child in &self.fields[index + 1..] {
            if child.parent.is_none_or(|n| n < index) {
                break;
            }
            if child.parent == Some(index) {
                let nested = child.extent()?;
                if nested.start >= stop {
                    break;
                }
                if nested.start < at || nested.end > stop {
                    return None;
                }
                spans.push(at..nested.start);
                at = nested.end;
            }
        }
        if at > stop {
            return None;
        }
        spans.push(at..stop);
        Some(spans)
    }

    /// Outer instruction text with a single object replacement character
    /// per nested operand. Returns `None` for incomplete or ambiguous fields.
    /// Keep these placeholders in order when sending [`super::Update::Instruction`].
    #[must_use]
    pub fn nested_instruction(&self, index: usize) -> Option<String> {
        let spans = self.segments(index)?;
        if spans.len() < 2 {
            return None;
        }
        let mut code = String::new();
        for (i, span) in spans.into_iter().enumerate() {
            if i != 0 {
                code.push(OBJECT);
            }
            for part in self.parts(span) {
                if part.code.is_some() {
                    let text = super::decode_text_fragment(&self.xml[part.range.clone()]).ok()?;
                    if text.contains(OBJECT) {
                        return None;
                    }
                    code.push_str(&text);
                }
            }
        }
        Some(code)
    }

    /// Whether updated outer text fits the existing instruction runs while
    /// retaining all nested operands in place.
    #[must_use]
    pub fn accepts_nested_instruction(&self, index: usize, code: &str) -> bool {
        let Some(spans) = self.segments(index) else {
            return false;
        };
        if spans.len() < 2 || spans.len() != code.split(OBJECT).count() {
            return false;
        }
        spans
            .into_iter()
            .zip(code.split(OBJECT))
            .all(|(span, part)| {
                part.is_empty() || self.parts(span).iter().any(|p| p.code.is_some())
            })
    }

    fn rewrite_slots(&self, span: Range<usize>, instruction: &str, splices: &mut Splices) {
        let mut code = String::new();
        escape(&mut code, instruction);
        for slot in self.parts(span).iter().filter_map(|p| p.code.as_ref()) {
            splices.push((slot.start, slot.end, std::mem::take(&mut code).into_bytes()));
        }
    }

    pub(super) fn rewrite_instruction(
        &self,
        index: usize,
        instruction: &str,
        splices: &mut Splices,
    ) -> Result<(), Refusal> {
        let field = self.fields.get(index).ok_or(Refusal::FieldNotFound)?;
        let (tag, code) = match &field.markup {
            Markup::Simple(simple) => (
                simple.element.start..simple.start_tag_end,
                Some(instruction),
            ),
            Markup::Complex { begin, stage } => {
                let head = begin.character.as_ref().ok_or(Refusal::FieldInterior)?;
                let tail = stage
                    .separate()
                    .or(stage.end())
                    .and_then(|m| m.character.as_ref())
                    .ok_or(Refusal::FieldInterior)?;
                if self.accepts_instruction(index) {
                    self.rewrite_slots(head.end..tail.start, instruction, splices);
                } else {
                    if !self.accepts_nested_instruction(index, instruction) {
                        return Err(Refusal::FieldInterior);
                    }
                    let spans = self.segments(index).ok_or(Refusal::FieldInterior)?;
                    let old = self
                        .nested_instruction(index)
                        .ok_or(Refusal::FieldInterior)?;
                    for ((span, before), new) in spans
                        .into_iter()
                        .zip(old.split(OBJECT))
                        .zip(instruction.split(OBJECT))
                    {
                        if before != new {
                            self.rewrite_slots(span, new, splices);
                        }
                    }
                }
                (head.clone(), None)
            },
        };
        let patched = field.slots.patch(&self.xml[tag.clone()], code)?;
        splices.push((tag.start, tag.end, patched));
        Ok(())
    }
}
