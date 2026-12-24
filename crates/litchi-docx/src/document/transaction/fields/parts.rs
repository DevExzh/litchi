//! Exact ranges of field contents. Delimiters can share a run with text
//! outside the field, and a field can have results in several paragraphs.

use std::ops::Range;

use super::{Field, Fields, Markup, Refusal, Scanner, escape, with_attribute};

type Splices = Vec<(usize, usize, Vec<u8>)>;

#[derive(Clone)]
pub(super) struct Part {
    range: Range<usize>,
    code: Option<Range<usize>>,
    marker: bool,
    removal: Range<usize>,
}

impl Scanner<'_> {
    pub(super) fn record_part(&mut self, local: &[u8], start: usize, end: usize) {
        if (self.complex.is_empty() && local != b"fldChar") || !self.run_child() {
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
        if matches!(field.markup, Markup::Simple(_)) {
            splices.push((span.start, span.end, Vec::new()));
            return Ok(());
        }
        // Consume complete nested simple fields. Leave range markers,
        // paragraph properties and content on either side of the field alone.
        let mut children = self.fields[index + 1..]
            .iter()
            .filter_map(|f| match &f.markup {
                Markup::Simple(simple) => Some(&simple.element),
                Markup::Complex { .. } => None,
            })
            .take_while(|r| r.start < span.end)
            .peekable();
        let mut cursor = span.start;
        for part in self.parts(span.clone()) {
            while let Some(range) = children.next_if(|r| r.start <= part.range.start) {
                if range.end > span.end {
                    return Err(Refusal::FieldInterior);
                }
                if range.start >= cursor {
                    splices.push((range.start, range.end, Vec::new()));
                    cursor = range.end;
                }
            }
            if part.range.start >= cursor {
                splices.push((part.removal.start, part.removal.end, Vec::new()));
                cursor = part.range.end;
            }
        }
        if cursor < span.end {
            return Err(Refusal::FieldInterior);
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

    pub(super) fn rewrite_instruction(
        &self,
        index: usize,
        instruction: &str,
        splices: &mut Splices,
    ) -> Result<(), Refusal> {
        if !self.accepts_instruction(index) {
            return Err(Refusal::FieldInterior);
        }
        let field = &self.fields[index];
        let (tag, local, value) = match &field.markup {
            Markup::Simple(simple) => (
                simple.element.start..simple.start_tag_end,
                b"instr".as_slice(),
                instruction,
            ),
            Markup::Complex { begin, stage } => {
                let head = begin.character.as_ref().ok_or(Refusal::FieldInterior)?;
                let tail = stage
                    .separate()
                    .or(stage.end())
                    .and_then(|m| m.character.as_ref())
                    .ok_or(Refusal::FieldInterior)?;
                let mut code = String::new();
                escape(&mut code, instruction);
                for slot in self
                    .parts(head.end..tail.start)
                    .iter()
                    .filter_map(|p| p.code.as_ref())
                {
                    splices.push((slot.start, slot.end, std::mem::take(&mut code).into_bytes()));
                }
                (head.clone(), b"dirty".as_slice(), "true")
            },
        };
        let mut patched =
            with_attribute(&self.xml[tag.clone()], local, value).ok_or(Refusal::FieldInterior)?;
        if matches!(field.markup, Markup::Simple(_)) {
            patched = with_attribute(&patched, b"dirty", "true").ok_or(Refusal::FieldInterior)?;
        }
        splices.push((tag.start, tag.end, patched));
        Ok(())
    }
}
