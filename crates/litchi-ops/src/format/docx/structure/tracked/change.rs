//! Record the old and new fragments of a main-story setter. The ordinary
//! setter owns the formatting and the physical text slots.

use super::{
    Commit, Docx, DocxEditor, HashSet, Metadata, Reader, Result, Snapshot, WorkEdit,
    element::refusal, identifiers, main_part, mark::bad_xml,
};
use litchi_core::xml::ReaderOrigin;
use litchi_docx::revision::RevisionType;
use quick_xml::{Reader as XmlReader, events::Event};
use std::ops::Range;

type Edits = Vec<(Range<usize>, Vec<u8>)>;

pub(in crate::format::docx) struct Writer<'a> {
    attributes: String,
    namespace: &'a str,
    allocate: &'a mut dyn FnMut() -> Result<i64>,
    own: HashSet<usize>,
    insertions: Vec<Range<usize>>,
    content: HashSet<String>,
}

type Prepare<'a> = &'a mut dyn FnMut(&mut Writer<'_>, &Snapshot, &WorkEdit) -> Result<Edits>;

impl Metadata {
    pub(in crate::format::docx) fn change(
        &self,
        docx: &Docx,
        work: WorkEdit,
        budget: usize,
        count: usize,
        prepare: Prepare<'_>,
    ) -> Result<Commit> {
        let editor = match work {
            WorkEdit::Eager(e) => DocxEditor::Edit(e),
            WorkEdit::Source(e) => DocxEditor::Source(e),
        };
        docx.publish_main(editor, budget, count, true, |xml, limits, doc, work| {
            let reader = Reader::new(limits.revisions_value());
            let revisions = reader.main_xml(xml)?;
            let origin = ReaderOrigin::of(xml);
            let mut ids = identifiers(&revisions);
            let mut requested = self.id.as_ref();
            let mut writer = Writer {
                attributes: self.attributes(doc),
                namespace: doc.word_namespace(),
                allocate: &mut || ids(requested.take()),
                content: HashSet::new(),
                own: HashSet::new(),
                insertions: Vec::new(),
            };
            for revision in &revisions {
                let Some(start) = revision
                    .source_offset()
                    .and_then(|at| origin.offset(at as u64))
                else {
                    continue;
                };
                if revision.author() == Some(self.author.as_str()) {
                    writer.own.insert(start);
                }
                if revision.revision_type() == RevisionType::Insert {
                    let mut input = XmlReader::from_reader(&xml[start..]);
                    if let Event::Start(tag) = input.read_event().map_err(bad_xml)? {
                        input.read_to_end(tag.name()).map_err(bad_xml)?;
                        writer
                            .insertions
                            .push(start..start + input.buffer_position() as usize);
                    }
                }
            }
            let edits = prepare(&mut writer, doc, work)?;
            if edits.is_empty() {
                return Ok(xml.clone());
            }
            let after = main_part::splice(xml, edits, budget)?;
            super::deletion::check_content(&after, limits, &writer.content)?;
            Ok(after)
        })
        .map_err(|e| self.refusal(e))
    }
}

// Direct children only. Keep all bytes outside the selected elements,
// including whitespace, namespace declarations and unmodelled attributes.
fn children(xml: &[u8], visit: &mut dyn FnMut(&[u8], Range<usize>) -> Result<()>) -> Result<()> {
    let mut reader = XmlReader::from_reader(xml);
    if !matches!(reader.read_event().map_err(bad_xml)?, Event::Start(_)) {
        return Ok(());
    }
    loop {
        let start = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(bad_xml)?;
        let tag = match event {
            Event::Start(e) => {
                reader.read_to_end(e.name()).map_err(bad_xml)?;
                e
            },
            Event::Empty(e) => e,
            Event::End(_) | Event::Eof => return Ok(()),
            _ => continue,
        };
        visit(
            tag.local_name().as_ref(),
            start..reader.buffer_position() as usize,
        )?;
    }
}

fn head(xml: &[u8]) -> Result<usize> {
    let mut reader = XmlReader::from_reader(xml);
    reader.read_event().map_err(bad_xml)?;
    Ok(reader.buffer_position() as usize)
}

fn property(xml: &[u8], key: &[u8]) -> Result<Range<usize>> {
    let mut range = 0..0;
    children(xml, &mut |name, r| {
        if name == key {
            if !range.is_empty() {
                return Err(refusal(
                    "review duplicate property sets before tracking edits",
                ));
            }
            range = r;
        }
        Ok(())
    })?;
    Ok(range)
}

impl Writer<'_> {
    fn wrapper(&mut self, kind: &str, bytes: &[u8], out: &mut Vec<u8>) -> Result<()> {
        let id = (self.allocate)()?;
        self.content.insert(id.to_string());
        out.extend_from_slice(format!(r#"<w:{kind} {} w:id="{id}">"#, self.attributes).as_bytes());
        out.extend_from_slice(bytes);
        out.extend_from_slice(format!("</w:{kind}>").as_bytes());
        Ok(())
    }

    pub(in crate::format::docx) fn run(
        &mut self,
        at: usize,
        old: &[u8],
        new: &[u8],
        out: &mut Vec<u8>,
    ) -> Result<()> {
        if old == new {
            out.extend_from_slice(new);
            return Ok(());
        }
        let index = self.insertions.partition_point(|r| r.start < at);
        if index > 0 && self.insertions[index - 1].contains(&at) {
            if !self.own.contains(&self.insertions[index - 1].start) {
                return Err(refusal(
                    "review the other author's insertion before replacing its text",
                ));
            }
            out.extend_from_slice(new);
            return Ok(());
        }
        let before = property(old, b"rPr")?;
        let after = property(new, b"rPr")?;
        let p = before.end.max(head(old)?);
        let q = after.end.max(head(new)?);
        if old[p..] == new[q..] {
            return self.format(at, old, new, (before, after), "rPr", out);
        }
        if !property(&old[before], b"rPrChange")?.is_empty() {
            return Err(refusal(
                "review the existing formatting revision before replacing this run",
            ));
        }
        // Keep the new run at the original address for subsequent sets.
        let mut deleted = Vec::new();
        let mut cursor = 0;
        children(old, &mut |name, r| {
            match name {
                b"t" => {
                    let mut reader = XmlReader::from_reader(&old[r.clone()]);
                    let tag = match reader.read_event().map_err(bad_xml)? {
                        Event::Start(e) | Event::Empty(e) => e,
                        _ => return Err(refusal("the text run has no opening tag")),
                    };
                    let start = r.start + tag.name().as_ref().len();
                    deleted.extend_from_slice(&old[cursor..start]);
                    deleted.extend_from_slice(b"delText");
                    cursor = start + 1;
                    if !old[r.clone()].ends_with(b"/>") {
                        let end = r.start
                            + memchr::memrchr(b'<', &old[r])
                                .ok_or_else(|| refusal("the text has no closing tag"))?
                            + tag.name().as_ref().len()
                            + 1;
                        deleted.extend_from_slice(&old[cursor..end]);
                        deleted.extend_from_slice(b"delText");
                        cursor = end + 1;
                    }
                },
                b"rPr" | b"tab" | b"br" | b"cr" | b"sym" | b"softHyphen" | b"noBreakHyphen" => {},
                _ => {
                    return Err(refusal(
                        "the run contains a field, object or other non-text content. Use find to replace just its text",
                    ));
                },
            }
            Ok(())
        })?;
        deleted.extend_from_slice(&old[cursor..]);
        if !new.is_empty() {
            self.wrapper("ins", new, out)?;
        }
        self.wrapper("del", &deleted, out)
    }
}

// Preserve the enclosing element, creating its property set only when
// the native setter cleared the last property.
fn insert(xml: &[u8], range: Range<usize>, replacement: &[u8], out: &mut Vec<u8>) -> Result<()> {
    if range.is_empty() {
        let head = head(xml)?;
        if head == 0 {
            return Err(refusal(
                "the property owner is missing. Set the paragraph mark separately",
            ));
        }
        if xml[..head].ends_with(b"/>") {
            let name = xml[1..head - 2]
                .split(u8::is_ascii_whitespace)
                .next()
                .unwrap_or_default();
            out.extend_from_slice(&xml[..head - 2]);
            out.push(b'>');
            out.extend_from_slice(replacement);
            out.extend_from_slice(b"</");
            out.extend_from_slice(name);
            out.push(b'>');
            return Ok(());
        }
        out.extend_from_slice(&xml[..head]);
        out.extend_from_slice(replacement);
        out.extend_from_slice(&xml[head..]);
    } else {
        out.extend_from_slice(&xml[..range.start]);
        out.extend_from_slice(replacement);
        out.extend_from_slice(&xml[range.end..]);
    }
    Ok(())
}

impl Writer<'_> {
    fn format(
        &mut self,
        at: usize,
        old: &[u8],
        new: &[u8],
        (before, after): (Range<usize>, Range<usize>),
        kind: &str,
        out: &mut Vec<u8>,
    ) -> Result<()> {
        let previous = &old[before.clone()];
        let current = &new[after.clone()];
        if previous == current {
            out.extend_from_slice(new);
            return Ok(());
        }
        let mut prior = previous.to_vec();
        let mut props = current.to_vec();
        if kind == "pPr" {
            // The mark is a separate owner. Keep its history out of pPrChange.
            let mark = property(previous, b"rPr")?;
            let new_mark = property(current, b"rPr")?;
            if previous[mark.clone()] != current[new_mark.clone()] {
                props.clear();
                self.format(
                    at + before.start,
                    previous,
                    current,
                    (mark.clone(), new_mark.clone()),
                    "rPr",
                    &mut props,
                )?;
                let mut other = false;
                children(previous, &mut |n, _| {
                    other |= n != b"rPr";
                    Ok(())
                })?;
                children(current, &mut |n, _| {
                    other |= n != b"rPr";
                    Ok(())
                })?;
                if !other
                    || previous[..mark.start] == current[..new_mark.start]
                        && previous[mark.end..] == current[new_mark.end..]
                {
                    return insert(new, after, &props, out);
                }
            }
            for name in [b"sectPr".as_slice(), b"rPr"] {
                let r = property(previous, name)?;
                if r.end > prior.len() {
                    return Err(refusal("the paragraph properties are out of order"));
                }
                prior.drain(r);
            }
        }
        let change = format!("{kind}Change");
        let history = property(previous, change.as_bytes())?;
        if !history.is_empty() {
            if !self.own.contains(&(at + before.start + history.start))
                || previous[history] != current[property(current, change.as_bytes())?]
            {
                return Err(refusal(
                    "review the existing formatting revision before changing these properties",
                ));
            }
            return insert(new, after, &props, out);
        }
        if prior.is_empty() {
            prior = format!("<w:{kind}/>").into_bytes();
        }
        let id = (self.allocate)()?;
        let mut history = format!(r#"<w:{change} {} w:id="{id}">"#, self.attributes).into_bytes();
        history.extend_from_slice(&prior);
        history.extend_from_slice(format!("</w:{change}>").as_bytes());
        if props.is_empty() {
            props = format!(r#"<w:{kind} xmlns:w="{}"/>"#, self.namespace).into_bytes();
        }
        let mut bytes = Vec::new();
        if props.ends_with(b"/>") {
            insert(&props, 0..0, &history, &mut bytes)?;
        } else {
            let i = memchr::memrchr(b'<', &props)
                .ok_or_else(|| refusal("the property set is incomplete"))?;
            bytes.extend_from_slice(&props[..i]);
            bytes.extend_from_slice(&history);
            bytes.extend_from_slice(&props[i..]);
        }
        insert(new, after, &bytes, out)
    }

    pub(in crate::format::docx) fn paragraph(
        &mut self,
        at: usize,
        old: &[u8],
        new: &[u8],
    ) -> Result<Vec<u8>> {
        let before = property(old, b"pPr")?;
        let after = property(new, b"pPr")?;
        let mut formatted = Vec::new();
        self.format(
            at,
            old,
            new,
            (before.clone(), after.clone()),
            "pPr",
            &mut formatted,
        )?;
        if old[before.end.max(head(old)?)..] == new[after.end.max(head(new)?)..] {
            return Ok(formatted);
        }
        // The paragraph setter changes the direct text slots in place.
        // Check each boundary, including every non-run sibling, before
        // preserving a run as a deletion at that slot.
        let mut runs = Vec::new();
        children(old, &mut |name, r| {
            if name != b"pPr" {
                runs.push((name == b"r", r));
            }
            Ok(())
        })?;
        let mut runs = runs.into_iter();
        let mut cursor = 0;
        let mut out = Vec::new();
        let blocked = || {
            refusal(
                "the paragraph contains changed inline markup. Track its text with find or select an individual run",
            )
        };
        children(&formatted, &mut |name, r| {
            if name == b"pPr" {
                return Ok(());
            }
            let (run, previous) = runs.next().ok_or_else(blocked)?;
            if old[previous.clone()] != formatted[r.clone()] {
                if !run || name != b"r" {
                    return Err(blocked());
                }
                out.extend_from_slice(&formatted[cursor..r.start]);
                self.run(
                    at + previous.start,
                    &old[previous],
                    &formatted[r.clone()],
                    &mut out,
                )?;
                cursor = r.end;
            }
            Ok(())
        })?;
        if runs.next().is_some() {
            return Err(blocked());
        }
        out.extend_from_slice(&formatted[cursor..]);
        Ok(out)
    }
}
