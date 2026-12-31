//! Restore single-line notes after the drawings that need stable slide numbers.
use super::{ElementKind, FileFormat, History, Out, Props, SemanticLimits, Slide, push};
use crate::batch::dump::trial;

#[derive(Default)]
pub(super) struct Notes(Vec<(usize, String)>);

impl Notes {
    pub(super) fn collect(&mut self, page: &Slide<'_>, slide: usize) {
        let text = page
            .speaker_notes()
            .ok()
            .flatten()
            .and_then(|notes| notes.text().ok());
        if let Some(text) = text
            && !text.is_empty()
            && text.trim() == text
            && !text.contains(['\0', '\r', '\n', '\u{b}'])
            && text.encode_utf16().count() <= 32_767
        {
            self.0.push((slide, text.to_owned()));
        }
    }

    pub(super) fn write(
        self,
        out: &mut Out,
        history: &mut History,
        slides: usize,
        uncertain: bool,
    ) {
        if self.0.is_empty() {
            return;
        }
        let limits = SemanticLimits::default();
        let required = out.items.len();
        let metadata = out
            .items
            .last()
            .is_some_and(|i| i.path.as_deref() == Some("/metadata"));
        let start = required - usize::from(metadata);
        let count = self.0.len();
        // Each slide and notes page takes an OfficeArt drawing ID, as
        // do the main and notes masters. A sparse deck can reach the
        // 12-bit drawing limit before it reaches the history limit.
        let mut near = uncertain || slides + count + 2 > 0x0ffe;
        for (slide, text) in self
            .0
            .into_iter()
            .take(limits.max_operations().saturating_sub(required))
        {
            // A revision appends the slide, a page, possibly the master,
            // and the document with its new list entry and drawing clusters.
            near |= !history.revision(&[slide], 8192 + 2 * text.len(), Some(128));
            let mut props = Props::new();
            push(&mut props, "text", text.into());
            out.add(&format!("/slide[{slide}]"), ElementKind::Notes, props);
        }
        if metadata {
            out.items[start..].rotate_left(1);
        }
        let limit = limits.max_snapshot_bytes();
        let reserve = if metadata { 33 << 20 } else { 0 };
        if near || history.total().saturating_add(reserve) > limit / 2 {
            let mut ranks = vec![0; start];
            ranks.extend(1..=(out.items.len() - required) as u32);
            ranks.resize(out.items.len(), 0);
            // Each page publishes separately. The prefix before the
            // failed page can fit, with metadata still required last.
            trial::settle_with(
                FileFormat::Ppt,
                &mut out.items,
                &mut ranks,
                true,
                true,
                &|items, _| {
                    let pages = items
                        .skip(start)
                        .take_while(|i| i.kind.as_deref() == Some("notes"))
                        .count();
                    limit.saturating_mul(pages + 1)
                },
                &mut |_, _, _| {},
            );
        }
        if out.items.len() - required < count {
            super::losses::warning(
                out,
                super::Code::LimitExceeded,
                "PPT dump leaves out speaker notes beyond the replay limits".into(),
            );
        }
    }
}

#[test]
fn one_page_beside_a_long_body_needs_no_trial() {
    use crate::{BatchMode, Key, NewNode};
    let blank = crate::create(FileFormat::Ppt).unwrap();
    let slide = NewNode::wire("slide").prop(Key::wire("text"), "Body\n".repeat(700) + "End");
    let file = blank.add("/", slide).unwrap().file;
    let notes = NewNode::wire("notes").prop(Key::wire("text"), "Speaker");
    let source = file.add("/slide[1]", notes).unwrap().file;
    trial::REPLAYS.set(0);
    let dump = source.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = blank.batch(dump.items(), mode).unwrap();
        let page = result.file().get("/slide[1]/notes").unwrap();
        assert_eq!(page.view().text().unwrap().as_deref(), Some("Speaker"));
    }
}

#[test]
fn near_the_limit_only_notes_are_optional() {
    let mut out = Out::new(FileFormat::Ppt);
    out.items.push(super::super::meta());
    out.add("/", ElementKind::Slide, Props::new());
    out.set("/metadata", Props::from_wire([("title", "Agenda")]));
    let mut history = History::default();
    assert!(history.admits(&Props::new()));
    assert!(history.revision(&[1], 60 << 20, None));
    trial::REPLAYS.set(0);
    let notes = Notes(vec![(1, "Duplicate".into()); 8]);
    notes.write(&mut out, &mut history, 1, false);
    assert!(trial::REPLAYS.get() > 0);
    assert_eq!(out.items.last().unwrap().path.as_deref(), Some("/metadata"));
    assert_eq!(
        out.items
            .iter()
            .filter(|i| i.kind.as_deref() == Some("notes"))
            .count(),
        1
    );
    assert!(
        out.warnings
            .iter()
            .any(|w| w.message().contains("speaker notes"))
    );
}
