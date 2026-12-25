//! Page and column breaks.
//!
//! A dump writes every break as a line break in the text of its run. The
//! type of the others follows once the paragraphs stand.
use super::{Node, Out, Result, warn};
use crate::transaction::SemanticLimits;
use crate::{BatchItem, Key, Props};

#[derive(Default)]
pub(in crate::batch::dump) struct Breaks {
    /// The path of each break on replay, with its type.
    typed: Vec<(String, &'static str)>,
    /// The breaks whose path on replay is not known.
    lost: usize,
}

impl Breaks {
    /// Note the breaks of the paragraph at `path`, whose dumped text is `text`.
    pub(in crate::batch::dump) fn note(
        out: &mut Out,
        paragraph: &Node<'_>,
        path: &str,
        text: &str,
    ) -> Result<()> {
        let lines = memchr::memchr_iter(b'\n', text.as_bytes()).count();
        let Some(paragraph) = paragraph.as_docx().filter(|_| lines != 0) else {
            return Ok(());
        };
        let types = paragraph.break_types()?;
        let typed = types.iter().enumerate();
        let typed = typed.filter_map(|(index, kind)| Some((index, (*kind)?)));
        let breaks = &mut out.docx_breaks;
        // A `w:cr` is a line of the text, but not a break. A carriage return
        // in the text itself is not, but replay writes a break for it.
        if types.len() != lines || text.contains('\r') {
            breaks.lost += typed.count();
            return Ok(());
        }
        breaks
            .typed
            .extend(typed.map(|(index, kind)| (format!("{path}/break[{}]", index + 1), kind)));
        Ok(())
    }

    pub(super) fn finish(out: &mut Out, body: &litchi_docx::Blocks) {
        let Self { typed, mut lost } = std::mem::take(&mut out.docx_breaks);
        if !typed.is_empty() {
            // Each edit can keep two snapshots of the body, which can take
            // twice the bytes of the source. New paragraphs and runs share
            // one edit.
            let limits = SemanticLimits::default();
            let shared = |item: &&BatchItem<'_>| {
                item.command == "add" && matches!(item.kind.as_deref(), Some("paragraph" | "run"))
            };
            let edits = out.items.iter().filter(|item| !shared(item)).count() + typed.len();
            let bytes = body.iter().map(|b| b.xml_bytes().len()).sum::<usize>() * 2 + 8192;
            if out.items.len() + typed.len() > limits.max_operations()
                || bytes > limits.max_snapshot_bytes() / edits / 2
            {
                lost += typed.len();
            } else {
                for (path, kind) in typed {
                    out.set(&path, Props::new().with(Key::wire("breakType"), kind));
                }
            }
        }
        if lost != 0 {
            warn(
                out,
                format!("dump writes {lost} page or column breaks as line breaks"),
            );
        }
    }
}
