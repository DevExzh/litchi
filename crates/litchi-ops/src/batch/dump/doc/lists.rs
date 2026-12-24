//! Replay the list definitions and instances first, and then assign them to
//! the paragraphs after text and styles, as a single run of direct layouts.
use super::{Out, Props, SemanticLimits};
use crate::Key;
use crate::error::Result;
use crate::format::doc::replay_lists;
use litchi_doc::parts::numbering::ParagraphListBinding;

#[derive(Default)]
pub(in crate::batch::dump) struct Bindings {
    items: Vec<(String, u32, u8)>,
    /// A paragraph in a list that the replay does not write.
    skipped: bool,
}

impl Bindings {
    pub(in crate::batch::dump) fn record(&mut self, path: &str, b: ParagraphListBinding<'_>) {
        if path.starts_with("/body/p[") {
            self.items.push((path.to_owned(), b.lfo_id, b.level));
        } else {
            self.skipped = true;
        }
    }
}

/// Add the lists of the document. This precedes the font declaration, which
/// covers the fonts of the numbers.
pub(in crate::batch::dump) fn emit(out: &mut Out, source: &crate::format::doc::Doc) -> Result<()> {
    let Bindings { items, mut skipped } = std::mem::take(&mut out.doc_lists);
    let limits = SemanticLimits::default();
    let mut left = (limits.max_operations()).saturating_sub(out.items.len() + items.len());
    // Leave room for the settings.
    left = left.saturating_sub(2);
    let mut lists = replay_lists(source, None)?;
    if lists.as_ref().is_some_and(|lists| lists.items.len() > left) {
        let used = items.iter().map(|(_, number, _)| *number).collect();
        lists = replay_lists(source, Some(&used))?;
    }
    let Some(lists) = lists else {
        return Ok(());
    };
    let history = super::estimated_history(out, &Props::new(), &limits);
    if lists.items.len() > left
        || history.saturating_add((items.len() + lists.items.len()) * 2048)
            > limits.max_snapshot_bytes()
    {
        super::warn(
            out,
            "dump skipped DOC numbering to keep replay within its limits",
        );
        return Ok(());
    }
    let added = lists.items.len();
    for (parent, kind, props) in lists.items {
        out.add(&parent, kind, props);
    }
    // The font declaration stays first.
    out.items[1..].rotate_right(added);
    out.doc_font_indices.extend(lists.fonts);
    for (path, number, level) in items {
        match lists.numbers.get(&number) {
            Some(&(number, deep)) if deep || level == 0 => out.set(
                &path,
                Props::new()
                    .with(Key::wire("numId"), number)
                    .with(Key::wire("numLevel"), i64::from(level)),
            ),
            _ => skipped = true,
        }
    }
    if let Some((element, key)) = lists.lost {
        super::warn_key(
            out,
            format!("dump skipped parts of DOC numbering, the first `{key}` of `{element}`"),
            key,
        );
    } else if skipped {
        super::warn(
            out,
            "dump skipped DOC numbering outside the body paragraphs",
        );
    }
    Ok(())
}
