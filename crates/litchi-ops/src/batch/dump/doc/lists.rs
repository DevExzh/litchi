//! Replay lists after text and styles, as a single run of direct layouts.
//! Never rely on the blank document having the same numbering identities.
use super::{Out, Props, SemanticLimits};
use crate::Key;
use litchi_doc::parts::numbering::{NumberFormat, ParagraphListBinding};

#[derive(Default)]
pub(in crate::batch::dump) struct Bindings {
    items: Vec<(String, u32, u8, bool, u32)>,
    skipped: bool,
}

impl Bindings {
    pub(in crate::batch::dump) fn record(&mut self, path: &str, b: ParagraphListBinding<'_>) {
        let level = b.effective_level();
        let default = match level.number_format {
            NumberFormat::Arabic => level.number_text == format!("%{}.", b.level + 1),
            NumberFormat::Bullet => level.number_text == "•",
            _ => false,
        };
        if !default
            || level.follow_char != 0
            || b.effective_start_at() > 32767
            || !path.starts_with("/body/p[")
        {
            self.skipped = true;
            return;
        }
        self.items.push((
            path.to_owned(),
            b.lfo_id,
            b.level,
            level.is_bullet(),
            b.effective_start_at(),
        ));
    }
}

pub(in crate::batch::dump) fn emit(out: &mut Out, source: &crate::format::doc::Doc) {
    let Bindings { items, mut skipped } = std::mem::take(&mut out.doc_lists);
    let limits = SemanticLimits::default();
    if !items.is_empty() {
        let history = super::estimated_history(out, &Props::new(), &limits);
        if items.len() + out.items.len() > limits.max_operations()
            || history.saturating_add(items.len() * 2048) > limits.max_snapshot_bytes()
        {
            skipped = true;
        } else {
            let mut ids = std::collections::HashMap::new();
            for (path, id, level, bullet, start) in items {
                let mut props = Props::new().with(Key::wire("numLevel"), i64::from(level));
                if let Some(&(number, kind, depth, first)) = ids.get(&id) {
                    if kind != bullet || start != if level == depth { first } else { 1 } {
                        skipped = true;
                        continue;
                    }
                    props.push(Key::wire("numId"), number);
                } else {
                    let number = ids.len() as i64 + 1;
                    if number > 2046 {
                        skipped = true;
                        break;
                    }
                    ids.insert(id, (number, bullet, level, start));
                    props.push(
                        Key::wire("listStyle"),
                        if bullet { "bullet" } else { "ordered" },
                    );
                    props.push(Key::wire("start"), i64::from(start));
                }
                out.set(&path, props);
            }
            skipped |= source
                .parsed()
                .list_tables()
                .is_some_and(|t| t.overrides().len() != ids.len());
        }
    }
    if skipped {
        super::warn(
            out,
            "dump skipped DOC numbering outside the supported list formats or replay budget",
        );
    }
}
