//! Budget the original DOC commands first. Extra paragraph units and
//! character formatting on a mark must fit alongside every existing story.
use super::{Out, Props, SemanticLimits, warn};
use litchi_core::selector::limits::MAX_ALTERNATIVES;

#[derive(Default)]
pub(super) struct Paragraphs {
    groups: Vec<(Props<'static>, Vec<String>)>,
    operations: usize,
    story_offsets: Vec<usize>,
}

fn optional(key: &str) -> bool {
    key.starts_with("markRPr.")
        || matches!(
            key,
            "lineSpacing"
                | "spaceBeforeLines"
                | "spaceAfterLines"
                | "firstLineChars"
                | "hangingChars"
                | "leftChars"
                | "rightChars"
                | "textAlignment"
                | "textboxTightWrap"
        )
}

impl Paragraphs {
    pub(super) fn is_empty(&self) -> bool {
        self.groups.is_empty()
    }

    pub(super) fn collect(
        &mut self,
        path: &str,
        story_at: usize,
        props: Props<'static>,
    ) -> Props<'static> {
        if !props.iter().any(|(k, _)| optional(k.as_str())) {
            return props;
        }
        let mut extra = Props::new();
        let mut base = Props::new();
        for (key, value) in props {
            if optional(key.as_str()) {
                extra.push(key, value);
            } else {
                base.push(key, value);
            }
        }
        self.operations += extra.len();
        // Bound the search even on documents with unique settings on every
        // mark. Only combine body paths. Story paths use local numbering.
        if let Some(step) = path.strip_prefix("/body/") {
            if let Some((_, steps)) = self
                .groups
                .iter_mut()
                .rev()
                .take(MAX_ALTERNATIVES)
                .find(|(p, steps)| p == &extra && !steps[0].starts_with('/'))
            {
                steps.push(step.to_owned());
            } else {
                self.groups.push((extra, vec![step.to_owned()]));
            }
        } else {
            self.story_offsets
                .push(story_at + usize::from(!base.is_empty()));
            self.groups.push((extra, vec![path.to_owned()]));
        }
        base
    }

    pub(super) fn leave_out(self, out: &mut Out) {
        if !self.groups.is_empty() {
            warn(
                out,
                "dump skipped extra DOC paragraph formatting and marks to keep replay within its limits",
            );
        }
    }

    pub(super) fn emit(
        self,
        out: &mut Out,
        limits: &SemanticLimits,
        history: super::History,
        story_start: usize,
        appended: usize,
    ) {
        if self.groups.is_empty() {
            return;
        }
        let commands = self
            .groups
            .iter()
            .map(|(_, steps)| steps.len().div_ceil(MAX_ALTERNATIVES))
            .sum::<usize>();
        // A selector retains both snapshots. Later snapshots include all
        // preceding changes to pieces, formatting pages and the table stream.
        let tables = out.items.len().saturating_mul(64).saturating_mul(commands);
        let growth = self.operations.saturating_mul(256).saturating_add(tables);
        let image = history.image.saturating_add(growth);
        let additional = image.saturating_mul(2).saturating_mul(commands);
        if out.items.len().saturating_add(commands) > limits.max_operations()
            || history.operations.saturating_add(self.operations) > limits.max_operations()
            || growth > limits.max_staged_bytes()
            || history.bytes.saturating_add(additional) > limits.max_snapshot_bytes()
        {
            self.leave_out(out);
            return;
        }
        // Once fields, notes or runs split the paragraph, its layout may
        // no longer be independently writable. Weave the extra commands
        // into the staged stories at the point before each split. Appended
        // sections already supply their own trailing body paragraphs.
        let mut stories = out.items.split_off(story_start + appended).into_iter();
        let mut offsets = self.story_offsets.into_iter();
        let mut written = appended;
        for (props, steps) in self.groups {
            if steps[0].starts_with('/')
                && let Some(offset) = offsets.next()
            {
                out.items.extend(stories.by_ref().take(offset - written));
                written = offset;
                out.set(&steps[0], props);
                continue;
            }
            for chunk in steps.chunks(MAX_ALTERNATIVES) {
                out.set(&format!("/body/{}", chunk.join(", ")), props.clone());
            }
        }
        out.items.extend(stories);
    }
}
