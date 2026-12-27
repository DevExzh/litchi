//! Extra paragraph units and character formatting on a mark. They have
//! commands of their own, which a dump near a limit can leave out.
use super::super::BatchItem;
use super::{Out, Props};
use litchi_core::selector::limits::MAX_ALTERNATIVES;

#[derive(Default)]
pub(super) struct Paragraphs {
    groups: Vec<(Props<'static>, Vec<String>)>,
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

/// Whether a command writes nothing but the extra settings.
pub(super) fn is_extra(item: &BatchItem<'_>) -> bool {
    item.path.is_some()
        && item.props.as_ref().is_some_and(|props| {
            !props.is_empty() && props.iter().all(|(key, _)| optional(key.as_str()))
        })
}

impl Paragraphs {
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

    pub(super) fn emit(self, out: &mut Out, story_start: usize, appended: usize) {
        if self.groups.is_empty() {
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
