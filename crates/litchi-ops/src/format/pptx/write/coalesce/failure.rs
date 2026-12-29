//! Recover the first failing wire item after a native shape run is refused.
use super::{
    Editable, Item, NativeEdit, Position, Pptx, Scene, Scope, commit_native, native_error,
    new_native_edit_with_snapshot_budget, stage_all, stage_one,
};
use crate::{Code, Error, Result};

fn replay_prefix(
    base: &Pptx,
    source: &Editable,
    items: &[Item],
    remaining_snapshot: usize,
    single_last: bool,
    inspect_parts: bool,
) -> Result<Option<Pptx>> {
    #[cfg(test)]
    PREFIX_PASSES.with(|count| count.set(count.get() + 1));
    let mut edit = new_native_edit_with_snapshot_budget(base, source, remaining_snapshot)?;
    let (batch, last) = items.split_at(items.len() - usize::from(single_last));
    stage_all(&mut edit, batch, &mut Vec::new())?;
    if let [item] = last {
        stage_one(&mut edit, &item.plan)?;
    }
    if inspect_parts && !single_last {
        return commit_native(base, source.clone(), edit, items.len())
            .map(|(after, _)| Some(after));
    }
    match edit {
        NativeEdit::Source(edit) => edit.commit().map_err(native_error).map(|_| None),
        NativeEdit::Eager(edit) => base.commit_splice(edit).map_err(native_error).map(|_| None),
    }
}

impl super::Run {
    /// A source revision may already contain a slide insertion or removal.
    /// Check its first formatting edit before planning the rest of the run:
    /// the topology patch can refuse even a perfectly valid local splice.
    pub(super) fn check_first_format(&self) -> Result<()> {
        if let [first] = self.items.as_slice()
            && first.plan.format.is_some()
            && matches!(&self.edit, NativeEdit::Source(edit) if edit.uses_topology_patch())
            && let Err(error) = replay_prefix(
                &self.base,
                &self.source,
                &self.items,
                self.max_snapshot_bytes,
                true,
                false,
            )
            && !super::super::capacity::slide_limit(&error)
        {
            return Err(error.with_item(first.index));
        }
        Ok(())
    }
}

pub(super) fn locate_failure(
    base: &Pptx,
    items: &[Item],
    error: Error,
    remaining_snapshot: usize,
    custom_snapshot_limit: bool,
) -> Error {
    let Some(first) = items.first() else {
        return error;
    };
    if matches!(
        error.code(),
        Code::IoError | Code::Cancelled | Code::InternalError | Code::DocumentProtected
    ) {
        return error.with_item(first.index);
    }
    let source = match if base.signature() == crate::format::signature::Signature::Signed {
        base.editable_owner_for_write()
    } else {
        base.editable_owner()
    } {
        Ok(source) => source,
        Err(error) => return error.with_item(first.index),
    };
    if let Err(failure) = replay_prefix(base, &source, &items[..1], remaining_snapshot, true, false)
    {
        return failure.with_item(first.index);
    }
    if items.len() == 1 {
        return error.with_item(first.index);
    }
    let inspect_parts = custom_snapshot_limit
        || base.0.ooxml_limits != litchi_opc::SourceLimits::default()
        || (error.code() == Code::LimitExceeded && !additive_limit(&error, base, items));
    let (count, failure) = first_failure(base, items, error, |count, single| {
        replay_prefix(
            base,
            &source,
            &items[..count],
            remaining_snapshot,
            single,
            inspect_parts,
        )
    });
    failure.with_item(items[count - 1].index)
}

fn native_limit(error: &Error) -> Option<litchi_pptx::LimitKind> {
    match std::error::Error::source(error).and_then(|e| e.downcast_ref::<litchi_pptx::Error>()) {
        Some(litchi_pptx::Error::Limit { kind, .. }) => Some(*kind),
        _ => None,
    }
}

// Native replacement charges only add up. The slide reader also uses
// these byte limits for the resulting strings, so a shorter replacement
// can undo an overflow. Consult the original scene only on failure.
fn additive_limit(error: &Error, base: &Pptx, items: &[Item]) -> bool {
    use litchi_pptx::{CodecLimitKind, LimitKind};
    match native_limit(error) {
        Some(LimitKind::TextBytes | LimitKind::Codec(CodecLimitKind::Slides)) => return true,
        Some(LimitKind::Codec(CodecLimitKind::RetainedBytes | CodecLimitKind::TextBytes)) => {},
        _ => return false,
    }
    for run in items.chunk_by(|a, b| a.plan.target.slide == b.plan.target.slide) {
        if run.iter().all(|item| item.plan.text.is_none()) {
            continue;
        }
        let Ok(Some(scene)) = base.slide_scene(run[0].plan.target.slide) else {
            return false;
        };
        for item in run {
            let plan = &item.plan;
            let Some(new) = &plan.text else { continue };
            let Ok(Some(handle)) = scene.shape(Position::new(plan.target.position)) else {
                return false;
            };
            if plan.original_text.is_some()
                || handle.view().text().is_none_or(|old| new.len() < old.len())
            {
                return false;
            }
        }
    }
    true
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum SizeChange {
    Grows,
    Shrinks,
    Unknown,
}

// Compare actual splices, including XML escaping and formatting. A partial
// scope may share a shape with another plan. Only use the combined result
// for it if we know there was one assignment per shape.
fn size_change(before: &Scene, after: &Scene, item: &Item, distinct: bool) -> Option<SizeChange> {
    let plan = &item.plan;
    if plan.notes || (!distinct && (plan.original_text.is_some() || plan.scope() != Scope::Shape)) {
        return None;
    }
    let position = Position::new(plan.target.position);
    let size = |scene: &Scene| {
        let handle = scene.shape(position).ok()??;
        let shape = handle.view();
        Some((shape.xml().ok()?.len(), shape.text().map_or(0, str::len)))
    };
    let (old_xml, old_text) = size(before)?;
    let (new_xml, new_text) = size(after)?;
    if new_xml >= old_xml && new_text >= old_text {
        Some(SizeChange::Grows)
    } else if new_xml <= old_xml && new_text <= old_text {
        Some(SizeChange::Shrinks)
    } else {
        None
    }
}

// A successful probe can hide an oversized prefix only before a decrease.
// Check the start of each shrinking stretch in wire order. The first write
// to a part can add it to the snapshot even when it shortens the XML.
fn peaks<'a>(
    base: &'a Pptx,
    after: &'a Pptx,
    items: &'a [Item],
    low: usize,
) -> impl Iterator<Item = usize> + 'a {
    let distinct = items.windows(2).all(|w| w[0].plan.key() < w[1].plan.key());
    let mut scenes = None;
    let mut shrinking = false;
    items
        .iter()
        .enumerate()
        .skip(low + 1)
        .filter_map(move |(cut, item)| {
            let slide = item.plan.target.slide;
            if scenes.as_ref().is_none_or(|(id, _, _)| *id != slide) {
                shrinking = false;
                scenes = base
                    .slide_scene(slide)
                    .ok()
                    .flatten()
                    .zip(after.slide_scene(slide).ok().flatten())
                    .map(|(before, after)| (slide, before, after));
            }
            let change = scenes
                .as_ref()
                .and_then(|(_, before, after)| size_change(before, after, item, distinct))
                .unwrap_or(SizeChange::Unknown);
            let peak = match change {
                SizeChange::Grows => false,
                SizeChange::Shrinks => !shrinking,
                SizeChange::Unknown => true,
            };
            let previous = &items[cut - 1].plan;
            shrinking = change == SizeChange::Shrinks
                && previous.target.slide == slide
                && previous.change.at_staging()
                && !previous.notes;
            peak.then_some(cut)
        })
}

fn first_failure(
    base: &Pptx,
    items: &[Item],
    original: Error,
    mut replay: impl FnMut(usize, bool) -> Result<Option<Pptx>>,
) -> (usize, Error) {
    // A prefix must both stage and commit. Overlapping assignments close
    // the run, as do adds and removals, so a later assignment cannot replace
    // an invalid target or erase an earlier local formatting change.
    let mut low = 1;
    let mut high = items.len();
    let mut failure = original;
    'search: while high - low > 1 {
        let middle = low + (high - low) / 2;
        match replay(middle, false) {
            Ok(None) => low = middle,
            Ok(Some(after)) => {
                // Each extra cut is tested at most once. A failed peak
                // narrows the search to the preceding growth interval.
                for cut in peaks(base, &after, &items[..middle], low) {
                    if let Err(error) = replay(cut, false) {
                        failure = error;
                        high = cut;
                        continue 'search;
                    }
                    low = cut;
                }
                low = middle;
            },
            Err(error) => {
                failure = error;
                high = middle;
            },
        }
    }
    // The aggregate setter may have diagnosed a different item or used
    // its chunk operation name. Only the last item needs the single setter.
    (high, replay(high, true).err().unwrap_or(failure))
}

#[cfg(test)]
thread_local! {
    static PREFIX_PASSES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(super) static SINGLE_STAGES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{BatchItem, BatchMode, Key, Props};

    fn set_text(shape: usize, size: usize) -> BatchItem<'static> {
        let mut item = BatchItem::new("set");
        item.path = Some(format!("/slide[1]/shape[{shape}]").into());
        item.props = Some(Props::new().with(Key::wire("text"), "y".repeat(size)));
        item
    }

    fn with_retained_limit(bytes: &[u8], max: usize) -> crate::File {
        use litchi_pptx::{SourceBackedPresentation, shape::Limits};
        let d = Limits::DEFAULT;
        let limits = Limits::new(
            d.input_bytes(),
            d.output_bytes(),
            d.depth(),
            d.nodes(),
            d.shapes(),
            max,
        )
        .unwrap();
        let options = litchi_pptx::OpenOptions::default().shape_limits(limits);
        let source = SourceBackedPresentation::from_reader_with_options(bytes, options).unwrap();
        crate::File::Pptx(Pptx::from_source(source, &crate::OpenOptions::new()))
    }

    #[test]
    fn shorter_text_can_repair_a_retained_bytes_overflow() {
        let mut builder = litchi_pptx::builder::Builder::new().unwrap();
        let slide = builder.presentation().unwrap().add_slide().unwrap();
        for size in [1, 1, 4096, 1, 1] {
            slide.add_text_box(&"x".repeat(size), 0, 0, 914400, 914400);
        }
        let bytes = builder.build().unwrap().to_bytes().unwrap();
        let file = with_retained_limit(&bytes, 6148);
        let edits = [
            set_text(1, 2),
            set_text(2, 2048),
            set_text(3, 1),
            set_text(4, 2),
            set_text(5, 8192),
        ];
        let run = |n| file.batch(&edits[..n], BatchMode::Atomic);
        run(1).unwrap();
        assert_eq!(run(2).unwrap_err().item(), Some(1));
        run(3).unwrap();
        assert_eq!(run(5).unwrap_err().item(), Some(1));
    }

    #[test]
    fn retained_bytes_refusals_use_logarithmic_prefix_passes() {
        use litchi_pptx::{CodecLimitKind, LimitKind};
        const COUNT: usize = 64;
        const SIZE: usize = 4096;
        let mut builder = litchi_pptx::builder::Builder::new().unwrap();
        let slide = builder.presentation().unwrap().add_slide().unwrap();
        for _ in 0..COUNT {
            slide.add_text_box("x", 0, 0, 914400, 914400);
        }
        let bytes = builder.build().unwrap().to_bytes().unwrap();
        let edits = (1..=COUNT).map(|n| set_text(n, SIZE)).collect::<Vec<_>>();
        for index in [0, COUNT / 2, COUNT - 1] {
            // The text alone fits exactly. Retaining shape names as well
            // tips the specified prefix over the native string budget.
            let max = COUNT + (index + 1) * (SIZE - 1);
            let file = with_retained_limit(&bytes, max);
            PREFIX_PASSES.set(0);
            let failure = file.batch(&edits, BatchMode::Atomic).unwrap_err();
            assert_eq!(failure.item(), Some(index), "{failure}");
            assert_eq!(
                native_limit(&failure),
                Some(LimitKind::Codec(CodecLimitKind::RetainedBytes)),
                "{failure:?}"
            );
            let bound = if index == 0 {
                1
            } else {
                COUNT.ilog2() as usize + 2
            };
            assert!(
                (1..=bound).contains(&PREFIX_PASSES.get()),
                "{}",
                PREFIX_PASSES.get()
            );
        }
    }

    #[test]
    fn snapshot_search_checks_the_peak_before_a_shortening_edit() {
        use crate::{EditOptions, transaction::SemanticLimits};
        const COUNT: usize = 64;
        let mut builder = litchi_pptx::builder::Builder::new().unwrap();
        let slide = builder.presentation().unwrap().add_slide().unwrap();
        for n in 1..=COUNT {
            let size = if (24..=31).contains(&n) { 512 } else { 1 };
            slide.add_text_box(&"x".repeat(size), 0, 0, 914400, 914400);
        }
        let file = crate::open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap();
        let edits = (1..=COUNT)
            .map(|n| set_text(n, if n == COUNT { 8192 } else { 32 }))
            .collect::<Vec<_>>();
        let peak = file
            .batch(&edits[..23], BatchMode::Atomic)
            .unwrap()
            .diagnostics()
            .snapshot_bytes();
        let limits = SemanticLimits::builder()
            .max_snapshot_bytes(peak - 1)
            .unwrap()
            .build()
            .unwrap();
        let run = |n| {
            file.batch_with_options(
                &edits[..n],
                BatchMode::Atomic,
                EditOptions::new().semantic_limits(limits),
            )
        };
        run(22).unwrap();
        assert_eq!(run(23).unwrap_err().item(), Some(22));
        run(32).unwrap();
        PREFIX_PASSES.set(0);
        assert_eq!(run(COUNT).unwrap_err().item(), Some(22));
        assert!(PREFIX_PASSES.get() <= COUNT.ilog2() as usize + 3);
    }

    #[test]
    fn late_fill_refusal_uses_logarithmic_prefix_passes() {
        const COUNT: usize = 400;
        let mut builder = litchi_pptx::builder::Builder::new().unwrap();
        let slide = builder.presentation().unwrap().add_slide().unwrap();
        for _ in 0..COUNT {
            slide.add_rectangle(0, 0, 914400, 914400, None);
        }
        let bytes = builder.build().unwrap().to_bytes().unwrap();
        let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
        let name = litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap();
        let part = package.get_part_mut(&name).unwrap();
        let mut xml = std::str::from_utf8(part.blob()).unwrap().to_owned();
        let start = xml.rfind("<p:spPr>").unwrap();
        let end = xml.rfind("</p:spPr>").unwrap() + "</p:spPr>".len();
        xml.replace_range(start..end, "");
        part.set_blob(xml.into_bytes());
        let mut bytes = Vec::new();
        package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
        let file = crate::open_bytes(bytes).unwrap();
        let commands = (1..=COUNT).map(|n| {
            let mut item = BatchItem::new("set");
            item.path = Some(format!("/slide[1]/shape[{n}]").into());
            item.props = Some(Props::new().with(Key::wire("fill"), "#112233"));
            item
        });
        PREFIX_PASSES.set(0);
        SINGLE_STAGES.set(0);
        let error = file.batch(commands, BatchMode::Atomic).unwrap_err();
        assert_eq!(error.item(), Some(COUNT - 1));
        assert_eq!(error.code(), Code::UnsupportedType);
        let bound = COUNT.next_power_of_two().ilog2() as usize + 2;
        assert!((1..=bound).contains(&PREFIX_PASSES.get()));
        assert!(SINGLE_STAGES.get() <= 2);
    }
}
