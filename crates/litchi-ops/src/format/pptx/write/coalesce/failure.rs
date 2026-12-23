//! Recover the first failing wire item after a native shape run is refused.
use super::{
    Editable, Item, NativeEdit, Pptx, native_error, new_native_edit_with_snapshot_budget,
    stage_all, stage_one,
};
use crate::{Code, Error, Result};

fn replay_prefix(
    base: &Pptx,
    source: &Editable,
    items: &[Item],
    remaining_snapshot: usize,
    single_last: bool,
) -> Result<()> {
    #[cfg(test)]
    PREFIX_PASSES.with(|count| count.set(count.get() + 1));
    let mut edit = new_native_edit_with_snapshot_budget(base, source, remaining_snapshot)?;
    let (batch, last) = items.split_at(items.len() - usize::from(single_last));
    stage_all(&mut edit, batch, &mut Vec::new())?;
    if let [item] = last {
        stage_one(&mut edit, &item.plan)?;
    }
    match edit {
        NativeEdit::Source(edit) => edit.commit().map_err(native_error).map(|_| ()),
        NativeEdit::Eager(edit) => edit.commit().map_err(native_error).map(|_| ()),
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
        {
            replay_prefix(
                &self.base,
                &self.source,
                &self.items,
                self.max_snapshot_bytes,
                true,
            )
            .map_err(|error| error.with_item(first.index))?;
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
    let replay =
        |count, single| replay_prefix(base, &source, &items[..count], remaining_snapshot, single);
    // An edit that shrinks a part can bring a previously oversized prefix
    // back under a byte ceiling. In that case inspect prefixes in order;
    // do not infer that the earlier ones fit from the size of a later one.
    let constrained = custom_snapshot_limit
        || base.0.ooxml_limits != litchi_opc::SourceLimits::default()
        || (error.code() == Code::LimitExceeded && !slide_limit(&error));
    let (count, failure) = first_failure(items.len(), error, constrained, replay);
    failure.with_item(items[count - 1].index)
}

// Disjoint sets can add another touched slide but cannot remove one.
fn slide_limit(error: &Error) -> bool {
    use litchi_pptx::{CodecLimitKind, LimitKind};
    matches!(
        std::error::Error::source(error).and_then(|e| e.downcast_ref::<litchi_pptx::Error>()),
        Some(litchi_pptx::Error::Limit {
            kind: LimitKind::Codec(CodecLimitKind::Slides),
            ..
        })
    )
}

fn first_failure(
    len: usize,
    original: Error,
    constrained: bool,
    mut replay: impl FnMut(usize, bool) -> Result<()>,
) -> (usize, Error) {
    if let Err(error) = replay(1, true) {
        return (1, error);
    }
    if len == 1 {
        return (1, original);
    }

    // A prefix must both stage and commit. Overlapping assignments close
    // the run, as do adds and removals, so a later assignment cannot replace
    // an invalid target or erase an earlier local formatting change.
    let mut low = 1;
    let mut high = len;
    let mut failure = original;
    while high - low > 1 {
        let middle = if constrained {
            low + 1
        } else {
            low + (high - low) / 2
        };
        match replay(middle, false) {
            Ok(()) => low = middle,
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
