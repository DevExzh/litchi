//! Metadata and embedded Graph workbooks have their own CFB editors. Plan
//! the presentation changes on the original nodes, then retain just the
//! endpoints of the two private edits as one undo step.
use super::{
    Kind, LimitKind, Node, Ppt, Props, Result, SemanticLimits, SidePatch, StepPatch, WriteCommit,
    bound, chart,
};

pub(super) enum Storage {
    Metadata,
    Graph,
}

impl Storage {
    fn owns(&self, name: &str) -> bool {
        match self {
            Self::Metadata => super::super::spec::METADATA_KEYS
                .iter()
                .any(|k| name.eq_ignore_ascii_case(k)),
            Self::Graph => chart::setting(name),
        }
    }

    pub(super) fn split<'p>(
        nodes: &[Node<'_>],
        props: &'p Props<'_>,
    ) -> Option<(Self, Props<'p>, Props<'p>)> {
        if props.len() < 2 {
            return None;
        }
        let owner = match nodes {
            [node] if node.element() == Kind::Presentation => Self::Metadata,
            [node]
                if node.element() == Kind::Chart
                    && props.iter().any(|(k, _)| k.eq_ignore_ascii_case("zorder")) =>
            {
                Self::Graph
            },
            _ => return None,
        };
        let mut side = Props::new();
        let mut primary = Props::new();
        for (key, value) in props.iter() {
            let part = if owner.owns(key.as_str()) {
                &mut side
            } else {
                &mut primary
            };
            part.push(key.reborrow(), value.reborrow());
        }
        (!side.is_empty() && !primary.is_empty()).then_some((owner, side, primary))
    }

    pub(super) fn apply(
        &self,
        file: &Ppt,
        nodes: &[Node<'_>],
        side: &Props<'_>,
        limits: &SemanticLimits,
        budget: usize,
    ) -> Result<WriteCommit> {
        match self {
            Self::Metadata => file.set_root_metadata(side, &limits.with_snapshot_budget(budget)),
            Self::Graph => chart::set(file, nodes, side, limits, budget).map_err(|error| {
                // An unavailable Graph storage cannot take any setting. A
                // value error belongs to its own field, never a neighbour.
                if (error.code() == crate::Code::UnsupportedCapability
                    || side.len() == 1 && error.code() == crate::Code::InvalidValue)
                    && let Some((key, _)) = side.iter().next()
                {
                    return super::presentation::named_error(error, key.as_str());
                }
                super::text::authored_key(error, side)
            }),
        }
    }

    pub(super) fn join(
        &self,
        first: WriteCommit,
        mut last: WriteCommit,
        budget: usize,
    ) -> Result<WriteCommit> {
        if first.patch.before() == first.patch.after() {
            return Ok(last);
        }
        if last.patch.before() == last.patch.after() {
            return Ok(first);
        }
        let before = first.patch.before();
        let after = last.patch.after();
        let bytes = crate::format::ole_metadata::snapshot_bytes(before, after);
        bound(LimitKind::SnapshotBytes, bytes, budget)?;
        last.patch = StepPatch::Metadata(match self {
            Self::Graph => SidePatch::Chart {
                before: before.to_vec(),
                after: after.to_vec(),
            },
            Self::Metadata => SidePatch::Combined {
                before: before.to_vec(),
                after: after.to_vec(),
            },
        });
        last.before = first.before;
        last.operations = last.operations.saturating_add(first.operations);
        last.snapshot_bytes = bytes;
        Ok(last)
    }
}
