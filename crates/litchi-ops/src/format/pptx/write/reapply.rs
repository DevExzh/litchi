//! Preserve the exact wire value the same target exposed. Resolution and
//! resource checks still apply, but an unchanged field needs no conversion.
use super::super::Node;
use super::*;

pub(super) fn candidate(target: &TargetArg<'_>, props: &Props<'_>) -> bool {
    // A write-only body replacement has no corresponding format entry.
    // Leave large text-only runs on their cached path. Comments and notes
    // do expose a settable text property, so include them in the comparison.
    props.iter().any(|(key, value)| {
        !value.is_null()
            && (!key.as_str().eq_ignore_ascii_case("text")
                || !target
                    .path()
                    .and_then(|path| path.path().steps().last())
                    .is_some_and(|step| {
                        ["shape", "placeholder", "paragraph", "run", "tc"]
                            .iter()
                            .any(|n| step.name().eq_ignore_ascii_case(n))
                    }))
    })
}

fn matches_report(node: &Node<'_>, name: &str, wanted: &crate::PropValue<'_>) -> bool {
    if wanted.is_null() {
        return false;
    }
    let kind = node.element().spec();
    let capabilities = super::super::capability_props(kind.name()).unwrap_or(kind.props);
    let Some(spec) = capabilities
        .iter()
        .find(|spec| spec.name.eq_ignore_ascii_case(name))
    else {
        return false;
    };
    if !spec.access.get || !spec.access.set || spec.raw {
        return false;
    }
    // A chart and other extended projections can report properties
    // outside the base navigation table. Use the public format iterator
    // for those, retaining direct access for the hot shape keys.
    let current = match kind.prop(spec.name) {
        Some((index, _)) => node.prop_member(index).ok().flatten(),
        None => node
            .format_member()
            .ok()
            .and_then(|mut format| format.find(|p| p.key() == spec.name))
            .map(|p| p.into_value()),
    };
    // An unreadable property cannot establish equality. Its writer
    // still decides what dependencies an actual edit requires.
    let Some(current) = current else {
        return false;
    };
    let requested = wanted.to_string();
    current.as_scalar().display(Some(spec.ty)).to_string() == requested
        || current.to_string() == requested
        || paint::equivalent(spec.name, wanted, &current)
}

pub(super) fn any_reported(node: &Node<'_>, props: &Props<'_>) -> bool {
    props
        .iter()
        .any(|(key, value)| matches_report(node, key.as_str(), value))
}

impl Pptx {
    pub(super) fn keep_reported(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        if !candidate(target, props) {
            return Ok(None);
        }
        let mut unchanged = vec![true; props.len()];
        let mut count = 0;
        let mut visit = |node: Node<'_>| -> Result<bool> {
            count += 1;
            for (same, (key, requested)) in unchanged.iter_mut().zip(props.iter()) {
                if *same {
                    *same = matches_report(&node, key.as_str(), requested);
                }
            }
            Ok(unchanged.iter().any(|v| *v))
        };
        let nav = Nav::new(self);
        if let Some(path) = target.path() {
            let Ok(node) = crate::path::resolve::get(&nav, path) else {
                return Ok(None);
            };
            if !visit(node)? {
                return Ok(None);
            }
        } else if let Some(query) = target.query() {
            let walk = crate::query::run(nav, query)?;
            if !walk.plan().diagnostics().is_empty() {
                return Ok(None);
            }
            for node in walk {
                if !visit(node?)? {
                    return Ok(None);
                }
            }
        }
        if count == 0 {
            return Ok(None);
        }
        let mut seen = HashSet::new();
        let mut bytes = 0usize;
        let mut remaining = Props::new();
        for (same, (key, value)) in unchanged.into_iter().zip(props.iter()) {
            if !seen.insert(key.as_str().to_ascii_lowercase()) {
                return Ok(None);
            }
            if same {
                bytes = bytes.saturating_add(match value {
                    crate::PropValue::Text(text) => text.len(),
                    _ => size_of::<crate::PropValue<'_>>(),
                });
            } else {
                remaining.push(key.reborrow(), value.reborrow());
            }
        }
        bound(
            LimitKind::ExpandedTargets,
            count,
            limits.max_expanded_targets(),
        )?;
        bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
        if remaining.is_empty() {
            canonical_noop(self, count, native_snapshot_budget(limits)).map(Some)
        } else {
            self.set_inner(target.clone(), remaining, limits).map(Some)
        }
    }
}
