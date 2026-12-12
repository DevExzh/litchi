//! Preserve a directly reported rich paint when the flat-color writer is reapplied.
use super::*;
use crate::value::{Base, Color, ColorContext};

fn rich_color(key: &str, value: &crate::PropValue<'_>) -> Option<Color> {
    if !["line", "highlight", "color", "fill"]
        .iter()
        .any(|k| key.eq_ignore_ascii_case(k))
    {
        return None;
    }
    let color = match value {
        crate::PropValue::Color(c) => *c,
        crate::PropValue::Text(s) => Color::parse(s, ColorContext::Drawing).ok()?,
        _ => return None,
    };
    (!matches!(color.base(), Base::Rgb(rgb) if rgb.alpha() == 255)
        || !color.transforms().is_empty())
    .then_some(color)
}

pub(super) fn has_rich_color(props: &Props<'_>) -> bool {
    props
        .iter()
        .any(|(k, v)| rich_color(k.as_str(), v).is_some())
}

impl Pptx {
    pub(super) fn keep_reported_paints(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        if !has_rich_color(props) {
            return Ok(None);
        }
        let mut colors: Vec<_> = props
            .iter()
            .filter_map(|(k, v)| Some((k.as_str(), rich_color(k.as_str(), v)?)))
            .collect();
        let mut count = 0;
        let mut visit = |node: super::super::Node<'_>| -> Result<()> {
            count += 1;
            super::super::structure::bound(
                LimitKind::ExpandedTargets,
                count,
                limits.max_expanded_targets(),
            )?;
            let (kind, tree) = match node.item() {
                Item::Tree(tree)
                    if matches!(tree.kind, Kind::Shape | Kind::Placeholder | Kind::Connector) =>
                {
                    (tree.kind, tree)
                },
                Item::Run(run) if run.cell == super::super::node::CellRef::NONE => {
                    (Kind::Run, &run.shape)
                },
                _ => {
                    colors.clear();
                    return Ok(());
                },
            };
            if tree.container.slide().is_none() || tree.handle.scene().is_rewritten() {
                colors.clear();
                return Ok(());
            }
            // Leave alias resolution, duplicate assignments and unsupported keys to ordinary admission.
            let mut seen = HashSet::new();
            if !props.iter().all(|(k, _)| {
                kind.spec()
                    .props
                    .iter()
                    .any(|p| p.name.eq_ignore_ascii_case(k.as_str()))
                    && seen.insert(k.as_str().to_ascii_lowercase())
            }) {
                colors.clear();
                return Ok(());
            }
            let mut retained = Vec::new();
            for (name, wanted) in colors.drain(..) {
                let Some(index) = kind
                    .spec()
                    .props
                    .iter()
                    .position(|p| p.name.eq_ignore_ascii_case(name))
                else {
                    continue;
                };
                let writable = match kind {
                    Kind::Shape | Kind::Placeholder => ["line", "highlight", "fill", "color"]
                        .iter()
                        .any(|k| k.eq_ignore_ascii_case(name)),
                    Kind::Connector => name.eq_ignore_ascii_case("color"),
                    Kind::Run => {
                        name.eq_ignore_ascii_case("highlight") || name.eq_ignore_ascii_case("color")
                    },
                    _ => false,
                };
                if writable && let Some(value) = node.prop_member(index)? {
                    let read = match value {
                        crate::node::Value::Color(c) => Some(c),
                        crate::node::Value::Text(s) => Color::parse(&s, ColorContext::Drawing).ok(),
                        _ => None,
                    };
                    if read.as_ref() == Some(&wanted) {
                        retained.push((name, wanted));
                    }
                }
            }
            colors = retained;
            Ok(())
        };
        let nav = Nav::new(self);
        if let Some(path) = target.path() {
            visit(crate::path::resolve::get(&nav, path)?)?;
        } else if let Some(query) = target.query() {
            let walk = crate::query::run(nav, query)?;
            if !walk.plan().diagnostics().is_empty() {
                return Ok(None);
            }
            for node in walk {
                visit(node?)?;
            }
        }
        if colors.is_empty() || count == 0 {
            return Ok(None);
        }
        let mut remaining = Props::new();
        for (k, v) in props.iter() {
            if !colors
                .iter()
                .any(|(name, _)| name.eq_ignore_ascii_case(k.as_str()))
            {
                remaining.push(k.reborrow(), v.reborrow());
            } else {
                super::super::structure::bound(
                    LimitKind::StagedBytes,
                    v.to_string().len(),
                    limits.max_staged_bytes(),
                )?;
            }
        }
        if remaining.is_empty() {
            canonical_noop(self, count, limits.max_snapshot_bytes()).map(Some)
        } else {
            self.set_inner(target.clone(), remaining, limits).map(Some)
        }
    }
}
