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

pub(super) fn matches_report(node: &Node<'_>, name: &str, wanted: &crate::PropValue<'_>) -> bool {
    if wanted.is_null() {
        return false;
    }
    let name = if name.eq_ignore_ascii_case("gridspan") && matches!(node.item(), Item::Cell(_)) {
        "colspan"
    } else {
        name
    };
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
    // A shared visibility switch and an individual axis assignment can
    // overlap. A number format can still be linked to the source cells.
    if matches!(node.item(), Item::Axis(item) if item.summary.extended)
        || (matches!(
            spec.name,
            "catAxisVisible" | "valAxisVisible" | "axisNumFmt" | "axisFont" | "title" | "legend"
        ) && matches!(node.item(), Item::Tree(tree) if tree.kind == Kind::Chart
                && tree.chart(node.file()).ok().flatten().is_some_and(|s| s.extended)))
    {
        return false;
    }
    // An outlined negative column can report the requested RGB while Office
    // still inverts it. The chart writer also checks the point's inversion.
    if matches!(node.item(), Item::Tree(tree) if tree.kind == Kind::Chart)
        && spec.name.starts_with("point")
        && spec.name.ends_with(".color")
    {
        return false;
    }
    // A slide frame and its fallback picture have separate transforms.
    // Only slide edits can synchronize them. Masters and layouts keep the
    // ordinary comparison so their reported values remain exact no-ops.
    if matches!(node.item(), Item::Tree(tree) if tree.kind == Kind::Ole && tree.container.slide().is_some())
        && matches!(spec.name, "x" | "y" | "width" | "height")
    {
        return false;
    }
    // Navigation reads namespace bindings as spelled. When an element in
    // the target's text body is bound to DrawingML through a binding
    // spelled with a reference, a decoding reader sees paragraphs, runs or
    // property blocks that the reported value of a text property does not
    // cover: the native writer decides whether anything changes.
    let handle = match node.item() {
        Item::Tree(tree) => Some(&tree.handle),
        Item::Cell(cell) | Item::Row(cell) => Some(&cell.table.handle),
        Item::Paragraph(text) | Item::Run(text) => Some(&text.shape.handle),
        _ => None,
    };
    // Paragraph properties are owned by paragraphs and their property
    // blocks; run properties also by runs and their property blocks.
    let owners: &[&[u8]] = if matches!(node.item(), Item::Paragraph(_)) && spec.name == "lang" {
        &[b"p", b"pPr", b"defRPr"]
    } else if spec.name == "tabs" {
        &[b"p", b"pPr", b"tabLst", b"tab"]
    } else if crate::format::pptx::spec::RUN_WRITE_TABLE
        .lookup(spec.name)
        .is_some()
    {
        &[b"p", b"r", b"br", b"fld", b"rPr", b"endParaRPr"]
    } else if crate::format::pptx::spec::PARAGRAPH_WRITE_TABLE
        .lookup(spec.name)
        .is_some()
    {
        &[b"p", b"pPr"]
    } else {
        &[]
    };
    if !owners.is_empty()
        && let Some(handle) = handle
        && handle.binds_text_through_references(owners)
    {
        // A paragraph value every paragraph a decoding reader sees already
        // reports is satisfied; anything else is left to the native writer.
        return matches!(node.item(), Item::Tree(_))
            && decoded_paragraphs_report(handle, spec.name, wanted);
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
    // Compare the reported order before the tab setter sorts new stops.
    if spec.name == "tabs"
        && let crate::node::Value::List(stops) = &current
        && let crate::PropValue::Text(input) = wanted
    {
        fn parts(stop: &str) -> (&str, Option<&str>) {
            match stop.split_once(':') {
                Some((pos, align)) => (pos.trim(), Some(align.trim())),
                None => (stop.trim(), None),
            }
        }
        return if stops.is_empty() {
            input.trim().is_empty()
        } else {
            input
                .split(',')
                .map(parts)
                .eq(stops.iter().map(|s| parts(s)))
        };
    }
    let requested = wanted.to_string();
    let same = current.as_scalar().display(Some(spec.ty)).to_string() == requested
        || current.to_string() == requested
        || paint::equivalent(spec.name, wanted, &current);
    if same
        && !owners.is_empty()
        && let Item::Tree(tree) = node.item()
        && tree.container.slide().is_none()
        && tree.handle.view().placeholder().is_some()
        && super::super::effective::different_default(tree, spec.name, &current)
    {
        return false;
    }
    // A frame can advertise an extent that disagrees with its grid. The
    // row and column sizes then still need to be synchronized.
    if same
        && let (Item::Tree(tree), crate::node::Value::Length(size)) = (node.item(), &current)
        && tree.kind == Kind::Table
        && matches!(spec.name, "width" | "height")
    {
        return super::super::rows::grid_matches(tree, spec.name, size.emu()).unwrap_or(false);
    }
    // A single-key projection can see a value in a competing property
    // block even though the complete format is unreadable. In that case
    // leave the assignment for the native owner check.
    same && (!matches!(node.item(), Item::Tree(_)) || node.format_member().is_ok())
}

impl Pptx {
    pub(super) fn apply_request(
        &self,
        target: TargetArg<'_>,
        props: Props<'_>,
        limits: &SemanticLimits,
        request: &mut Request,
    ) -> Result<Commit> {
        if !candidate(&target, &props) && target.path().is_some() {
            return self.set_admitted(target, props, limits, request);
        }
        let mut unchanged = vec![true; props.len()];
        let mut count = 0usize;
        let mut visit = |node: Node<'_>| -> Result<()> {
            count = count.saturating_add(1);
            bound(
                LimitKind::ExpandedTargets,
                count,
                limits.max_expanded_targets(),
            )?;
            for (same, (key, requested)) in unchanged.iter_mut().zip(props.iter()) {
                if *same {
                    *same = matches_report(&node, key.as_str(), requested);
                }
            }
            Ok(())
        };
        let nav = Nav::new(self);
        if let Some(path) = target.path() {
            if let Ok(node) = crate::path::resolve::get(&nav, path) {
                visit(node)?;
            }
        } else if let Some(query) = target.query() {
            let walk = crate::query::run(nav, query)?;
            if walk.plan().diagnostics().is_empty() {
                for node in walk {
                    visit(node?)?;
                }
            }
        }
        if count == 0 {
            return self.set_admitted(target, props, limits, request);
        }
        request.expand(count, limits)?;
        request.retain_dependents(&mut unchanged);
        if unchanged.iter().all(|v| *v) {
            return canonical_noop(self, count, native_snapshot_budget(limits));
        }
        if !unchanged.iter().any(|v| *v) {
            return self.set_admitted(target, props, limits, request);
        }
        let mut remaining = Props::new();
        for (same, (key, value)) in unchanged.into_iter().zip(props.iter()) {
            if !same {
                remaining.push(key.reborrow(), value.reborrow());
            }
        }
        self.set_admitted(target, remaining, limits, request)
    }
}

/// Whether every paragraph of the shape `handle`, as a reader that decodes
/// character references in namespace declarations sees its text body,
/// reports `wanted` for the paragraph property `name`.
fn decoded_paragraphs_report(
    handle: &litchi_pptx::shape::owned::Handle,
    name: &str,
    wanted: &crate::PropValue<'_>,
) -> bool {
    use crate::format::pptx::spec::{PARAGRAPH_WRITE_TABLE, ParagraphKey};
    let Some(key) = PARAGRAPH_WRITE_TABLE
        .lookup(name)
        .and_then(|(index, _)| ParagraphKey::at(index))
    else {
        return false;
    };
    let Ok(Some(body)) = handle.decoded_text_body() else {
        return false;
    };
    let requested = wanted.to_string();
    !body.paragraphs.is_empty()
        && body.paragraphs.iter().all(|paragraph| {
            super::super::text::paragraph_properties_value(&paragraph.properties, key).is_some_and(
                |value| {
                    value.as_scalar().display(None).to_string() == requested
                        || value.to_string() == requested
                },
            )
        })
}
