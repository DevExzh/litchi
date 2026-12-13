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

/// An unchanged field still owns its slots in the request. Resolve aliases
/// through the write registry and run the same setters for fields that can
/// overlap or constrain one another. Single-field authoring rules (positive
/// dimensions, presets and similar restrictions) apply only to changes.
pub(super) fn validate_request(
    kind: Kind,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<()> {
    use super::super::spec::*;
    use crate::registry::{Access, Entry};
    if props.len() < 2 {
        return Ok(());
    }
    let mut assigned = HashSet::new();
    let mut values = text::TextValues::default();
    let mut drawing = litchi_pptx::opened::DrawingFormat::default();
    for (key, value) in props.iter() {
        let name = key.as_str();
        let mut canonical = name;
        let mut reserve = |entry: &Entry<TextSetter>| -> Result<()> {
            canonical = entry.spec.name;
            let (Access::Set(setter) | Access::SetAndAdd(setter)) = entry.access else {
                return Ok(());
            };
            match setter {
                TextSetter::Font
                | TextSetter::FontLatin
                | TextSetter::FontEa
                | TextSetter::FontCs => {
                    // An empty producer typeface can be preserved but still
                    // conflicts with a different aggregate font assignment.
                    if let crate::PropValue::Text(face) = value {
                        return values.stage(setter, Some(Scalar::Text(face)), limits);
                    }
                },
                TextSetter::Margin(_)
                | TextSetter::Padding
                | TextSetter::Border(_)
                | TextSetter::AutoFit
                | TextSetter::FontScale
                | TextSetter::LineReduction
                | TextSetter::Drawing(
                    DrawingKey::Line
                    | DrawingKey::LineWidth
                    | DrawingKey::LineDash
                    | DrawingKey::LineJoin
                    | DrawingKey::MiterLimit,
                ) => {},
                _ => return Ok(()),
            }
            entry.prepare(Operation::Set, value, |setter, v| {
                values.stage(setter, v, limits)
            })
        };
        match kind {
            Kind::Shape | Kind::Placeholder => {
                if let Some((_, entry)) = SHAPE_WRITE_TABLE.lookup(name) {
                    if let Access::Set(ShapeSetter::Format(setter))
                    | Access::SetAndAdd(ShapeSetter::Format(setter)) = entry.access
                    {
                        reserve(&Entry {
                            spec: entry.spec,
                            access: Access::Set(setter),
                            constraint: entry.constraint,
                            clear: entry.clear,
                        })?;
                    } else {
                        canonical = entry.spec.name
                    }
                }
            },
            Kind::Run | Kind::LineBreak | Kind::Paragraph | Kind::Cell => {
                let field = match kind {
                    Kind::Cell => CELL_WRITE_TABLE.lookup(name),
                    Kind::Paragraph => PARAGRAPH_WRITE_TABLE.lookup(name),
                    _ => RUN_WRITE_TABLE.lookup(name),
                };
                if let Some((_, entry)) = field {
                    reserve(entry)?;
                }
            },
            Kind::Picture => {
                if let Some((_, entry)) = PICTURE_WRITE_TABLE.lookup(name) {
                    canonical = entry.spec.name;
                    if matches!(
                        entry.access,
                        Access::Set(PictureSetter::Drawing(_))
                            | Access::SetAndAdd(PictureSetter::Drawing(_))
                    ) {
                        entry.prepare(Operation::Set, value, |setter, v| {
                            if let PictureSetter::Drawing(key) = setter {
                                key.stage(&mut drawing, v)?;
                            }
                            Ok(())
                        })?;
                    }
                }
            },
            Kind::Connector => {
                super::super::frame::validate_drawing_assignment(name, value, &mut drawing)?
            },
            Kind::Table => {
                if let Some((_, entry)) = TABLE_WRITE_TABLE.lookup(name) {
                    canonical = entry.spec.name
                }
            },
            Kind::Chart => {
                if let Some((_, entry)) = CHART_WRITE_TABLE.lookup(name) {
                    canonical = entry.spec.name
                }
            },
            Kind::Theme => {
                if let Some((_, entry)) = THEME_WRITE_TABLE.lookup(name) {
                    canonical = entry.spec.name
                }
            },
            Kind::Hyperlink => {
                if let Some((_, entry)) = HYPERLINK_WRITE_TABLE.lookup(name) {
                    canonical = entry.spec.name
                }
            },
            _ => {},
        }
        if !assigned.insert(canonical.to_ascii_lowercase()) {
            return Err(error(
                Code::InvalidArgument,
                "a property was assigned more than once",
            )
            .with_property_wire(canonical.to_owned()));
        }
    }
    values.validate_dependencies()?;
    drawing.validate().map_err(native_error)
}

pub(super) fn charge(value: &crate::PropValue<'_>) -> usize {
    match value {
        crate::PropValue::Text(text) => text.len(),
        _ => size_of::<crate::PropValue<'_>>(),
    }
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
        let mut selected = None;
        let mut visit = |node: Node<'_>| -> Result<bool> {
            if let Some(kind) = selected
                && kind != node.element()
            {
                // Heterogeneous selectors require ordinary admission.
                return Ok(false);
            }
            selected = Some(node.element());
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
        let Some(kind) = selected else {
            return Ok(None);
        };
        validate_request(kind, props, limits)?;
        let mut bytes = 0usize;
        let mut remaining = Props::new();
        for (same, (key, value)) in unchanged.into_iter().zip(props.iter()) {
            if same {
                bytes = bytes.saturating_add(charge(value));
            } else {
                remaining.push(key.reborrow(), value.reborrow());
            }
        }
        bound(
            LimitKind::ExpandedTargets,
            count,
            limits.max_expanded_targets(),
        )?;
        let reserved = count.saturating_mul(bytes);
        bound(LimitKind::StagedBytes, reserved, limits.max_staged_bytes())?;
        if remaining.is_empty() {
            canonical_noop(self, count, native_snapshot_budget(limits)).map(Some)
        } else {
            // Fields omitted from the native assignments still belong to
            // this mutation. Give its writer only the unspent allowance.
            let remaining_limits = limits.with_staged_budget(limits.max_staged_bytes() - reserved);
            self.set_inner(target.clone(), remaining, &remaining_limits)
                .map(Some)
        }
    }
}
