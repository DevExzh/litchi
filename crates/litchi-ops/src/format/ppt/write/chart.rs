//! Stage chart content separately from slide frame changes.

use super::super::elements::Element;
use super::super::spec::CHART_FRAME;
use super::{
    Node, Ppt, ShapeSetter, SidePatch, StepPatch, WriteCommit, bound, identity_commit, remaining,
    unsupported_target,
};
use crate::registry::{Access, Operation};
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::{Scalar, Tokens};
use crate::{Code, Error, Props, Result};
use litchi_core::FileFormat;
use litchi_ppt::embedded::object;
use litchi_xls::chart::{AxisKind, Graph, Property, ValueAxisChange};

pub(super) fn requested(props: &Props<'_>) -> bool {
    props.iter().any(|(k, _)| {
        CHART_FRAME
            .lookup(k.as_str())
            .is_some_and(|(_, entry)| matches!(entry.access, Access::Set(ShapeSetter::Graph)))
    })
}

fn settings<'a>(props: &'a Props<'_>) -> Result<(Vec<Property<'a>>, ValueAxisChange)> {
    static ORDER: Tokens = Tokens::new(
        "axisOrientation",
        &["minMax", "maxMin"],
        &[("false", 0), ("true", 1)],
    );
    static LINES: Tokens = Tokens::new(
        "gridlines",
        &["none", "true"],
        &[("false", 0), ("hide", 0), ("show", 1)],
    );
    let mut seen = 0u32;
    let mut changes = Vec::new();
    let mut scale = ValueAxisChange::default();
    let axis = AxisKind::ValueOrVertical;
    for (key, value) in props.iter() {
        let (i, entry) = CHART_FRAME
            .resolve(key.as_str())
            .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
        if seen & (1 << i) != 0 {
            return Err(Error::new(
                Code::InvalidArgument,
                "a chart property was assigned more than once",
            )
            .with_property_wire(entry.spec.name));
        }
        seen |= 1 << i;
        entry.prepare(Operation::Set, value, |setter, scalar| {
            if !matches!(setter, ShapeSetter::Graph) {
                return Err(unsupported_target(
                    "set slide frame properties separately from chart content",
                ));
            }
            let bad = || Error::new(Code::InvalidValue, "invalid chart property value");
            let flag =
                |tokens: &Tokens, text: &str| tokens.index(text).map(|n| n == 1).ok_or_else(bad);
            changes.push(match (i, scalar) {
                (7, _) => Property::Title(value.as_text().ok_or_else(bad)?),
                (14..=17, Some(Scalar::Number(n))) => {
                    let slot = match i {
                        14 => &mut scale.minimum,
                        15 => &mut scale.maximum,
                        16 => &mut scale.major_unit,
                        _ => &mut scale.minor_unit,
                    };
                    *slot = Some(n);
                    return Ok(());
                },
                (18 | 19, _) => Property::AxisTitle(
                    if i == 18 {
                        AxisKind::CategoryOrHorizontal
                    } else {
                        axis
                    },
                    value.as_text().ok_or_else(bad)?,
                ),
                (20, Some(Scalar::Int(v))) => Property::GapWidth(v.try_into().map_err(|_| bad())?),
                (21, Some(Scalar::Int(v))) => Property::Overlap(v.try_into().map_err(|_| bad())?),
                (22, Some(Scalar::Bool(v))) => Property::VaryColors(v),
                (23, Some(Scalar::Text(s))) => Property::Reversed(axis, flag(&ORDER, s)?),
                (24, Some(Scalar::Text(s))) => Property::MajorGridlines(axis, flag(&LINES, s)?),
                (25, Some(Scalar::Text(s))) => Property::MinorGridlines(axis, flag(&LINES, s)?),
                _ => return Err(bad()),
            });
            Ok(())
        })?;
    }
    Ok((changes, scale))
}

fn object_error(error: object::Error) -> Error {
    match error {
        object::Error::Refused(r) => unsupported_target(r.reason()),
        object::Error::Package(e) => e.into(),
        _ => unsupported_target("the embedded Graph object cannot be changed"),
    }
}

pub(super) fn set(
    file: &Ppt,
    nodes: &[Node<'_>],
    props: &Props<'_>,
    limits: &SemanticLimits,
    budget: usize,
) -> Result<WriteCommit> {
    if file.is_encrypted() {
        return Err(unsupported_target(
            "encrypted PPT chart edits are unsupported",
        ));
    }
    let (changes, scale) = settings(props).map_err(|e| e.with_format(FileFormat::Ppt))?;
    let mut targets = Vec::new();
    for node in nodes {
        let Some(Element::Chart { chart, .. }) = node.element_item() else {
            return Err(unsupported_target("select only chart objects"));
        };
        if chart.settings.is_empty() {
            return Err(unsupported_target(
                "select a standalone Microsoft Graph chart with supported records",
            ));
        }
        if remaining(node, props, limits)? != 0 {
            targets.push(&chart.info);
        }
    }
    if targets.is_empty() {
        return identity_commit(file, limits, budget);
    }
    bound(
        LimitKind::Operations,
        targets.len(),
        limits.max_operations(),
    )?;
    file.preflight_snapshot_bytes(budget, size_of::<object::Edit>())?;
    let package = file.editable_package_for_write()?;
    let mut edit = package.edit_objects().map_err(object_error)?;
    let reader = file.reader()?;
    let mut operations = 0;
    for info in targets {
        let book = litchi_ppt::chart::graph_book(reader, info.persist_id())?;
        let input = book
            .charts()
            .ok()
            .and_then(|mut c| c.next()?.ok())
            .ok_or_else(|| unsupported_target("missing Graph chart"))?;
        let updated = Graph::edit(input, &changes, scale).map_err(|e| match e {
            litchi_xls::Error::Refused(r)
                if r.kind() == litchi_core::edit::RefusalKind::InvalidValue =>
            {
                Error::new(Code::InvalidValue, r.reason()).with_format(FileFormat::Ppt)
            },
            litchi_xls::Error::Refused(r) => unsupported_target(r.reason()),
            _ => unsupported_target("cannot preserve this Graph workbook"),
        })?;
        if updated == input.as_bytes() {
            continue;
        }
        info.replace_graph_chart(reader, &mut edit, input, &updated)
            .map_err(object_error)?;
        operations += 1;
    }
    if operations == 0 {
        return identity_commit(file, limits, budget);
    }
    let commit = edit.commit().map_err(object_error)?;
    if !commit.diagnostics().changed() {
        return Err(unsupported_target("the Graph storage did not change"));
    }
    let (result, _) = commit.into_parts();
    let before = package.to_bytes()?;
    let after = result.to_bytes()?;
    let snapshot_bytes = crate::format::ole_metadata::snapshot_bytes(&before, &after);
    bound(LimitKind::SnapshotBytes, snapshot_bytes, budget)?;
    Ok(WriteCommit {
        before: file.clone(),
        after: file.with_package(result)?,
        operations,
        snapshot_bytes,
        patch: StepPatch::Metadata(SidePatch::Chart { before, after }),
    })
}
