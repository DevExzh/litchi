//! Classic conditional-format additions on a single worksheet share the
//! worksheet and stylesheet splice. Linked bars have their own writer.
use super::{
    DifferentialRef, DifferentialStyle, Formatting, Nav, NodePlacement, Props, Rule,
    SemanticLimits, Xlsx, apply_cf, cf_request, data_bars, feature_path, parent, part_edit_options,
    split,
};
use crate::batch::BatchOp;

/// Only explicit classic kinds and ranges join. Leave shorthand defaults
/// and extension settings to the ordinary add path.
pub(in crate::format::xlsx) fn classic(
    props: &Props<'_>,
    priority: i32,
    external_books: usize,
) -> Option<(Formatting, DifferentialStyle)> {
    if data_bars::requested(props) {
        return None;
    }
    let mut request = cf_request(
        super::rule_formula::Edit::Add(&String::new),
        props,
        None,
        external_books,
    )
    .ok()?;
    let kind = request.kind.take()?;
    let ranges = request.ranges.take()?;
    let mut rule = Rule::new(kind.kind, priority).ok()?;
    rule.percent = kind.percent;
    rule.bottom = kind.bottom;
    rule.above_average = !kind.below;
    apply_cf(&mut rule, &request, &ranges, true).ok()?;
    Some((Formatting::new(ranges, vec![rule]).ok()?, request.style))
}

pub(crate) fn rules_batch(
    file: &Xlsx,
    items: &[crate::BatchItem<'_>],
    limits: &SemanticLimits,
    at: &mut usize,
) -> Option<super::super::BatchWrite> {
    let budget = limits.max_snapshot_bytes();
    let source = file.editor_for_write_with_snapshot_limit(budget).ok()?;
    let path = crate::path::PathArg::parse(items.first()?.parent.as_deref()?).ok()?;
    let target = parent(&crate::path::resolve::get(&Nav::new(file), &path).ok()?).ok()?;
    if target.reference.is_some() {
        return None;
    }
    let external_books = source.workbook_ref().external_reference_ids().len();
    let mut edit = source
        .edit_conditional_formats_with_options(part_edit_options(&source, budget))
        .ok()?;
    let mut formats = edit.formats(target.sheet).ok()?;
    let mut priority = formats
        .iter()
        .flat_map(|f| &f.rules)
        .filter_map(|r| r.priority)
        .max()
        .unwrap_or(0);
    let fresh = formats.is_empty();
    let mut last = (usize::MAX, i32::MAX);
    let mut styles = Vec::new();
    let mut styled = Vec::new();
    let mut results = Vec::new();
    for (i, item) in items.iter().enumerate() {
        *at = i;
        let op = BatchOp::try_from(item).ok()?;
        // Only fold descending increases on rules just created by this
        // group. Their ordinal equals their old priority. All higher
        // priorities must have been vacated by a previous increase.
        if let BatchOp::Set { props, .. } = op {
            let [(key, crate::PropValue::Int(n))] = props.as_ref().as_slice() else {
                return None;
            };
            let next = i32::try_from(*n).ok()?;
            let (_, step) = item.path.as_deref()?.rsplit_once('/')?;
            let index = step
                .strip_prefix("cf[")?
                .strip_suffix(']')?
                .parse::<usize>()
                .ok()?;
            if !fresh
                || key.as_str() != "priority"
                || index == 0
                || index
                    != if last.0 == usize::MAX {
                        formats.len()
                    } else {
                        last.0 - 1
                    }
                || next <= index as i32
                || (last.0 != usize::MAX && next >= last.1)
            {
                return None;
            }
            formats.get_mut(index - 1)?.rules[0].priority = Some(next);
            last = (index, next);
            results.push((true, None));
            continue;
        }
        let BatchOp::Add { node, .. } = op else {
            return None;
        };
        if last.0 != usize::MAX {
            return None;
        }
        if !matches!(node.placement(), None | Some(NodePlacement::End)) {
            return None;
        }
        priority = priority.checked_add(1)?;
        let (format, style) = classic(node.props(), priority, external_books)?;
        if !style.is_empty() {
            styles.push(style);
            styled.push(formats.len());
        }
        results.push((
            true,
            Some(Box::new(feature_path(
                target.sheet,
                "cf",
                Some(formats.len()),
            ))),
        ));
        formats.push(format);
    }
    *at = items.len();
    if !styles.is_empty() {
        let start = edit.add_differentials(&styles).ok()?;
        for (n, index) in styled.into_iter().enumerate() {
            formats[index].rules[0].differential_format =
                Some(DifferentialRef::StylesIndex(start + n as u32));
        }
    }
    edit.set_formats(target.sheet, formats).ok()?;
    let (after, changed, charge) = split(edit.commit().ok()?);
    let commit = file
        .publish_with_limit(source, after, changed, charge, budget)
        .ok()?;
    Some((commit, results, Vec::new()))
}

#[cfg(test)]
#[test]
fn classic_operands_require_links_in_the_destination() {
    let props = Props::from_wire([
        ("type", "formula"),
        ("ref", "A1"),
        ("formula", "[1]Sheet1!A1>0"),
    ]);
    assert!(classic(&props, 1, 0).is_none());
    assert!(classic(&props, 1, 1).is_some());
}
