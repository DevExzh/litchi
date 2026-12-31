//! Append cell values after rebuilding the paragraphs at their final paths.
use super::{Node, Out, Props, Result, metadata};
use crate::Key;
use litchi_odt::body::CellValue;

#[derive(Default)]
pub(in crate::batch::dump) struct Values {
    sets: Vec<(String, Props<'static>)>,
    omitted: bool,
    direct: usize,
    plain: Vec<usize>,
    levels: std::collections::HashMap<String, usize>,
}

// Record the run at the point where its paragraph path is known. After
// commands are grouped, adjacency no longer identifies the parent.
pub(in crate::batch::dump) fn record_plain(out: &mut Out, first: usize, path: &str) {
    if let [paragraph, run] = &out.items[first..]
        && paragraph.kind.as_deref() == Some("paragraph")
        && paragraph.props.is_none()
        && run.kind.as_deref() == Some("run")
        && run.parent.as_deref() == Some(path)
        && run.props.as_ref().is_some_and(|p| {
            p.len() == 1
                && p.get(Key::wire("text"))
                    .and_then(crate::PropValue::as_text)
                    .is_some_and(|s| s.len() <= 1024 && super::literal(s))
        })
    {
        out.values.plain.push(first + 1);
    }
}

pub(super) fn pack(out: &mut Out) {
    let plain = std::mem::take(&mut out.values.plain);
    if out.values.direct == 0 || plain.is_empty() {
        return;
    }
    for &i in &plain {
        let props = out.items[i].props.take();
        out.items[i - 1].props = props;
    }
    let mut remove = plain.into_iter().peekable();
    let mut index = 0;
    out.items.retain(|_| {
        let keep = remove.next_if_eq(&index).is_none();
        index += 1;
        keep
    });
}

pub(in crate::batch::dump) fn collect(
    out: &mut Out,
    node: &Node<'_>,
    path: &str,
    flattened: bool,
    first: usize,
) -> Result<()> {
    let Some(cell) = node
        .as_odt()
        .and_then(|n| n.leaf())
        .filter(|c| c.has_cell_value())
    else {
        return Ok(());
    };
    // An optional set must never change the replay's visible text or replace
    // formatted runs. Imported number styles can display a different string.
    let text = super::super::text(node)?;
    let Some(raw) = cell
        .cell_value()
        .filter(|raw| CellValue::parse(raw).is_some_and(|v| v.display() == text))
    else {
        out.values.omitted = true;
        return Ok(());
    };
    let mut props = Props::new().with(Key::wire("value"), raw.into_owned());
    if let Some(kind) = cell.attribute(litchi_odt::body::Attribute::ValueType) {
        props.push(Key::wire("type"), kind.into_owned());
    }
    if cell.has_cell_formula() {
        if let Some(formula) = cell
            .cell_formula()
            .filter(|_| !flattened)
            .and_then(|s| cell.writer_formula(&s))
            && let Some(level) = cell.formula_level()
        {
            out.values.levels.insert(path.to_owned(), level);
            props.push(Key::wire("formula"), formula);
        } else {
            out.values.omitted = true;
        }
    }
    // A plain run and its typed value can share the one command. The
    // existing paragraph and the value carry exactly the same text.
    if let [item] = &out.items[first..]
        && item.kind.as_deref() == Some("run")
        && item.props.as_ref().is_some_and(|p| {
            p.len() == 1
                && p.get(Key::wire("text")).and_then(crate::PropValue::as_text) == Some(&text)
        })
    {
        out.items.pop();
        out.set(path, props);
        out.values.direct += 1;
    } else {
        out.values.sets.push((path.to_owned(), props));
    }
    Ok(())
}

pub(in crate::batch::dump) fn finish(out: &mut Out) {
    if out.values.omitted {
        metadata::warn(
            out,
            "dump kept the displayed text but omitted an unsupported Writer value, formula or number format",
            Some("value"),
        );
    }
    let mut sets = std::mem::take(&mut out.values.sets);
    if !sets.is_empty() {
        // A section may have fallen back to plain text. Only keep values
        // for cell paragraphs still present in the published commands.
        let mut live = out
            .items
            .iter()
            .filter_map(|item| {
                let path = item.parent.as_deref().or(item.path.as_deref())?;
                let (cell, _) = path.rsplit_once("/p[")?;
                cell.contains("/tc[").then_some(cell)
            })
            .collect::<std::collections::HashSet<_>>();
        sets.reverse();
        sets.retain(|(path, _)| live.remove(path.as_str()));
        sets.reverse();
    }
    if sets.is_empty() && out.values.direct == 0 {
        return;
    }
    // Publish adjacent values together after creating all the grids. Put
    // input values before formulas even for a reference to a later row.
    let mut direct = Vec::new();
    if out.values.direct != 0 {
        direct.extend(out.items.extract_if(.., |item| {
            item.command == "set"
                && item.path.as_deref().is_some_and(|p| p.contains("/tc["))
                && item
                    .props
                    .as_ref()
                    .is_some_and(|p| p.get(Key::wire("value")).is_some())
        }));
    }
    let mut omitted = false;
    let limit = crate::transaction::SemanticLimits::default().max_operations();
    let room = limit.saturating_sub(out.items.len());
    if direct.len() > room {
        direct.truncate(room);
        omitted = true;
    }
    let start = out.items.len();
    out.items.extend(direct);
    let before = out.items.len();
    let count = sets.len();
    if count != 0 {
        for (path, props) in sets {
            out.set(&path, props);
        }
        metadata::limits::settle_tail(out, before);
    }
    if !out.values.levels.is_empty() {
        let mut order: Vec<_> = out.items[start..]
            .iter()
            .enumerate()
            .map(|(place, item)| {
                let level = item
                    .path
                    .as_deref()
                    .and_then(|path| out.values.levels.get(path));
                (level.copied().unwrap_or(0), place)
            })
            .collect();
        order.sort_unstable();
        let mut items: Vec<_> = out.items.drain(start..).map(Some).collect();
        out.items.extend(
            order
                .into_iter()
                .filter_map(|(_, place)| items[place].take()),
        );
    }
    if omitted || out.items.len() - before < count {
        metadata::warn(
            out,
            "dump skipped Writer cell values to stay within the replay limits",
            Some("value"),
        );
    }
}

#[cfg(test)]
#[test]
fn values_do_not_force_trial_replay_beside_ordinary_paragraphs() {
    use super::super::trial::REPLAYS;
    let paragraphs = "<text:p>ordinary paragraph</text:p>".repeat(700);
    let file=crate::open_bytes(format!(r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
    xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">
    <office:body><office:text>{paragraphs}<table:table table:name="T"><table:table-column/><table:table-row><table:table-cell office:value-type="float" office:value="35"><text:p>35</text:p></table:table-cell></table:table-row></table:table></office:text></office:body></office:document>"#).into_bytes()).unwrap();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert!(dump.items().iter().any(|i| {
        i.props
            .as_ref()
            .is_some_and(|p| p.get(Key::wire("value")).is_some())
    }));
    assert_eq!(REPLAYS.get(), 0);
}

#[test]
fn a_thousand_numbers_need_one_command_per_cell_and_no_trial() {
    use super::super::trial::REPLAYS;
    let row = r#"<table:table-row><table:table-cell office:value-type="float" office:value="35"><text:p>35</text:p></table:table-cell></table:table-row>"#;
    let rows = row.repeat(1000);
    let file=crate::open_bytes(format!(r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
    xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">
    <office:body><office:text><table:table table:name="T"><table:table-column/>{rows}</table:table></office:text></office:body></office:document>"#).into_bytes()).unwrap();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(REPLAYS.get(), 0);
    assert_eq!(dump.items().len(), 1003);
    for mode in [crate::BatchMode::Atomic, crate::BatchMode::BestEffort] {
        let copy = crate::create(litchi_core::FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert!(
            copy.value()
                .iter()
                .all(|r| matches!(r, crate::ItemResult::Applied(_)))
        );
        assert_eq!(copy.file().dump().unwrap().items(), dump.items());
    }
}
