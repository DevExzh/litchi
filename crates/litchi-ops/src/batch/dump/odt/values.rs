//! Append cell values after rebuilding the paragraphs at their final paths.
use super::{Node, Out, Props, Result, metadata};
use crate::Key;
use litchi_odt::body::CellValue;

#[derive(Default)]
pub(in crate::batch::dump) struct Values {
    sets: Vec<(String, Props<'static>)>,
    omitted: bool,
}

pub(in crate::batch::dump) fn collect(
    out: &mut Out,
    node: &Node<'_>,
    path: &str,
    flattened: bool,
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
            .filter(|s| !flattened && !s.contains('.'))
            .and_then(|s| cell.writer_formula(&s))
        {
            props.push(Key::wire("formula"), formula);
        } else {
            out.values.omitted = true;
        }
    }
    out.values.sets.push((path.to_owned(), props));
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
    let sets = std::mem::take(&mut out.values.sets);
    if sets.is_empty() {
        return;
    }
    let before = out.items.len();
    let count = sets.len();
    // Earlier optional edits have already settled. If they exhausted the
    // history estimate, keep their replay instead of trying the whole body
    // a second time just to add cached values.
    if metadata::limits::certainly_fits(&out.items) {
        for (path, props) in sets {
            out.set(&path, props);
        }
        metadata::limits::settle_tail(out, before);
    }
    if out.items.len() - before < count {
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
