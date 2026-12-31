//! Append cell values after rebuilding the paragraphs at their final paths.
use super::{BatchItem, Node, Out, Props, Result, metadata};
use crate::Key;
use litchi_odt::body::{CellPlace, CellValue, FormulaReads, NodeId};
use std::collections::{HashMap, HashSet};

/// The values wait beside the commands until all other content is planned.
/// The cells keep their plain text meanwhile, so a value never takes the
/// room of a section, heading or note.
#[derive(Default)]
pub(in crate::batch::dump) struct Values {
    sets: Vec<Typed>,
    omitted: bool,
    /// Whether a value can take the place of a run.
    direct: bool,
    plain: Vec<usize>,
    /// The cells that lose their value.
    missing: Vec<CellPlace>,
    /// The first cell of each table, under the path of the table.
    tables: HashMap<String, NodeId>,
}

struct Typed {
    cell: String,
    props: Props<'static>,
    /// Zero for an input, and more for a formula than for all that it reads.
    level: usize,
    place: Option<CellPlace>,
    reads: FormulaReads,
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

/// Move plain text into its paragraphs, which saves a command for each. Only a
/// body with too many commands needs that. Elsewhere it would change what else
/// fits, and a value must not cost any other content.
pub(super) fn pack(out: &mut Out) {
    let plain = std::mem::take(&mut out.values.plain);
    let limit = crate::transaction::SemanticLimits::default().max_operations();
    if !out.values.direct || plain.is_empty() || out.items.len() <= limit {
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
    let Some(cell) = node.as_odt().and_then(|n| n.leaf()) else {
        return Ok(());
    };
    // A later table takes the path of one that was left out. Without its
    // merged cells, the cells of a table have other names.
    if let Some(table) = path.strip_suffix("/tr[1]/tc[1]").filter(|_| !flattened) {
        out.values.tables.insert(table.to_owned(), cell.id());
    }
    if !cell.has_cell_value() {
        return Ok(());
    }
    // An optional set must never change the replay's visible text or replace
    // formatted runs. Imported number styles can display a different string.
    let text = super::super::text(node)?;
    let Some(raw) = cell
        .cell_value()
        .filter(|_| !cell.has_cell_note())
        .filter(|raw| CellValue::parse(raw).is_some_and(|v| v.display() == text))
    else {
        out.values.omitted = true;
        out.values.missing.extend(cell.cell_place());
        return Ok(());
    };
    let mut props = Props::new().with(Key::wire("value"), raw.into_owned());
    if let Some(kind) = cell.attribute(litchi_odt::body::Attribute::ValueType) {
        props.push(Key::wire("type"), kind.into_owned());
    }
    let mut level = 0;
    let mut reads = FormulaReads::default();
    if cell.has_cell_formula() {
        if let Some(formula) = cell
            .cell_formula()
            .filter(|_| !flattened)
            .and_then(|s| cell.writer_formula(&s))
            && let Some(depth) = cell.formula_level()
        {
            level = depth;
            reads = cell.formula_reads(&formula);
            props.push(Key::wire("formula"), formula);
        } else {
            out.values.omitted = true;
        }
    }
    out.values.direct |= matches!(&out.items[first..], [item] if plain_text(item) == Some(&text));
    out.values.sets.push(Typed {
        cell: path.to_owned(),
        props,
        level,
        place: cell.cell_place(),
        reads,
    });
    Ok(())
}

/// The text of a run without any formatting.
fn plain_text<'a>(item: &'a BatchItem<'_>) -> Option<&'a str> {
    let props = item.props.as_ref().filter(|props| props.len() == 1)?;
    (item.kind.as_deref() == Some("run"))
        .then(|| props.get(crate::keys::TEXT)?.as_text())
        .flatten()
}

/// Give the cells their values as far as these fit beside everything else.
pub(in crate::batch::dump) fn finish(out: &mut Out) {
    let mut sets = std::mem::take(&mut out.values.sets);
    let mut missing = std::mem::take(&mut out.values.missing);
    let mut omitted = out.values.omitted;
    // A section may have fallen back to plain text. Only keep values for
    // cells still present in the commands, with the run that is all of a cell.
    let mut live = HashMap::new();
    for (at, item) in out.items.iter().enumerate() {
        if let Some(path) = item.parent.as_deref().or(item.path.as_deref())
            && let Some((cell, _)) = path.rsplit_once("/p[")
            && cell.contains("/tc[")
        {
            live.entry(cell)
                .and_modify(|run| *run = None)
                .or_insert_with(|| plain_text(item).map(|text| (at, text)));
        }
    }
    let tables = std::mem::take(&mut out.values.tables);
    let present: HashSet<_> = live
        .keys()
        .filter_map(|cell| tables.get(cell.rsplit_once("/tr[")?.0).copied())
        .collect();
    let mut runs = Vec::new();
    sets.reverse();
    sets.retain(|set| {
        let Some(run) = live.remove(set.cell.as_str()) else {
            omitted = true;
            missing.extend(set.place);
            return false;
        };
        // The value replaces the run only if it shows the same text.
        let shown = set.props.get(Key::wire("value")).and_then(|raw| {
            let value = CellValue::parse(raw.as_text()?)?;
            Some(value.display().to_owned())
        });
        runs.push(run.filter(|(_, text)| shown.as_deref() == Some(*text)));
        true
    });
    // Writer would compute another result from the text of a missing input,
    // and a formula cannot name a table that was left out.
    let formula = |set: &&mut Typed| set.props.get(Key::wire("formula")).is_some();
    for set in sets.iter_mut().filter(formula) {
        if set
            .reads
            .tables()
            .iter()
            .any(|table| !present.contains(table))
            || missing.iter().any(|&place| set.reads.contains(place))
        {
            set.props.retain(&mut |key, _| key != "formula");
            omitted = true;
        }
    }
    let runs: Vec<_> = runs.into_iter().map(|run| run.map(|(at, _)| at)).collect();
    if omitted {
        metadata::warn(
            out,
            "dump kept the displayed text but omitted an unsupported Writer value, formula or number format",
            Some("value"),
        );
    }
    let mut sets: Vec<_> = sets.into_iter().zip(runs).rev().collect();
    // Write the inputs before the formulas, even for a reference to a later
    // row. What does not fit is then never the input of a kept formula.
    sets.sort_by_key(|(set, _)| set.level);

    let total = sets.len();
    let limit = crate::transaction::SemanticLimits::default().max_operations();
    let mut room = limit.saturating_sub(out.items.len());
    let mut most = 0;
    // The place among the values of the one that replaces each command.
    let mut replaced = vec![usize::MAX; out.items.len()];
    for (place, (_, run)) in sets.iter().enumerate() {
        match run {
            Some(at) => replaced[*at] = place,
            None if room == 0 => break,
            None => room -= 1,
        }
        most += 1;
    }
    let start = out.items.len();
    for (set, _) in sets.into_iter().take(most) {
        out.set(&set.cell, set.props);
    }
    let (items, values) = out.items.split_at(start);
    let fits = |count: usize| {
        let rest = items.iter().zip(&replaced);
        let rest = rest.filter(|(_, place)| **place >= count);
        metadata::limits::fits(rest.map(|(item, _)| item).chain(&values[..count]))
    };
    let mut kept = most;
    if !fits(most) {
        let mut high = most;
        kept = 0;
        while high > kept + 1 {
            let middle = kept.midpoint(high);
            if fits(middle) {
                kept = middle;
            } else {
                high = middle;
            }
        }
    }
    out.items.truncate(start + kept);
    let mut places = replaced.into_iter();
    out.items
        .retain(|_| places.next().is_none_or(|place| place >= kept));
    if kept < total {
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

#[cfg(test)]
#[test]
fn values_give_way_to_sections_headings_and_notes() {
    let mut inputs = 0;
    let mut table = |i: usize| {
        let mut rows = String::new();
        for _ in 0..8 {
            rows.push_str("<table:table-row>");
            for _ in 0..4 {
                inputs += 1;
                rows.push_str(&format!(r#"<table:table-cell office:value-type="float" office:value="{inputs}"><text:p>{inputs}</text:p></table:table-cell>"#));
            }
            rows.push_str("</table:table-row>");
        }
        format!(
            r#"<table:table table:name="T{i}"><table:table-column table:number-columns-repeated="4"/>{rows}</table:table>"#
        )
    };
    let mut body = String::new();
    for i in 0..60 {
        body.push_str(&format!(
            r#"<text:section text:name="S{i}"><text:h text:outline-level="1">Title {i}</text:h><text:p>Text {i}<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>Note {i}</text:p></text:note-body></text:note></text:p>{}</text:section>"#,
            table(i)
        ));
    }
    let dump = |xml: &str| {
        let file = crate::open_bytes(format!(r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><office:body><office:text>{xml}</office:text></office:body></office:document>"#).into_bytes()).unwrap();
        file.dump().unwrap()
    };
    let count = |dump: &crate::batch::Dump, kind: &str| {
        let items = dump.items().iter();
        items.filter(|i| i.kind.as_deref() == Some(kind)).count()
    };
    let typed = dump(&body);
    let plain = dump(
        &body
            .replace("float", "string")
            .replace("office:value=", "office:none="),
    );
    for kind in ["section", "heading", "footnote", "table"] {
        assert!(count(&typed, kind) > 0, "{kind}");
        assert_eq!(count(&typed, kind), count(&plain, kind), "{kind}");
    }
    for mode in [crate::BatchMode::Atomic, crate::BatchMode::BestEffort] {
        let blank = crate::create(litchi_core::FileFormat::Odt).unwrap();
        let copy = blank.batch(typed.items(), mode).unwrap();
        let mut results = copy.value().iter();
        assert!(results.all(|r| matches!(r, crate::ItemResult::Applied(_))));
    }
}
