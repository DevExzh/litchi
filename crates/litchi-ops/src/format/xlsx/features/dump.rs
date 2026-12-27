//! Validate each replay candidate against the same grammar as an add.
use super::super::feature_write::{apply_validation, overlaps, rects};
use super::{
    Item, Node, SheetHandle, VALIDATION_KEYS, VALIDATION_PROPS, ValidationKey, Value,
    validation_value,
};
use crate::{Key, Props};
use litchi_xlsx::data_validation::{Source, Validation, ValidationType};

impl Node<'_> {
    pub(crate) fn dump_validations(
        &self,
        core: bool,
        other: &mut dyn FnMut(&'static str),
        add: &mut dyn FnMut(Props<'static>),
    ) -> Option<()> {
        let Item::Sheet(sheet) = self.item() else {
            return Some(());
        };
        if !sheet.handle.is_grid() {
            return Some(());
        }
        let hints = match &sheet.handle {
            SheetHandle::Source { sheet } => sheet.rule_markup(),
            SheetHandle::Eager { sheet, .. } => sheet.rule_markup(),
        }
        .ok()?;
        for (present, key) in [
            (hints.print_options, "print options"),
            (hints.page_setup, "page setup"),
            (hints.restrictions, "protection options"),
        ] {
            if present {
                other(key);
            }
        }
        if !hints.validations {
            return Some(());
        }
        let mut skipped = false;
        let mut prior = Vec::new();
        for collection in sheet.handle.validations().ok()? {
            // Add creates a core rule. Collection-wide switches and window
            // placement have no independent batch assignments.
            if core && (collection.source() != Source::Core || collection.disable_prompts()) {
                continue;
            }
            skipped |= collection.disable_prompts()
                || collection.x_window().is_some()
                || collection.y_window().is_some();

            for v in collection.validations() {
                let ranges = rects(v.sqref());
                // Bound intersection checks before parsing a second long list.
                if prior.len().saturating_add(ranges.len()) > 1024
                    || ranges.is_empty()
                    || overlaps(&prior, &ranges)
                {
                    skipped = true;
                    continue;
                }
                let mut props = Props::new();
                for (&key, field) in VALIDATION_KEYS.iter().zip(VALIDATION_PROPS) {
                    let Some(value) = validation_value(v, key) else {
                        continue;
                    };
                    let k = Key::wire(field.name);
                    match value {
                        Value::Bool(b) => props.push(k, b),
                        Value::Token(t) => props.push(k, t),
                        Value::Text(t)
                            if key == ValidationKey::Formula1
                                && v.validation_type() == ValidationType::List
                                && !t.starts_with('"') =>
                        {
                            props.push(k, format!("={t}"))
                        },
                        Value::Text(t) => props.push(k, t.into_owned()),
                        _ => {},
                    }
                }
                let mut new =
                    Validation::new(Source::Core, ValidationType::None, v.sqref().clone());
                if ["formula1", "formula2"].iter().any(|&k| {
                    props
                        .get(Key::wire(k))
                        .and_then(crate::PropValue::as_text)
                        .is_some_and(super::super::write::dump::external)
                }) || apply_validation(
                    &mut new,
                    &props,
                    crate::format::workbook::rule_formula::Edit::Add(&String::new),
                    0,
                )
                .is_err()
                {
                    skipped = true;
                    continue;
                }
                skipped |=
                    v.uid().is_some() || new.ime_mode() != v.ime_mode() || new.sqref() != v.sqref();
                prior.extend(ranges);
                add(props);
            }
        }
        (!skipped).then_some(())
    }
}

impl Node<'_> {
    #[cold]
    pub(crate) fn dump_note(
        &self,
        note: litchi_xlsx::workbook::comments::Comment,
    ) -> Props<'static> {
        let mut props = Props::new()
            .with(Key::wire("ref"), note.cell_ref)
            .with(Key::wire("author"), note.author);
        // Raw line breaks in a batch text property are document controls.
        // The note run editor takes JSON and preserves the actual characters.
        if !note.runs.is_empty()
            && note.runs.iter().all(|r| {
                r.font.size.is_none_or(|n| (1.0..=409.0).contains(&n))
                    && r.font
                        .name
                        .as_ref()
                        .is_none_or(|s| !s.is_empty() && s.len() <= 31)
            })
        {
            let runs = super::runs_json(&note.runs);
            if super::super::feature_write::note_runs("runs", &runs).is_ok() {
                return props.with(Key::wire("runs"), runs);
            }
        }
        if note.text.contains(['\n', '\r', '\u{b}']) {
            props.push(
                Key::wire("runs"),
                serde_json::json!([{"text":note.text}]).to_string(),
            );
        } else {
            props.push(Key::wire("text"), note.text);
        }
        props
    }
}
