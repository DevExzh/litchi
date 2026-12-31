//! Project a field and its nested cached results.

use super::*;

pub(super) fn field(
    index: usize,
    source: &litchi_rtf::Package,
    styles: &Styles,
    rec: &mut Recorder<'_>,
    depth: usize,
    budget: &mut Budget,
) -> Result<Vec<Inline>> {
    let raw = source.raw();
    let Some(f) = raw.fields().get(index) else {
        unsupported(rec, Category::Fields)?;
        return Ok(Vec::new());
    };
    let p = &if let Some(format) = raw.field_character_format(index) {
        audit_run(format, raw, Location::Document, None, rec)?;
        styles.run(format, raw)
    } else {
        RunProps::default()
    };
    let xml_character = |c: char| matches!(c,'\t'|'\r'|'\n'|' '..='\u{d7ff}'|'\u{e000}'..='\u{fffd}'|'\u{10000}'..='\u{10ffff}');
    if f.status != Default::default() {
        unsupported(rec, Category::Fields)?;
    }
    if f.shape_field().is_some() {
        rec.degraded(
            Category::Shapes,
            Location::Document,
            Reason::CachedValueOnly,
        )?;
        // Word stores text boxes in the drawing of a SHAPE field. A new
        // field without that drawing could erase the text on recalculation.
        if f.result_events
            .iter()
            .any(|&e| f.hyperlink_drawing(e).is_some())
        {
            let mut items = Vec::new();
            text_items(&mut items, &f.hyperlink_text(), p, budget)?;
            return Ok(items);
        }
    }
    let valid_code = f.instruction.chars().all(xml_character);
    let mut runs = source.hyperlink_visibility(index).peekable();
    let mut override_props = None;
    let mut cursor = 0;
    // Both field events and visibility ranges use offsets into the same
    // cache. A run can straddle a nested field or a drawing.
    let mut append = |out: &mut Vec<Inline>,
                      end: usize,
                      budget: &mut Budget,
                      rec: &mut Recorder<'_>|
     -> Result<()> {
        while cursor < end {
            while runs.peek().is_some_and(|(range, _)| range.end <= cursor) {
                runs.next();
            }
            let (stop, hide) = match runs.peek() {
                Some((range, hidden)) if range.start <= cursor => {
                    (end.min(range.end), Some(*hidden))
                },
                Some((range, _)) => (end.min(range.start), None),
                None => (end, None),
            };
            let Some(chunk) = f.result.get(cursor..stop) else {
                return unsupported(rec, Category::Fields);
            };
            let mut part = std::borrow::Cow::Borrowed(chunk);
            if !valid_code {
                part.to_mut().retain(xml_character);
            }
            let props = if hide.is_some() && hide != p.hidden {
                let changed = override_props.get_or_insert_with(|| p.clone());
                changed.hidden = hide;
                &*changed
            } else {
                p
            };
            text_items(out, &part, props, budget)?;
            cursor = stop;
        }
        Ok(())
    };
    if !valid_code {
        // Removing characters from an address could select another
        // destination. Keep only this field's cached display.
        let category = if f.hyperlink().is_some() {
            Category::Hyperlinks
        } else {
            Category::Fields
        };
        rec.degraded(category, Location::Document, Reason::CachedValueOnly)?;
        let mut items = Vec::new();
        append(&mut items, f.result.len(), budget, rec)?;
        return Ok(items);
    }
    let mut items = Vec::new();
    for item in [
        Inline::FieldBegin(p.clone()),
        Inline::FieldCode {
            code: f.instruction.to_string(),
            props: p.clone(),
        },
        Inline::FieldSeparator(p.clone()),
    ] {
        budget.push_inline(&mut items, item)?;
    }
    if depth >= 32 {
        unsupported(rec, Category::Fields)?;
        append(&mut items, f.result.len(), budget, rec)?;
    } else {
        for event in revisions::events(source, DeletionStory::Field(index), &f.result_events) {
            let (position, inlines) = match event {
                StoryItem::Deleted(run) => revisions::removed(source, run, styles, rec, budget)?,
                StoryItem::Event(r::StoryEvent::Field(nested)) => (
                    nested.position,
                    field(nested.field_index, source, styles, rec, depth + 1, budget)?,
                ),
                StoryItem::Event(r::StoryEvent::PageBreak(b)) => {
                    budget.charge(size_of::<Inline>() + retained::run_heap(p))?;
                    (
                        b.position,
                        vec![Inline::Break {
                            kind: BreakKind::Page,
                            props: p.clone(),
                        }],
                    )
                },
                StoryItem::Event(event @ r::StoryEvent::Drawing(_)) => {
                    unsupported(rec, Category::Shapes)?;
                    let Some((position, text)) = f.hyperlink_drawing(event) else {
                        continue;
                    };
                    let mut label = Vec::new();
                    text_items(&mut label, text, p, budget)?;
                    (position, label)
                },
            };
            append(&mut items, position, budget, rec)?;
            budget.reserve(&mut items, inlines.len())?;
            items.extend(inlines);
        }
        append(&mut items, f.result.len(), budget, rec)?;
    }
    budget.push_inline(&mut items, Inline::FieldEnd(p.clone()))?;
    Ok(items)
}
