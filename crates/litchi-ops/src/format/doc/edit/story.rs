//! Cell and note shortcuts on text runs, excluding the note reference.
use super::super::{
    marks_write,
    node::Item,
    spec::{self, Kind},
};
use super::{
    Assignment, Format, Nav, Node, PathArg, Props, Result, SemanticLimits, WriteCommit,
    run::unsupported,
};
use crate::{Code, Error};
use litchi_doc::body_text::{CharacterValue as V, ScriptFont, Story};

fn runs<'a>(node: &'a Node<'_>, key: &str) -> Result<impl Iterator<Item = &'a litchi_doc::Run>> {
    let paragraphs = match node.item() {
        Item::Cell(cell, _)
            if cell.direct_paragraph_indices().count()
                == cell.paragraphs_including_nested().len() =>
        {
            cell.paragraphs_including_nested()
        },
        Item::Story { story, .. } => story.paragraphs(),
        _ => {
            return Err(unsupported(
                key,
                "DOC cannot isolate the cell text from a nested table",
            ));
        },
    };
    Ok(paragraphs
        .iter()
        .flat_map(|p| p.iter_runs())
        .filter(|r| r.text().ok() != Some("\u{2}")))
}

fn native(f: &Format) -> Option<V<'_>> {
    Some(match f {
        Format::Bold(b) => V::Bold(*b),
        Format::Italic(b) => V::Italic(*b),
        Format::Size(n) => V::Size(*n),
        Format::Font(name) => V::Font(name),
        Format::ScriptFont(slot, name) => V::ScriptFont(*slot, name),
        Format::ComplexSize(n) => V::ComplexSize(*n),
        Format::ComplexBold(b) => V::ComplexBold(*b),
        Format::ComplexItalic(b) => V::ComplexItalic(*b),
        Format::Color(rgb) => V::Color(*rgb),
        Format::Underline(style) => V::Underline(*style),
        Format::Effect(effect, on) => V::Effect(*effect, *on),
        Format::Highlight(color) => V::Highlight(*color),
        _ => return None,
    })
}

pub(in crate::format::doc) fn set(
    node: &Node<'_>,
    path: &PathArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Option<WriteCommit>> {
    let (story, specs) = match node.kind {
        Kind::Footnote => (Story::Footnote, &spec::NOTE_PROPS[2..]),
        Kind::Endnote => (Story::Endnote, &spec::NOTE_PROPS[2..]),
        Kind::Cell => (Story::Main, &spec::CELL_PROPS[spec::CELL_TEXT..]),
        _ => return Ok(None),
    };
    let mut layout = Props::new();
    let mut requested: Vec<(&str, Format)> = Vec::new();
    for (key, value) in props.iter() {
        let name = key.as_str();
        if !specs.iter().any(|s| key.eq_ignore_ascii_case(s.name)) {
            if story != Story::Main {
                return Err(unsupported(
                    name,
                    "DOC supports direct note text formatting only",
                ));
            }
            layout.push(key.clone(), value.reborrow());
            continue;
        }
        let mut assignment =
            Assignment::parse(&Props::new().with(key.clone(), value.reborrow()), false)
                .map_err(|e| e.with_property_wire(name))?;
        let f = assignment
            .formats
            .pop()
            .ok_or_else(|| unsupported(name, "unsupported DOC text property"))?;
        if let Some((_, prior)) = requested
            .iter()
            .find(|(prior, _)| prior.eq_ignore_ascii_case(name))
        {
            if prior != &f {
                return Err(unsupported(
                    name,
                    "conflicting DOC text formatting properties",
                ));
            }
        } else {
            requested.push((name, f));
        }
    }
    if story != Story::Main {
        note_defaults(&mut requested);
    }
    let Some(&(first, _)) = requested.first() else {
        return Ok(None);
    };
    let doc = node.doc;
    let mut edit = doc.native_edit(limits)?;
    let mut count = 0usize;
    for r in runs(node, first)? {
        count += 1;
        for (key, f) in &requested {
            if !f.matches_saved(doc.reader()?, r)? {
                let v = native(f)
                    .ok_or_else(|| unsupported(key, "unsupported DOC character property"))?;
                edit.stage_story_character(story, r, v).map_err(|e| {
                    let error = Error::from(e);
                    match error.code() {
                        Code::UnsupportedCapability | Code::NotFound | Code::DocumentProtected => {
                            unsupported(key, error.message())
                        },
                        _ => error.with_property_wire(*key),
                    }
                })?;
            }
        }
    }
    if count == 0 {
        return Err(unsupported(first, "formatting requires nonempty DOC text"));
    }
    super::limit(
        super::LimitKind::ExpandedTargets,
        count,
        limits.max_expanded_targets(),
    )?;
    if !layout.is_empty() {
        marks_write::table::stage(&mut edit, node, &layout, limits)?;
    }
    let saved = doc.publish(edit, props.len(), limits)?;
    let target = crate::path::resolve::get(&Nav::new(&saved.after), path)?;
    let mut content = false;
    for r in runs(&target, first)? {
        content = true;
        for (key, f) in &requested {
            if !f.matches_saved(saved.after.reader()?, r)? {
                return Err(unsupported(
                    key,
                    "DOC could not preserve the assignment on every text run",
                ));
            }
        }
    }
    if !content {
        return Err(unsupported(first, "DOC could not verify the saved text"));
    }
    Ok(Some(saved))
}

// As in DOCX, a note's general settings also apply to complex scripts.
// Resolve explicit overrides before comparing any run with its old values.
fn note_defaults(requested: &mut Vec<(&str, Format)>) {
    for index in 0..requested.len() {
        let (key, format) = &requested[index];
        let fallback = match format {
            Format::Bold(value) => Format::ComplexBold(*value),
            Format::Italic(value) => Format::ComplexItalic(*value),
            Format::Size(value) => Format::ComplexSize(*value),
            _ => continue,
        };
        if !requested
            .iter()
            .any(|(_, f)| std::mem::discriminant(f) == std::mem::discriminant(&fallback))
        {
            requested.push((*key, fallback));
        }
    }
    if let Some(i) = requested
        .iter()
        .position(|(_, f)| matches!(f, Format::Font(_)))
    {
        let (key, Format::Font(name)) = requested.remove(i) else {
            unreachable!()
        };
        for slot in [
            ScriptFont::Latin,
            ScriptFont::EastAsian,
            ScriptFont::Complex,
        ] {
            if !requested
                .iter()
                .any(|(_, f)| matches!(f,Format::ScriptFont(s,_) if *s==slot))
            {
                requested.push((key, Format::ScriptFont(slot, name.clone())));
            }
        }
    }
}
