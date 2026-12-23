//! Word repeats character defaults in paragraph styles and in the body.
//! Changing the paragraph resets paragraph properties only. A character
//! setting already present on every run stays in effect without rewriting it.

use super::{Error, Formatting, Package, Paragraph, Position, edit, inherit, position};

fn unsupported(name: &'static str) -> Error {
    Error::Refused(edit::Refusal::new(
        edit::RefusalKind::UnsupportedContent,
        "apply paragraph style",
        name,
    ))
}

fn check(expected: &Formatting, run: &Formatting) -> Result<(), Error> {
    if expected.language.is_some() && expected.language != run.language
        || expected.east_asian_language.is_some()
            && expected.east_asian_language != run.east_asian_language
        || expected.language_no_proof.is_some()
            && expected.language_no_proof != run.language_no_proof
        || expected.east_asian_language_no_proof.is_some()
            && expected.east_asian_language_no_proof != run.east_asian_language_no_proof
    {
        return Err(unsupported("language"));
    }
    if expected.kerning != 0 && expected.kerning != run.kerning {
        return Err(unsupported("kerning"));
    }
    let a = &expected.associated;
    let b = &run.associated;
    if a.font_ref.is_some() && a.font_ref != b.font_ref
        || a.font_size.is_some() && a.font_size != b.font_size
        || a.language.is_some() && a.language != b.language
    {
        return Err(unsupported("associated font, size or language"));
    }
    if expected.direction.is_some() && expected.direction != run.direction
        || expected.complex_script.is_some() && expected.complex_script != run.complex_script
    {
        return Err(unsupported("character direction"));
    }
    if expected.character_grid.is_some() && expected.character_grid != run.character_grid {
        return Err(unsupported("character grid"));
    }
    Ok(())
}

#[derive(Default)]
struct Defaults {
    bold: Option<bool>,
    italic: Option<bool>,
    alpha: bool,
    numbers: bool,
    adjust: bool,
    contextual: bool,
}

pub(super) fn apply(
    source: &Package,
    previous: Option<Position>,
    next: Position,
    p: &mut Paragraph,
    existing: Option<crate::text::Paragraph<'_>>,
) -> Result<super::Characters, Error> {
    let mut old = Defaults::default();
    let mut new = Defaults::default();
    for (mut ancestor, flags, validate) in
        [(previous, &mut old, false), (Some(next), &mut new, true)]
    {
        for _ in 0..source.styles().len() {
            let Some(index) = ancestor else {
                break;
            };
            let Some(style) = source.styles().get(index.get()) else {
                break;
            };
            if validate && let Some(declared) = source.model().style_declarations.get(index.get()) {
                if let Some(reason) = declared.unsupported {
                    return Err(unsupported(reason));
                }
                if declared.check_runs {
                    if let Some(text) = existing.filter(|t| !t.is_empty()) {
                        for run in text.runs() {
                            check(&style.formatting, run.format().raw())?;
                        }
                    } else {
                        check(&style.formatting, &Formatting::default())?;
                    }
                }
            }
            flags.bold = flags.bold.or(style.formatting.associated.bold);
            flags.italic = flags.italic.or(style.formatting.associated.italic);
            if let Some(para) = &style.paragraph {
                flags.alpha |= para.line_breaking.auto_space_alphabetic;
                flags.numbers |= para.line_breaking.auto_space_numbers;
                flags.adjust |= para.line_breaking.adjust_right_indent;
                flags.contextual |= para.spacing_policy.contextual_spacing;
            }
            ancestor = style.based_on.and_then(|id| position(source, id));
        }
    }
    inherit(
        &mut p.line_breaking.auto_space_alphabetic,
        old.alpha,
        new.alpha,
    );
    inherit(
        &mut p.line_breaking.auto_space_numbers,
        old.numbers,
        new.numbers,
    );
    inherit(
        &mut p.line_breaking.adjust_right_indent,
        old.adjust,
        new.adjust,
    );
    inherit(
        &mut p.spacing_policy.contextual_spacing,
        old.contextual,
        new.contextual,
    );
    let mut runs = super::Characters::default();
    let bold = old.bold.is_some() || new.bold.is_some();
    let italic = old.italic.is_some() || new.italic.is_some();
    for (patch, values) in [(&mut runs.old, old), (&mut runs.new, new)] {
        patch.set_associated(
            bold.then_some(values.bold.unwrap_or(false)),
            italic.then_some(values.italic.unwrap_or(false)),
        );
    }
    Ok(runs)
}
