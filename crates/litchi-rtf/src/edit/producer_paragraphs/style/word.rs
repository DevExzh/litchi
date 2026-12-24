//! Word repeats character defaults in paragraph styles and in the body.
//! Resolve each script setting through the style ancestry independently.

use super::{Error, Formatting, Package, Paragraph, Position, edit, inherit, position};

fn unsupported(name: &'static str) -> Error {
    Error::Refused(edit::Refusal::new(
        edit::RefusalKind::UnsupportedContent,
        "apply paragraph style",
        name,
    ))
}

fn check(expected: &Formatting, run: &Formatting) -> Result<(), Error> {
    if expected
        .direction
        .is_some_and(|d| d != run.direction.unwrap_or(crate::TextDirection::LeftToRight))
        || expected
            .complex_script
            .is_some_and(|c| c != run.complex_script.unwrap_or(false))
    {
        return Err(unsupported("character direction"));
    }
    Ok(())
}

#[derive(Default)]
struct Defaults {
    scripts: edit::scripts::Scripts,
    level: Option<u8>,
    list: Option<i32>,
    no_proof: Option<bool>,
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
            let Some(declared) = source.model().style_declarations.get(index.get()) else {
                break;
            };
            flags.scripts.grid = flags.scripts.grid.or(style.formatting.character_grid);
            flags.scripts.inherit(
                edit::scripts::Scripts::capture(&style.formatting),
                declared.mask,
            );
            if declared.mask & crate::style::Property::NoProof.bit() != 0 {
                flags.no_proof.get_or_insert(style.formatting.no_proof);
            }
            if validate {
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
                flags.level = flags.level.or(para.list_level);
                flags.list = flags.list.or(para.list_override);
                flags.alpha |= para.line_breaking.auto_space_alphabetic;
                flags.numbers |= para.line_breaking.auto_space_numbers;
                flags.adjust |= para.line_breaking.adjust_right_indent;
                flags.contextual |= para.spacing_policy.contextual_spacing;
            }
            if declared.complete {
                break;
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
    if (p.list_override, p.list_level) == (old.list, old.level) {
        if let Some(id) = new.list
            && id != 0
            && !source.list_overrides().iter().any(|l| l.index == id)
        {
            return Err(unsupported("an undefined list override (\\ls)"));
        }
        p.list_override = new.list;
        p.list_level = new.level;
    }
    let mut runs = super::Characters::default();
    let proof = old.no_proof.is_some() || new.no_proof.is_some();
    let bold = old.bold.is_some() || new.bold.is_some();
    let italic = old.italic.is_some() || new.italic.is_some();
    for (patch, values) in [(&mut runs.old, old), (&mut runs.new, new)] {
        patch.scripts = values.scripts;
        if proof {
            *patch = patch.with_no_proof(values.no_proof.unwrap_or(false));
        }
        patch.set_associated(
            bold.then_some(values.bold.unwrap_or(false)),
            italic.then_some(values.italic.unwrap_or(false)),
        );
    }
    Ok(runs)
}
