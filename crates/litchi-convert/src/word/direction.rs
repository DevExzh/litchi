//! Resolve source coordinates after the paragraph's direction is known.
#[cfg(feature = "rtf")]
use super::model::RunProps;
use super::model::{Alignment, ParaProps};

pub(super) enum Source {
    #[cfg(feature = "odt")]
    Odt { implicit: bool },
    #[cfg(feature = "rtf")]
    Rtf {
        start: Option<i32>,
        end: Option<i32>,
    },
}

/// Word treats justification as logical, even with the legacy left/right
/// spellings. Tab alignment labels and positions do not reverse in RTL.
pub(super) fn resolve(p: &mut ParaProps, rtl: bool, physical: Option<Alignment>, source: Source) {
    if let Some(side) = physical {
        p.alignment = Some(match (rtl, side) {
            (true, Alignment::Left) => Alignment::Right,
            (true, Alignment::Right) => Alignment::Left,
            (_, other) => other,
        });
    }
    match source {
        #[cfg(feature = "rtf")]
        Source::Rtf { start, end } => {
            // Logical indents take precedence in their native start/end slots.
            // RTF tab positions already use the Word margin as their origin.
            p.indent_left = start.or(p.indent_left);
            p.indent_right = end.or(p.indent_right);
        },
        #[cfg(feature = "odt")]
        Source::Odt { implicit } => {
            // The source defaults to physical left. Word's implicit start
            // places a bidi paragraph on the opposite side.
            if implicit && rtl {
                p.alignment = Some(Alignment::Right);
            }
            // ODF tab positions are relative to the paragraph indent.
            let origin = p.indent_left.unwrap_or_default();
            for stop in &mut p.tabs {
                stop.position = stop.position.saturating_add(origin);
            }
        },
    }
}

/// Whether Word shows a run by its complex script formatting.
#[cfg(feature = "rtf")]
pub(super) fn is_complex(run: &RunProps) -> bool {
    run.right_to_left == Some(true) || run.complex_script == Some(true)
}

/// Exchanges the formatting of Latin and complex text. The own controls of a
/// complex RTF run give that of the complex text.
#[cfg(feature = "rtf")]
pub(super) fn exchange_scripts(run: &mut RunProps) {
    std::mem::swap(&mut run.bold, &mut run.bold_cs);
    std::mem::swap(&mut run.italic, &mut run.italic_cs);
    std::mem::swap(&mut run.size, &mut run.size_cs);
    std::mem::swap(&mut run.fonts.ascii, &mut run.fonts.complex_script);
    std::mem::swap(&mut run.language.latin, &mut run.language.bidi);
}
