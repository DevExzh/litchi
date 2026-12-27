//! The label of a list level: its character formatting, and the older
//! geometry that gives the width of the label instead of paragraph indents.

use super::*;

/// The fonts LibreOffice names for its own bullets. Other applications have
/// neither, and a Unicode bullet needs no font of its own.
const OFFICE_BULLET_FONTS: [&str; 2] = ["OpenSymbol", "StarSymbol"];

/// Reads `text:space-before` and `text:min-label-width`: the label starts at
/// the first length and the text after both.
pub(super) fn width_and_position(properties: Element<'_>, level: &mut ListLevel) {
    let length = |name| properties.attribute((TEXTNS, name)).and_then(twips);
    let before = length("space-before");
    let width = length("min-label-width");
    if before.is_some() || width.is_some() {
        let width = width.unwrap_or(0);
        level.paragraph.indent_left = Some(before.unwrap_or(0).saturating_add(width));
        level.paragraph.indent_first_line = Some(width.saturating_neg());
    }
}

impl Reader<'_, '_, '_> {
    /// Resolves the label formatting of the definitions read so far. The
    /// text styles must be linked.
    pub(super) fn level_labels(&mut self) -> Result<()> {
        for (definition, level, node) in std::mem::take(&mut self.level_labels) {
            let mut run = RunProps::default();
            if let Some(name) = node.attribute((TEXTNS, "style-name"))
                && !self.styles.apply(
                    node,
                    "text",
                    name,
                    &mut run,
                    &mut ParaProps::default(),
                    self.rec,
                )?
            {
                self.loss(Category::Styles)?;
            }
            if let Some(properties) = child(node, STYLENS, "text-properties") {
                self.styles.run_props(properties, &mut run, self.rec)?;
            }
            run.style = None;
            let level = &mut self.doc.numbering.definitions[definition].levels[level];
            let unicode = level.text.iter().all(|part| match part {
                LevelText::Literal(text) => {
                    !text.chars().any(|c| ('\u{e000}'..='\u{f8ff}').contains(&c))
                },
                LevelText::Level(_) => true,
            });
            if unicode
                && run
                    .fonts
                    .ascii
                    .as_deref()
                    .is_some_and(|font| OFFICE_BULLET_FONTS.contains(&font))
            {
                run.fonts = Fonts::default();
            }
            self.budget.charge(retained::run_heap(&run))?;
            level.run = run;
        }
        Ok(())
    }
}
