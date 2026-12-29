//! The text formatting of DOCX table styles.
//!
//! No other text format gives a table style properties for the paragraphs and
//! runs in its cells. They take effect below the paragraph's style, so they
//! are set on the paragraphs and runs that nothing else formats.

use super::cascade::{overlay_paragraph, overlay_run, paragraph_over, run_over, style_chain};
use super::model::{Block, Document, Inline, ParaProps, RunProps, Style, StyleKind, Table};
use super::table_format;

#[derive(Default, PartialEq)]
struct Text {
    paragraph: ParaProps,
    run: RunProps,
}

impl Text {
    /// What a chain of styles sets, without the document defaults.
    fn of(styles: &[Style], chain: &[usize]) -> Self {
        let mut text = Self::default();
        for style in chain.iter().filter_map(|index| styles.get(*index)) {
            overlay_paragraph(&mut text.paragraph, &style.paragraph);
            overlay_run(&mut text.run, &style.run);
        }
        text
    }

    /// Drops what goes beyond the limits of Word, because every paragraph of
    /// the table gets a copy.
    fn limit(&mut self) {
        self.paragraph.tabs.truncate(64);
        let fonts = &mut self.run.fonts;
        for font in [
            &mut fonts.ascii,
            &mut fonts.high_ansi,
            &mut fonts.east_asia,
            &mut fonts.complex_script,
        ] {
            font.take_if(|name| name.len() > 255);
        }
    }

    /// The part that the style `index` and its parents do not set.
    fn below(&self, styles: &[Style], index: Option<usize>) -> Self {
        let own = Self::of(styles, &style_chain(styles, index));
        Self {
            paragraph: paragraph_over(&self.paragraph, &own.paragraph).minus(&own.paragraph),
            run: run_over(&self.run, &own.run).minus(&own.run),
        }
    }
}

/// Sets the text formatting of the table styles on the text of their cells.
pub(super) fn apply(document: &mut Document) {
    if !document.styles.iter().any(|style| {
        style.kind == StyleKind::Table
            && (style.paragraph != ParaProps::default() || style.run != RunProps::default())
    }) {
        return;
    }
    let mut body = std::mem::take(&mut document.body);
    blocks(document, &mut body);
    document.body = body;
    let mut sections = std::mem::take(&mut document.sections);
    for section in &mut sections {
        for set in [&mut section.headers, &mut section.footers] {
            for story in [&mut set.default, &mut set.first, &mut set.even]
                .into_iter()
                .flatten()
            {
                blocks(document, story);
            }
        }
    }
    document.sections = sections;
}

fn blocks(document: &Document, content: &mut [Block]) {
    for block in content {
        if let Block::Table(table) = block {
            cells(document, table);
        }
    }
}

fn cells(document: &Document, table: &mut Table) {
    let styles = &document.styles;
    let mut base = Text::of(
        styles,
        &table_format::style_chain(document, table.props.style),
    );
    // The DOCX reader already resolved these fields with the paragraph
    // and character styles. An absent value can be intentional, for example
    // the size Word discards on the default table style.
    base.run.bold = None;
    base.run.italic = None;
    base.run.bold_cs = None;
    base.run.italic_cs = None;
    base.run.size = None;
    base.run.size_cs = None;
    base.run.color = None;
    base.limit();
    let formats = base != Text::default();
    let default = styles
        .iter()
        .position(|style| style.kind == StyleKind::Paragraph && style.is_default);
    // Paragraphs of one table mostly share one style.
    let mut last: Option<(Option<usize>, Text)> = None;
    for cell in table.rows.iter_mut().flat_map(|row| &mut row.cells) {
        blocks(document, &mut cell.blocks);
        if !formats {
            continue;
        }
        for block in &mut cell.blocks {
            let Block::Paragraph(paragraph) = block else {
                continue;
            };
            let style = paragraph.props.style;
            if last.as_ref().is_none_or(|(of, _)| *of != style) {
                last = Some((style, base.below(styles, style.or(default))));
            }
            let Some((_, text)) = &last else {
                continue;
            };
            paragraph.props = paragraph_over(&text.paragraph, &paragraph.props);
            if text.run == RunProps::default() {
                continue;
            }
            for run in paragraph
                .inlines
                .iter_mut()
                .filter_map(Inline::run_properties_mut)
            {
                let styled = run.style.map(|style| text.below(styles, Some(style)));
                *run = run_over(&styled.as_ref().unwrap_or(text).run, run);
            }
        }
    }
}
