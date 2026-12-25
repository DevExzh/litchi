//! Effective properties for the paired rendering cases. Each layer must
//! round-trip through the supported fields. A property added to the model
//! is consequently outside the contract until it is explicitly admitted.
use super::super::cascade::{overlay_paragraph, overlay_run};
use super::super::model::*;
use super::Rendering;

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(super) enum Ink {
    Plain,
    Emphasis,
    Size,
    Face,
    Calibri11,
    Japanese,
    Revision,
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(super) enum Geometry {
    Plain,
    Aligned,
    Indented,
    Spaced,
    Leading,
    WordProcessor,
    TabStop,
    Page,
}

// Automatic ODT styles have already been resolved on the paragraph,
// mark and run. RTF properties are deltas from the source defaults.
// Unresolved named styles cannot be interpreted as direct formatting.
pub(in crate::word) fn run_layer(r: &RunProps) -> bool {
    if r.fonts.ascii.as_ref().is_some_and(|f| f.len() > 64)
        || r.fonts.high_ansi.as_ref().is_some_and(|f| f.len() > 64)
        || r.revision.as_ref().is_some_and(|v| v.author.len() > 128)
    {
        return false;
    }
    *r == RunProps {
        bold: r.bold,
        italic: r.italic,
        underline: r.underline,
        strike: r.strike.filter(|v| !*v),
        double_strike: r.double_strike.filter(|v| !*v),
        caps: r.caps.filter(|v| !*v),
        small_caps: r.small_caps.filter(|v| !*v),
        hidden: r.hidden.filter(|v| !*v),
        outline: r.outline.filter(|v| !*v),
        size: r.size,
        fonts: Fonts {
            ascii: r.fonts.ascii.clone(),
            high_ansi: r.fonts.high_ansi.clone(),
            ..Default::default()
        },
        color: r.color,
        kerning: r.kerning.filter(|v| *v == 1),
        language: Languages {
            latin: r.language.latin,
            ..Default::default()
        },
        revision: r.revision.clone(),
        ..Default::default()
    }
}

pub(in crate::word) fn paragraph_layer(p: &ParaProps) -> bool {
    p.tabs.len() <= 1
        && *p
            == ParaProps {
                alignment: p.alignment,
                indent_left: p.indent_left,
                indent_right: p.indent_right,
                indent_first_line: p.indent_first_line,
                space_before: p.space_before,
                space_after: p.space_after,
                line_spacing: p.line_spacing,
                keep_next: p.keep_next.filter(|v| !*v),
                keep_lines: p.keep_lines.filter(|v| !*v),
                page_break_before: p.page_break_before,
                widow_control: p.widow_control,
                bidi: p.bidi.filter(|v| !*v),
                tabs: p.tabs.clone(),
                numbering: p.numbering,
                ..Default::default()
            }
}

impl Rendering {
    pub(super) fn ink(&self, doc: &Document, layer: &RunProps) -> Option<Ink> {
        if !run_layer(layer) || !run_layer(&doc.defaults.run) {
            return None;
        }
        let mut r = doc.defaults.run.clone();
        overlay_run(&mut r, layer);
        let size = r.size.unwrap_or(24);
        if !matches!(
            r.underline,
            None | Some(Underline::None | Underline::Single)
        ) {
            return None;
        }
        let effects = u8::from(r.bold == Some(true))
            + u8::from(r.italic == Some(true))
            + u8::from(r.underline == Some(Underline::Single))
            + u8::from(r.color.flatten().is_some());
        if r.fonts.high_ansi.is_some() && r.fonts.ascii != r.fonts.high_ansi {
            return None;
        }
        let family = r.fonts.ascii.as_deref();
        let lang = r.language.latin;
        // Format combinations are explicit. In particular an independently
        // supported size cannot be attached to an arbitrary font or label.
        match (family, size, effects, lang, r.revision.is_some()) {
            (None, 24, 0, None, false) => Some(Ink::Plain),
            (Some("Times New Roman") | None, 24, 0, None | Some(1033), false) if !self.is_rtf() => {
                Some(Ink::Plain)
            },
            (None, 24, 0, None, true) if !self.binary => Some(Ink::Revision),
            (None, 24, 1, None, false) => Some(Ink::Emphasis),
            (None, 18 | 20 | 22 | 28 | 32 | 36, 0, None, false) => Some(Ink::Size),
            (Some("Calibri"), 22, 0, None | Some(1035 | 2057), false) if self.is_rtf() => {
                Some(Ink::Calibri11)
            },
            (Some("Arial"), 24, 0, None, false) if !self.is_rtf() => Some(Ink::Face),
            (Some(f), 22, 0, None, false) if self.is_rtf() && super::face(f) => Some(Ink::Face),
            #[cfg(feature = "rtf")]
            (Some("Arial Unicode MS"), 24, 0, Some(1033), false)
                if self.rtf.japanese && !self.binary =>
            {
                Some(Ink::Japanese)
            },
            _ => None,
        }
    }

    pub(super) fn geometry(&self, doc: &Document, layer: &ParaProps) -> Option<Geometry> {
        if !paragraph_layer(&doc.defaults.paragraph) || !paragraph_layer(layer) {
            return None;
        }
        let mut p = doc.defaults.paragraph.clone();
        overlay_paragraph(&mut p, layer);
        let alignment = p.alignment.unwrap_or(Left);
        let indent = (
            p.indent_left.unwrap_or(0),
            p.indent_right.unwrap_or(0),
            p.indent_first_line.unwrap_or(0),
        );
        let space = (p.space_before.unwrap_or(0), p.space_after.unwrap_or(0));
        let page = p.page_break_before.unwrap_or(false);
        use Alignment::{Center, Left, Right};
        use LineSpacing::Auto;
        // The list resolves its own geometry, including its tab origin.
        if p.numbering.is_some() {
            return None;
        }
        match (
            alignment,
            indent,
            space,
            p.line_spacing,
            page,
            p.tabs.as_slice(),
        ) {
            (Left, (0, 0, 0), (0, 0), None, false, []) => Some(Geometry::Plain),
            (Center | Right, (0, 0, 0), (0, 0), None, false, []) => Some(Geometry::Aligned),
            (Left, (720, 0, 360), (0, 0), None, false, []) if !self.is_rtf() => {
                Some(Geometry::Indented)
            },
            (Left, (720, 360, -180 | 180), (0, 0 | 120), None, false, []) if self.is_rtf() => {
                Some(Geometry::Indented)
            },
            (Left, (0, 0, 0), (0, 120 | 240) | (120, 0), None, false, []) => Some(Geometry::Spaced),
            (Left, (0, 0, 0), (120, 240), None, false, []) if !self.is_rtf() => {
                Some(Geometry::Spaced)
            },
            (Left, (0, 0, 0), (0, 0), Some(Auto(300)), false, []) if self.is_rtf() => {
                Some(Geometry::Leading)
            },
            (Left, (0, 0, 0), (0, 200), Some(Auto(276)), false, []) if self.is_rtf() => {
                Some(Geometry::WordProcessor)
            },
            (
                Left,
                (0, 0, 0),
                (0, 0),
                None,
                false,
                [
                    TabStop {
                        position: 1440,
                        alignment: TabAlignment::Left,
                        leader: TabLeader::None,
                    },
                ],
            ) if self.is_rtf() => Some(Geometry::TabStop),
            (Left, (0, 0, 0), (0, 0), None, true, []) if !self.is_rtf() => Some(Geometry::Page),
            _ => None,
        }
    }

    pub(super) fn plain_item(&self, p: &Paragraph, doc: &Document) -> bool {
        self.ink(doc, &p.mark) == Some(Ink::Plain)
            && !p.inlines.is_empty()
            && p.inlines.iter().all(|i| {
                matches!(i,Inline::Text{text,props} if super::supported_text(text)
              &&self.ink(doc,props)==Some(Ink::Plain))
            })
    }

    pub(super) fn list(&self, doc: &Document) -> bool {
        let [instance] = doc.numbering.instances.as_slice() else {
            return false;
        };
        let [definition] = doc.numbering.definitions.as_slice() else {
            return false;
        };
        let [level] = definition.levels.as_slice() else {
            return false;
        };
        if instance.definition != 0
            || !instance.start_overrides.is_empty()
            || level.style.is_some()
            || level.start != 1
            || level.suffix != LevelSuffix::Tab
            || level.alignment != LevelAlignment::Left
            || level.restart_after.is_some()
            || level.legal
            || self.ink(doc, &level.run) != Some(Ink::Plain)
        {
            return false;
        }
        let label = match (level.format, level.text.as_slice()) {
            (NumberFormat::DECIMAL, [LevelText::Level(0), LevelText::Literal(end)]) => end == ".",
            (NumberFormat(23), [LevelText::Literal(bullet)]) => !self.binary && bullet == "•",
            _ => false,
        };
        let indent = Some(720);
        let mut layout = ParaProps {
            indent_left: indent,
            indent_first_line: Some(-720),
            ..Default::default()
        };
        if !self.is_rtf() {
            layout.tabs.push(TabStop {
                position: 720,
                alignment: TabAlignment::Left,
                leader: TabLeader::None,
            });
        }
        if !label
            || level.paragraph != layout
            || self.geometry(doc, &ParaProps::default()) != Some(Geometry::Plain)
        {
            return false;
        }
        let mut item = if self.is_rtf() {
            layout
        } else {
            ParaProps::default()
        };
        item.numbering = Some(NumberingRef {
            instance: Some(0),
            level: 0,
        });
        doc.body.iter().all(|b| {
            let Block::Paragraph(p) = b else { return false };
            // The item may only repeat the level geometry in RTF.
            // No item, mark or run can change the inherited label.
            p.props == item && self.plain_item(p, doc)
        })
    }

    pub(super) fn grid(&self, t: &Table, doc: &Document) -> bool {
        let shape = if self.is_rtf() {
            t.grid == [2400, 2400] && (1..=2).contains(&t.rows.len())
        } else {
            !self.binary && t.grid == [0, 0] && t.rows.len() == 1
        };
        let mut plain = super::super::cells::table().props;
        if self.is_rtf() {
            // The short cell texts fit either column layout.
            plain.fixed_layout = t.props.fixed_layout;
        } else {
            // Columns without widths share the text area equally.
            plain.width = Some(Width::Percent(5000));
            plain.fixed_layout = true;
        }
        if !shape || t.props != plain {
            return false;
        }
        t.rows.iter().all(|row| {
            row.props == RowProps::default()
                && row.cells.len() == 2
                && row.cells.iter().all(|cell| {
                    let [Block::Paragraph(p)] = cell.blocks.as_slice() else {
                        return false;
                    };
                    let target = CellProps {
                        width: if self.is_rtf() { Some(2400) } else { None },
                        grid_span: 1,
                        ..Default::default()
                    };
                    cell.props == target
                        && self.geometry(doc, &p.props) == Some(Geometry::Plain)
                        && self.plain_item(p, doc)
                        && p.inlines
                            .iter()
                            .map(|i| match i {
                                Inline::Text { text, .. } => text.len(),
                                _ => 0,
                            })
                            .sum::<usize>()
                            <= 12
                })
        })
    }
}
