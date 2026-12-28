//! Conditional run properties sit below paragraph and character styles.

use super::super::{dom::Node, props};
use crate::compose::{Block, Inline, Style};
use litchi_core::RGBColor;

#[derive(Default, Clone, Copy, PartialEq)]
pub(super) struct Text {
    bold: Option<bool>,
    italic: Option<bool>,
    bold_cs: Option<bool>,
    italic_cs: Option<bool>,
    size: Option<u16>,
    size_cs: Option<u16>,
    color: Option<Option<RGBColor>>,
}

impl Text {
    pub(super) fn read(node: Node<'_>) -> Self {
        Self {
            bold: props::toggle(node, "b"),
            italic: props::toggle(node, "i"),
            bold_cs: props::toggle(node, "bCs"),
            italic_cs: props::toggle(node, "iCs"),
            size: node.child_val("sz").and_then(|v| v.parse().ok()),
            size_cs: node.child_val("szCs").and_then(|v| v.parse().ok()),
            color: props::color(node.child_val("color")),
        }
    }

    pub(super) fn overlay(&mut self, over: &Self) {
        self.bold = over.bold.or(self.bold);
        self.italic = over.italic.or(self.italic);
        self.bold_cs = over.bold_cs.or(self.bold_cs);
        self.italic_cs = over.italic_cs.or(self.italic_cs);
        self.size = over.size.or(self.size);
        self.size_cs = over.size_cs.or(self.size_cs);
        self.color = over.color.or(self.color);
    }
}

/// Cache which properties the styles above the table already set.
#[derive(Default)]
pub(in crate::compose::read) struct Overrides {
    pub(in crate::compose::read) default_paragraph: Option<usize>,
    known: Vec<Option<Text>>,
}

impl Overrides {
    fn of(&mut self, styles: &[Style], index: Option<usize>) -> Text {
        let Some(index) = index else {
            return Text::default();
        };
        if self.known.is_empty() {
            self.known.resize(styles.len(), None);
        }
        *self.known[index].get_or_insert_with(|| {
            let mut mask = Text::default();
            let mut next = Some(index);
            for _ in 0..64 {
                let Some(s) = next.and_then(|i| styles.get(i)) else {
                    break;
                };
                let p = &s.run;
                mask.overlay(&Text {
                    bold: p.bold,
                    italic: p.italic,
                    bold_cs: p.bold_cs,
                    italic_cs: p.italic_cs,
                    size: p.size,
                    size_cs: p.size_cs,
                    color: p.color,
                });
                next = s.based_on;
            }
            mask
        })
    }

    pub(super) fn apply(&mut self, text: Text, blocks: &mut [Block], styles: &[Style]) {
        if text == Text::default() {
            return;
        }
        for block in blocks {
            let Block::Paragraph(p) = block else { continue };
            let paragraph = self.of(styles, p.props.style.or(self.default_paragraph));
            for run in p.inlines.iter_mut().filter_map(Inline::run_properties_mut) {
                let mut mask = paragraph;
                mask.overlay(&self.of(styles, run.style));
                if mask.bold.is_none() {
                    run.bold = run.bold.or(text.bold);
                }
                if mask.italic.is_none() {
                    run.italic = run.italic.or(text.italic);
                }
                if mask.bold_cs.is_none() {
                    run.bold_cs = run.bold_cs.or(text.bold_cs);
                }
                if mask.italic_cs.is_none() {
                    run.italic_cs = run.italic_cs.or(text.italic_cs);
                }
                if mask.size.is_none() {
                    run.size = run.size.or(text.size);
                }
                if mask.size_cs.is_none() {
                    run.size_cs = run.size_cs.or(text.size_cs);
                }
                if mask.color.is_none() {
                    run.color = run.color.or(text.color);
                }
            }
        }
    }
}
