//! Text owned by a cell or a note, excluding frames, nested tables and, in a cell, notes.

use super::super::{Body, Kind, Node, NodeId, ParagraphPropertyUpdate, TextPropertyUpdate};
use super::{BodyEdits, Claim, Ns, Result, StyleFamily, node, start_tag_range, table::unsupported};
use litchi_odf_common::value::{LengthOrPercent, TextAlign};

impl<'a> Node<'a> {
    pub(super) fn cell_nodes(self) -> impl Iterator<Item = Self> {
        std::iter::successors(self.children().next(), move |&child| {
            if matches!(
                child.kind(),
                Kind::Paragraph
                    | Kind::Heading
                    | Kind::Span
                    | Kind::List
                    | Kind::ListItem
                    | Kind::Section
                    | Kind::Hyperlink
            ) && let Some(first) = child.children().next()
            {
                return Some(first);
            }
            let mut current = child;
            loop {
                if let Some(next) = current.next_sibling() {
                    return Some(next);
                }
                current = current.parent()?;
                if current.id() == self.id() {
                    return None;
                }
            }
        })
    }

    /// Properties shared by all text in the cell, including spans inside links and lists.
    #[must_use]
    pub fn cell_text_format(self) -> Option<(TextPropertyUpdate, Option<TextAlign>)> {
        if self.kind() != Kind::Cell {
            return None;
        }
        let mut runs = self
            .cell_nodes()
            .filter(|n| self.body.data(n.id()).owns_text);
        let (mut common, mut align) = runs.next()?.run_format();
        for run in runs {
            let (other, alignment) = run.run_format();
            if alignment != align {
                align = None;
            }
            macro_rules! intersect {
                ($($field:ident),*) => {$(
                    if common.$field != other.$field {
                        common.$field = None;
                    }
                )*}
            }
            intersect!(
                bold, italic, underline, strike, size, color, font, highlight
            );
        }
        Some((common, align))
    }

    fn run_format(self) -> (TextPropertyUpdate, Option<TextAlign>) {
        let mut result = TextPropertyUpdate::new();
        let mut align = None;
        let body = self.body();
        let mut current = Some(self);
        while let Some(item) = current {
            current = item.parent();
            let family = match item.kind() {
                Kind::Paragraph | Kind::Heading => "paragraph",
                Kind::Span | Kind::Hyperlink => "text",
                Kind::Cell => {
                    current = None;
                    "table-cell"
                },
                _ => continue,
            };
            let name = if item.kind() == Kind::Cell {
                item.table_base()
            } else {
                item.raw_attribute(Ns::Text, "style-name")
            };
            let mut style = name
                .as_deref()
                .and_then(|n| body.style_in_family(n, family));
            for _ in 0..=body.tree().common_names.len().min(64) {
                let Some(s) = style else { break };
                if family == "paragraph" && align.is_none() {
                    align = s.paragraph_properties().align();
                }
                let props = s.text_properties();
                result.bold = result.bold.or_else(|| props.bold());
                result.italic = result.italic.or_else(|| props.italic());
                result.underline = result.underline.or_else(|| props.underline());
                result.strike = result.strike.or_else(|| props.strike());
                result.color = result.color.or_else(|| props.color());
                result.highlight = result.highlight.or_else(|| props.highlight());
                if result.font.is_none() {
                    result.font = props.font().map(str::to_owned);
                }
                if result.size.is_none()
                    && let Some(LengthOrPercent::Length(size)) = props.size()
                {
                    result.size = Some(size);
                }
                style = s
                    .parent_name()
                    .and_then(|n| body.family_style(&body.tree().common_names, &n, family));
            }
        }
        (result, align)
    }
}

impl BodyEdits {
    pub(crate) fn set_cell_text_format(
        &mut self,
        body: Body<'_>,
        id: NodeId,
        text: &TextPropertyUpdate,
        paragraph: &ParagraphPropertyUpdate,
    ) -> Result<()> {
        let cell = node(body, id)?;
        if !cell.is_note() {
            cell.check_table_target(Kind::Cell)?;
        }
        text.validate()?;
        paragraph.validate()?;
        self.claim(body, id, start_tag_range(cell), Claim::StartTag)?;
        if !self
            .nodes
            .get(&id.0)
            .is_some_and(|e| e.text_properties.is_some() || e.paragraph_properties.is_some())
        {
            self.cell_formats.push(id);
        }
        let edit = self.edit_mut(id);
        edit.text_properties.get_or_insert_default().merge(text);
        edit.paragraph_properties
            .get_or_insert_default()
            .merge(paragraph);
        Ok(())
    }

    // Merge consecutive shortcuts before expanding them. A replacement has one
    // new paragraph, so none of its old descendants need an edit.
    pub(super) fn expand_cells(&mut self, body: Body<'_>) -> Result<()> {
        for id in std::mem::take(&mut self.cell_formats) {
            let cell = node(body, id)?;
            let edit = self.edit_mut(id);
            let text = edit.text_properties.take().unwrap_or_default();
            let mut paragraph = edit.paragraph_properties.take().unwrap_or_default();
            if edit.text.is_some() {
                let base = cell
                    .children()
                    .find(|n| matches!(n.kind(), Kind::Paragraph | Kind::Heading))
                    .and_then(Node::style_name);
                let name = self.styles.derive(
                    body,
                    StyleFamily::Paragraph,
                    base.as_deref(),
                    Some(&text),
                    Some(&paragraph),
                )?;
                self.edit_mut(id).cell_paragraph = Some(name);
                continue;
            }
            if cell.is_note() {
                self.expand_note(body, cell, &text, &paragraph)?;
                continue;
            }
            let (mut old, align) = cell
                .cell_text_format()
                .ok_or_else(|| unsupported("the ODT cell has no text of its own"))?;
            let original = old.clone();
            old.merge(&text);
            let change_text = old != original;
            if paragraph.align == align {
                paragraph.align = None;
            }
            if !change_text && paragraph.is_empty() {
                continue;
            }
            for (index, child) in cell.cell_nodes().enumerate() {
                if index >= super::MAX_GENERATED_CELLS {
                    return Err(unsupported("too many formatted nodes in an ODT cell"));
                }
                let block = matches!(child.kind(), Kind::Paragraph | Kind::Heading);
                if block && !paragraph.is_empty() {
                    self.set_paragraph_properties(body, child.id(), &paragraph)?;
                }
                if change_text && (block || child.kind().is_run()) {
                    self.set_text_properties(body, child.id(), &text)?;
                }
            }
        }
        Ok(())
    }
}

impl Node<'_> {
    // A single styled run can keep its complete wrapper, including any
    // extension attributes. A formatting assignment supplies its own style.
    pub(super) fn value_span(self) -> Option<std::ops::Range<usize>> {
        let paragraph = self.children().next()?;
        if paragraph.kind() != Kind::Paragraph || paragraph.range() != self.content_range() {
            return None;
        }
        let mut inner = paragraph;
        while let Some(span) = inner.children().next().filter(|s| s.kind() == Kind::Span) {
            if span.range() != inner.content_range() || span.is_empty_element() {
                return None;
            }
            inner = span;
        }
        let range = inner.content_range();
        (inner.kind() == Kind::Span && !self.body().content()[range.clone()].contains('<'))
            .then_some(range)
    }
}
