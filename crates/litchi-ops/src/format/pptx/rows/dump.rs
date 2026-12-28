//! Table values that are writable but absent from the public cell projection.

use super::super::{
    Node,
    node::cell_merge,
    spec::{
        CELL_READ_PROPS, CELL_WRITE_TABLE, CellKey, PARAGRAPH_READ_PROPS, PARAGRAPH_WRITE_TABLE,
        ParagraphKey, RUN_WRITE_TABLE, RunKey, TextSetter,
    },
    text, write,
};
use super::{Item, Operation, Props, SemanticLimits, TableOptions, style_id};
use crate::node::Value;
use crate::node::spec::PropSpec;
use crate::registry::Table;
use crate::{Key, Result};

use litchi_drawingml::text::body::{Paragraph, Run};
use litchi_pptx::table::shape::TableIndex;

static CELL_PARAGRAPH: &[(ParagraphKey, &str)] = &[
    (ParagraphKey::Direction, "direction"),
    (ParagraphKey::SpaceBefore, "spaceBefore"),
    (ParagraphKey::SpaceAfter, "spaceAfter"),
];

static CHARACTER: &[(RunKey, &str)] = &[
    (RunKey::Bold, "bold"),
    (RunKey::Italic, "italic"),
    (RunKey::Size, "size"),
    (RunKey::FontLatin, "font"),
    (RunKey::Color, "color"),
    (RunKey::Underline, "underline"),
    (RunKey::Strike, "strike"),
    (RunKey::Baseline, "baseline"),
];

static PARAGRAPH: &[(ParagraphKey, &str)] = &[
    (ParagraphKey::Align, "align"),
    (ParagraphKey::Indent, "indent"),
    (ParagraphKey::MarginLeft, "marginLeft"),
    (ParagraphKey::MarginRight, "marginRight"),
    (ParagraphKey::Level, "level"),
    (ParagraphKey::List, "list"),
    (ParagraphKey::Lang, "lang"),
    (ParagraphKey::LineSpacing, "lineSpacing"),
];

/// What the text of a dumped shape or table loses.
#[derive(Default)]
pub(crate) struct TextLoss {
    /// The colors of runs. A run takes neither a theme nor a system color.
    pub(crate) colors: bool,
    pub(crate) formatting: bool,
}

/// Whether a row has no height of its own.
pub(crate) fn least(table: &TableIndex, row: usize) -> bool {
    let height = table.row_height(row).ok().flatten();
    height.is_none_or(|height| height <= 0)
}

#[derive(Default)]
pub(crate) struct Cell {
    pub(crate) text: Option<String>,
    pub(crate) props: Props<'static>,
    pub(crate) span: Option<(usize, usize)>,
    pub(crate) paragraphs: Vec<Paragraph>,
}

impl Node<'_> {
    pub(crate) fn dump_table_index(&self) -> Option<&TableIndex> {
        let Item::Tree(tree) = self.item() else {
            return None;
        };
        tree.table_index().ok()
    }

    /// The cell texts as `data` spells them, if it can.
    pub(crate) fn table_text(&self) -> Option<String> {
        let Item::Tree(tree) = self.item() else {
            return None;
        };
        let table = tree.table_index().ok()?;
        let mut data = String::new();
        for row in 0..table.grid().ok()?.len() {
            for col in 0..table.cell_count(row).ok()? {
                let value = table.cell(row, col).ok()??.text().ok()?;
                if value.contains([',', ';', '\r', '\n']) || value.trim() != value {
                    return None;
                }
                if col > 0 {
                    data.push(',');
                } else if row > 0 {
                    data.push(';');
                }
                data.push_str(&value);
            }
        }
        Some(data)
    }

    /// The size of the grid, and in `props` what the new table needs besides
    /// its texts. The heights of the rows matter only if they are `sized`
    /// one by one.
    pub(crate) fn replay_table(
        &self,
        props: &mut Props<'static>,
        sized: bool,
        loss: &mut bool,
    ) -> Option<(usize, usize)> {
        let Item::Tree(tree) = self.item() else {
            return None;
        };
        let (rows, cols) = tree.table_shape().ok()?;
        let grid = tree.table_grid().ok()??;
        if rows == 0 || cols == 0 || grid.len() != rows || grid.iter().any(|&n| n as usize != cols)
        {
            return None;
        }
        // The add defaults enable both switches even without tblPr.
        for name in ["firstRow", "bandedRows"] {
            if props.get(Key::wire(name)).is_none() {
                props.push(Key::wire(name), false);
            }
        }
        let index = tree.table_index().ok()?;
        if let Some(id) = index.properties().ok()?.and_then(|p| p.style_id.as_deref()) {
            match style_id(id) {
                Ok(style) => props.push(Key::wire("style"), style),
                Err(_) => *loss = true,
            }
        }
        // Such rows are as high as their text. No table is added with them.
        if least(index, 0) {
            props.retain(&mut |key, _| key != "rowHeight");
        }
        let options =
            TableOptions::parse(props, Operation::Add, &SemanticLimits::default()).ok()?;
        let max = i128::from(litchi_drawingml::coordinate::MAX_EMU);
        if options
            .row_height
            .is_some_and(|h| h <= 0 || i128::from(h) * rows as i128 > max)
            || options.widths.is_some_and(|w| {
                w.len() != cols
                    || w.iter().any(|&n| n <= 0)
                    || w.iter().map(|&n| i128::from(n)).sum::<i128>() > max
            })
        {
            return None;
        }
        if sized && options.row_height.is_none() {
            let mut height = 0;
            for i in 0..rows {
                if !least(index, i) {
                    height += i128::from(index.row_height(i).ok()??);
                }
                if height > max {
                    return None;
                }
            }
        }
        Some((rows, cols))
    }

    pub(crate) fn replay_cell(
        &self,
        row: usize,
        column: usize,
        data: &mut String,
        loss: &mut TextLoss,
    ) -> Result<Option<Cell>> {
        let Some(table) = self.dump_table_index() else {
            return Ok(None);
        };
        let Some(cell) = table.cell(row, column)? else {
            return Ok(None);
        };
        let [width, height, right, down] = cell_merge(cell.xml()?)?;
        let mut result = Cell::default();
        if right.is_none() && down.is_none() && (width.is_some() || height.is_some()) {
            result.span = Some((width.unwrap_or(1) as usize, height.unwrap_or(1) as usize));
        }
        let properties = cell.properties()?;
        loss.formatting |= properties.picture;
        let props = &mut result.props;
        for (index, spec) in CELL_READ_PROPS.iter().enumerate() {
            let Some(key) = CellKey::at(index) else {
                continue;
            };
            if matches!(key, CellKey::BorderAll | CellKey::Image) {
                continue;
            }
            if let Some(value) = text::cell_value(&properties, key) {
                props.push(Key::wire(spec.name), spell(value, spec));
            }
        }
        if properties.fill == Some(litchi_pptx::opened::CellFill::None) {
            props.push(Key::wire("fill"), "none");
        }
        let mut value = String::new();
        #[cfg(test)]
        super::super::node::body_reads::note();
        if let Some(body) = cell.display_text_body()? {
            // New cells already wrap. A redundant wrap can prevent a batch
            // of adjacent cells from sharing an edit.
            if body
                .wrap
                .is_some_and(|wrap| wrap != litchi_drawingml::text::Wrap::Square)
            {
                props.push(Key::wire("wrap"), false);
            }
            let mut body = body.body;
            for &(key, name) in CELL_PARAGRAPH {
                if let Some(v) = text::uniform_paragraph_value(&body, key) {
                    props.push(
                        Key::wire(name),
                        spell(v, &PARAGRAPH_READ_PROPS[key as usize]),
                    );
                } else if body
                    .paragraphs
                    .iter()
                    .any(|p| text::paragraph_value(p, key).is_some())
                {
                    // Direction and before/after spacing are writable only
                    // as one broadcast to every paragraph in the cell.
                    loss.formatting = true;
                }
            }
            if let [para] = body.paragraphs.as_mut_slice()
                && para.runs.len() <= 1
                && para
                    .runs
                    .iter()
                    .all(|r| r.is_text() && !r.text.contains(['\n', '\r']))
                && !PARAGRAPH[1..]
                    .iter()
                    .any(|&(key, _)| text::paragraph_value(para, key).is_some())
            {
                if let Some(v) = text::paragraph_value(para, ParagraphKey::Align) {
                    props.push(Key::wire("align"), v.to_string());
                }
                if let Some(run) = para.runs.first_mut() {
                    character(run, props);
                    value = std::mem::take(&mut run.text);
                }
            } else {
                result.paragraphs = body.paragraphs;
            }
        }
        admit(&CELL_WRITE_TABLE, props, Operation::Set, loss);
        // The table writer trims and splits the data property.
        if value.trim() != value || value.contains([',', ';', '\n', '\r']) {
            result.text = Some(value);
        } else {
            data.push_str(&value);
        }
        Ok(Some(result))
    }
}

/// The value as the property prints it. The writer of a font size takes
/// points only, which a length on its own does not always print.
fn spell(value: Value<'_>, spec: &PropSpec) -> String {
    value.as_scalar().display(Some(spec.ty)).to_string()
}

/// Leave out the values that the writer refuses, each on its own.
fn admit<const N: usize, const A: usize>(
    table: &Table<TextSetter, N, A>,
    props: &mut Props<'_>,
    operation: Operation,
    loss: &mut TextLoss,
) {
    let limits = SemanticLimits::default();
    let accepts =
        |props: &Props<'_>| write::text::admit_for(table, props, operation, &limits).is_ok();
    let taken = accepts(props);
    props.retain(&mut |key, value| {
        let keep = super::super::fits_property(key, value)
            && (taken || {
                let name = Key::wire(key.to_owned());
                accepts(&Props::new().with(name, value.clone()))
            });
        if !keep {
            *(if key == "color" {
                &mut loss.colors
            } else {
                &mut loss.formatting
            }) = true;
        }
        keep
    });
}

fn character(run: &Run, props: &mut Props<'static>) {
    for &(key, name) in CHARACTER {
        if let Some(v) = text::run_value(&run.properties, key) {
            props.push(
                Key::wire(name),
                spell(v, &super::super::RUN_FIELDS[key as usize]),
            );
        }
    }
}

/// The properties that a paragraph can have on its own.
pub(crate) fn paragraph_props(para: &Paragraph, loss: &mut TextLoss) -> Props<'static> {
    let mut props = Props::new();
    for &(key, name) in PARAGRAPH {
        if let Some(v) = text::paragraph_value(para, key) {
            props.push(
                Key::wire(name),
                spell(v, &PARAGRAPH_READ_PROPS[key as usize]),
            );
        }
    }
    admit(&PARAGRAPH_WRITE_TABLE, &mut props, Operation::Add, loss);
    props
}

pub(crate) fn run_props(run: &Run, loss: &mut TextLoss) -> Props<'static> {
    let mut props = Props::new();
    for (i, spec) in super::super::RUN_FIELDS.iter().enumerate() {
        let Some(key) = RunKey::at(i) else { continue };
        if !matches!(
            key,
            RunKey::TextOutlineColor | RunKey::TextOutlineWidth | RunKey::Tooltip | RunKey::Link
        ) && let Some(value) = text::run_value(&run.properties, key)
        {
            props.push(Key::wire(spec.name), spell(value, spec));
        }
    }
    loss.formatting |= !run.is_text() || run.properties.symbol.is_some();
    admit(&RUN_WRITE_TABLE, &mut props, Operation::Add, loss);
    props
}
