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

static CELL_PARAGRAPH: &[ParagraphKey] = &[
    ParagraphKey::Direction,
    ParagraphKey::SpaceBefore,
    ParagraphKey::SpaceAfter,
];

static CHARACTER: &[RunKey] = &[
    RunKey::Bold,
    RunKey::Italic,
    RunKey::Size,
    RunKey::FontLatin,
    RunKey::Color,
    RunKey::Underline,
    RunKey::Strike,
    RunKey::Baseline,
];

static PARAGRAPH: &[ParagraphKey] = &[
    ParagraphKey::Align,
    ParagraphKey::Indent,
    ParagraphKey::MarginLeft,
    ParagraphKey::MarginRight,
    ParagraphKey::Level,
    ParagraphKey::List,
    ParagraphKey::Lang,
    ParagraphKey::LineSpacing,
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
            put(props, spec, text::cell_value(&properties, key));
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
            for &key in CELL_PARAGRAPH {
                let shared = text::uniform_paragraph_value(&body, key);
                if shared.is_some() {
                    put(props, &PARAGRAPH_READ_PROPS[key as usize], shared);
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
                    .any(|&key| text::paragraph_value(para, key).is_some())
            {
                let align = text::paragraph_value(para, ParagraphKey::Align);
                put(
                    props,
                    &PARAGRAPH_READ_PROPS[ParagraphKey::Align as usize],
                    align,
                );
                if let Some(run) = para.runs.first_mut() {
                    character(run, props, true);
                    value = std::mem::take(&mut run.text);
                }
            } else {
                result.paragraphs = body.paragraphs;
            }
        }
        admit(&accepts(&CELL_WRITE_TABLE, Operation::Set), props, loss);
        // The table writer trims and splits the data property.
        if value.trim() != value || value.contains([',', ';', '\n', '\r']) {
            result.text = Some(value);
        } else {
            data.push_str(&value);
        }
        Ok(Some(result))
    }
}

/// Push the value as the property prints it. The writer of a font size takes
/// points only, which a length on its own does not always print.
fn put(props: &mut Props<'static>, spec: &PropSpec, value: Option<Value<'_>>) {
    if let Some(value) = value {
        let value = value.as_scalar().display(Some(spec.ty)).to_string();
        props.push(Key::wire(spec.name), value);
    }
}

/// Whether the writer that `table` describes takes the values.
fn accepts<const N: usize, const A: usize>(
    table: &Table<TextSetter, N, A>,
    operation: Operation,
) -> impl Fn(&Props<'_>) -> bool {
    move |props| {
        let limits = SemanticLimits::default();
        write::text::admit_for(table, props, operation, &limits).is_ok()
    }
}

/// Leave out the values that the writer refuses, each on its own.
fn admit(accepts: &dyn Fn(&Props<'_>) -> bool, props: &mut Props<'static>, loss: &mut TextLoss) {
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

fn character(run: &Run, props: &mut Props<'static>, cell: bool) {
    for (index, spec) in super::super::RUN_FIELDS.iter().enumerate() {
        let Some(key) = RunKey::at(index) else {
            continue;
        };
        let mut spec = *spec;
        if cell {
            if !CHARACTER.contains(&key) {
                continue;
            }
            if key == RunKey::FontLatin {
                // A cell has this name for it.
                spec.name = "font";
            }
        } else if matches!(
            key,
            RunKey::TextOutlineColor | RunKey::TextOutlineWidth | RunKey::Tooltip | RunKey::Link
        ) {
            continue;
        }
        put(props, &spec, text::run_value(&run.properties, key));
    }
}

/// The properties that a paragraph can have on its own.
pub(crate) fn paragraph_props(para: &Paragraph, loss: &mut TextLoss) -> Props<'static> {
    let mut props = Props::new();
    for &key in PARAGRAPH {
        let value = text::paragraph_value(para, key);
        put(&mut props, &PARAGRAPH_READ_PROPS[key as usize], value);
    }
    admit(
        &accepts(&PARAGRAPH_WRITE_TABLE, Operation::Add),
        &mut props,
        loss,
    );
    props
}

pub(crate) fn run_props(run: &Run, loss: &mut TextLoss) -> Props<'static> {
    let mut props = Props::new();
    character(run, &mut props, false);
    loss.formatting |= !run.is_text() || run.properties.symbol.is_some();
    admit(&accepts(&RUN_WRITE_TABLE, Operation::Add), &mut props, loss);
    props
}
