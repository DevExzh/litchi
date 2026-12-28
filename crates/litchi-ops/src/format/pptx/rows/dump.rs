//! Table values that are writable but absent from the public cell projection.

use super::super::{
    Node,
    node::cell_merge,
    spec::{
        CELL_READ_PROPS, CELL_WRITE_TABLE, CellKey, PARAGRAPH_WRITE_TABLE, ParagraphKey,
        RUN_WRITE_TABLE, RunKey,
    },
    text, write,
};
use super::{Item, Operation, Props, SemanticLimits, TableOptions, style_id};
use crate::{Key, Result};

use litchi_drawingml::text::body::{Paragraph, Run};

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

#[derive(Default)]
pub(crate) struct Cell {
    pub(crate) text: Option<String>,
    pub(crate) props: Props<'static>,
    pub(crate) span: Option<(usize, usize)>,
    pub(crate) paragraphs: Vec<Paragraph>,
}

impl Node<'_> {
    pub(crate) fn dump_table_index(&self) -> Option<&litchi_pptx::table::shape::TableIndex> {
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

    pub(crate) fn replay_table(
        &self,
        props: &mut Props<'static>,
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
        if options.row_height.is_none() {
            let mut height = 0;
            for i in 0..rows {
                let h = index.row_height(i).ok()??;
                height += i128::from(h);
                if h <= 0 || height > max {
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
        loss: &mut bool,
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
        *loss |= properties.picture;
        let props = &mut result.props;
        for (index, spec) in CELL_READ_PROPS.iter().enumerate() {
            let Some(key) = CellKey::at(index) else {
                continue;
            };
            if matches!(key, CellKey::BorderAll | CellKey::Image) {
                continue;
            }
            if let Some(value) = text::cell_value(&properties, key) {
                props.push(Key::wire(spec.name), value.to_string());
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
                    props.push(Key::wire(name), v.to_string());
                } else if body
                    .paragraphs
                    .iter()
                    .any(|p| text::paragraph_value(p, key).is_some())
                {
                    // Direction and before/after spacing are writable only
                    // as one broadcast to every paragraph in the cell.
                    *loss = true;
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
        check_attributes(props, loss);
        if !props.is_empty()
            && write::text::admit_for(
                &CELL_WRITE_TABLE,
                props,
                Operation::Set,
                &SemanticLimits::default(),
            )
            .is_err()
        {
            *loss = true;
            *props = Props::new();
        }
        // The table writer trims and splits the data property.
        if value.trim() != value || value.contains([',', ';', '\n', '\r']) {
            result.text = Some(value);
        } else {
            data.push_str(&value);
        }
        Ok(Some(result))
    }
}

fn check_attributes(props: &mut Props<'_>, loss: &mut bool) {
    props.retain(&mut |key, value| {
        let keep = super::super::fits_property(key, value);
        *loss |= !keep;
        keep
    });
}

fn character(run: &Run, props: &mut Props<'static>) {
    for &(key, name) in CHARACTER {
        if let Some(v) = text::run_value(&run.properties, key) {
            props.push(Key::wire(name), v.to_string());
        }
    }
}

impl Cell {
    pub(crate) fn paragraph(&self, para: &Paragraph, loss: &mut bool) -> Props<'static> {
        let mut props = Props::new();
        for &(key, name) in PARAGRAPH {
            if let Some(v) = text::paragraph_value(para, key) {
                props.push(Key::wire(name), v.to_string());
            }
        }
        check_attributes(&mut props, loss);
        if write::text::admit_for(
            &PARAGRAPH_WRITE_TABLE,
            &props,
            Operation::Add,
            &SemanticLimits::default(),
        )
        .is_err()
        {
            *loss = true;
            props = Props::new();
        }
        props
    }
}

pub(crate) fn run_props(run: &Run, loss: &mut bool) -> Props<'static> {
    let mut props = Props::new();
    for (i, spec) in super::super::RUN_FIELDS.iter().enumerate() {
        let Some(key) = RunKey::at(i) else { continue };
        if !matches!(
            key,
            RunKey::TextOutlineColor | RunKey::TextOutlineWidth | RunKey::Tooltip | RunKey::Link
        ) && let Some(value) = text::run_value(&run.properties, key)
        {
            props.push(Key::wire(spec.name), value.to_string());
        }
    }
    *loss |= !run.is_text() || run.properties.symbol.is_some();
    check_attributes(&mut props, loss);
    if write::text::admit_for(
        &RUN_WRITE_TABLE,
        &props,
        Operation::Add,
        &SemanticLimits::default(),
    )
    .is_err()
    {
        *loss = true;
        props = Props::new();
    }
    props
}
