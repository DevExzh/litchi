//! Replay plain rectangular DOC tables after the paragraphs have their final positions.
use super::{Key, Out, Props, SemanticLimits, warn};
use crate::batch::BatchItem;
use litchi_doc::parts::tap::{TableJustification, WidthType};

#[derive(Default)]
pub(in crate::batch::dump) struct Tables {
    pending: Vec<BatchItem<'static>>,
    bytes: usize,
    omitted: bool,
}

impl Tables {
    pub(in crate::batch::dump) fn queue(&mut self, node: &crate::format::doc::Node<'_>, at: usize) {
        let Some((table, widths)) = node.replay_table() else {
            self.omitted = true;
            return;
        };
        let Some((props, bytes)) = self.properties(table, widths) else {
            self.omitted = true;
            return;
        };
        let mut item = BatchItem::new("add");
        item.parent = Some("/body".into());
        item.kind = Some("table".into());
        item.index = i32::try_from(at).ok();
        item.props = Some(props);
        self.pending.push(item);
        self.bytes += bytes;
    }

    fn properties(
        &self,
        table: &litchi_doc::Table,
        widths: String,
    ) -> Option<(Props<'static>, usize)> {
        let first = table.iter_rows().next()?.properties()?;
        let cols = first.cell_count;
        let limits = SemanticLimits::default();
        let count = cols.checked_mul(table.row_count().ok()?)?;
        if !(1..=63).contains(&cols)
            || count > limits.max_expanded_targets()
            || self.bytes + count * 512 > limits.max_staged_bytes()
        {
            return None;
        }
        let mut props = Props::new();
        let mut data = String::new();
        let mut padding = first.cell_properties.first()?.padding_top;
        for (r, row) in table.iter_rows().enumerate() {
            let p = row.properties()?;
            if p.cell_boundaries != first.cell_boundaries
                || row.cell_count().ok()? != cols
                || p.preferred_width != first.preferred_width
                || p.preferred_indent != first.preferred_indent
                || p.justification != first.justification
                || p.auto_fit != first.auto_fit
                || p.cell_spacing != first.cell_spacing
            {
                return None;
            }
            if r != 0 {
                data.push(';');
            }
            for (c, cell) in row.cells().ok()?.iter().enumerate() {
                let value = cell.text().ok()?;
                if cell.direct_paragraph_indices().count()
                    != cell.paragraphs_including_nested().len()
                    || value.contains([',', ';', '\u{fffc}'])
                    || value.chars().any(|v| v.is_control() && v != '\t')
                    || data.len() + value.len() > 512 * 1024
                {
                    return None;
                }
                if c != 0 {
                    data.push(',');
                }
                data.push_str(value);
                let p = cell.properties()?;
                if [
                    p.padding_top,
                    p.padding_left,
                    p.padding_bottom,
                    p.padding_right,
                ]
                .iter()
                .any(|&s| s != padding)
                {
                    padding = None;
                }
            }
        }
        let bytes = count * 512 + data.len() * 2;
        if self.bytes + bytes > limits.max_staged_bytes() {
            return None;
        }
        props.push(Key::wire("data"), data);
        props.push(Key::wire("colWidths"), widths);
        props.push(
            Key::wire("layout"),
            if first.auto_fit { "autofit" } else { "fixed" },
        );
        props.push(
            Key::wire("align"),
            match first.justification {
                TableJustification::Left => "left",
                TableJustification::Right => "right",
                TableJustification::Center => "center",
            },
        );
        for (key, width, min) in [
            ("width", first.preferred_width, 1),
            ("indent", first.preferred_indent, -31560),
        ] {
            if let Some(w) = width
                && w.width_type == WidthType::Twips
                && (min..=31680).contains(&w.value)
            {
                props.push(Key::wire(key), i64::from(w.value));
            }
        }
        if let Some(s) = first.cell_spacing {
            props.push(Key::wire("cellSpacing"), i64::from(s.width));
        }
        if let Some(p) = padding
            && (0..=31680).contains(&p)
        {
            props.push(Key::wire("padding"), i64::from(p));
        }
        for (key, side) in [
            ("border.top", first.border_top),
            ("border.bottom", first.border_bottom),
            ("border.left", first.border_left),
            ("border.right", first.border_right),
            ("border.horizontal", first.border_horizontal),
            ("border.vertical", first.border_vertical),
        ] {
            if let Some(value) = side.and_then(crate::format::doc::replay_border) {
                props.push(Key::wire(key), value);
            }
        }
        Some((props, bytes))
    }

    pub(super) fn finish(self, out: &mut Out) {
        if self.pending.is_empty() && !self.omitted {
            return;
        }
        let start = out.items.len();
        // Later tables first. Positions in front of them still name the
        // same paragraphs, even if a previous table could not be replayed.
        out.items.extend(self.pending.into_iter().rev());
        if start < out.items.len() && !super::limits::certainly_fits(&out.items) {
            out.items.truncate(start);
        }
        {
            warn(
                out,
                "DOC table replay keeps plain rectangular data and uniform layout only. Other formatting and tables outside replay limits are omitted",
            );
        }
    }
}
