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
        // Even the table marks alone would fill the replay history. Do not
        // keep constructing commands for the tail of a long document.
        if self.bytes.saturating_mul(self.pending.len())
            > SemanticLimits::default().max_snapshot_bytes()
        {
            self.omitted = true;
            return;
        }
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
        &mut self,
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
        let span =
            i32::from(*first.cell_boundaries.last()?) - i32::from(*first.cell_boundaries.first()?);
        let indent = first
            .preferred_indent
            .filter(|w| w.width_type == WidthType::Twips)
            .map_or(0, |w| i32::from(w.value));
        if span > 31680 || span + indent > 31680 {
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
            self.omitted |= p.is_header_row
                || !p.allow_row_break
                || p.row_height.is_some()
                || p.table_style_index.is_some()
                || p.right_to_left
                || p.table_look.is_some();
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
                self.omitted |= p.fit_text
                    || p.no_wrap
                    || p.hide_mark
                    || p.shading.is_some()
                    || p.borders != Default::default()
                    || p.text_direction != Default::default()
                    || p.vertical_alignment != Default::default()
                    || p.merge_status != Default::default()
                    || p.vertical_merge_status != Default::default();
                if [
                    p.padding_top,
                    p.padding_left,
                    p.padding_bottom,
                    p.padding_right,
                ]
                .iter()
                .any(|&s| s != padding)
                {
                    self.omitted = true;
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
        if let Some(w) = first.preferred_width
            && w.width_type == WidthType::Percentage
        {
            props.push(
                Key::wire("width"),
                format!("{}%", f64::from(w.value) / 50.0),
            );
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
            if let Some(side) = side {
                if let Some(value) = crate::format::doc::replay_border(side) {
                    props.push(Key::wire(key), value);
                } else {
                    self.omitted = true;
                }
            }
        }
        Some((props, bytes))
    }

    pub(super) fn finish(mut self, out: &mut Out) {
        if self.pending.is_empty() && !self.omitted {
            return;
        }
        let start = out.items.len();
        // Later tables first. Positions in front of them still name the
        // same paragraphs, even if a previous table could not be replayed.
        out.items.extend(self.pending.into_iter().rev());
        if start < out.items.len() && !super::limits::certainly_fits(&out.items) {
            if super::limits::certainly_fits(&out.items[..start]) {
                // Tables are inserted in reverse order but the earliest in the
                // document have priority. None shifts an earlier insertion.
                let mut ranks = vec![0; start];
                ranks.extend((1..=(out.items.len() - start) as u32).rev());
                super::super::trial::settle(
                    super::FileFormat::Doc,
                    &mut out.items,
                    &mut ranks,
                    true,
                    &super::limits::retained,
                    &mut |_, _, _| self.omitted = true,
                );
            } else {
                out.items.truncate(start);
                self.omitted = true;
            }
        }
        if self.omitted {
            warn(
                out,
                "DOC table replay keeps plain rectangular data and uniform layout only. Other formatting and tables outside replay limits are omitted",
            );
        }
    }
}
