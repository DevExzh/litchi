//! Replay plain DOC tables after the paragraphs have their final positions.
use super::{Code, Error, FileFormat, Key, Out, Props, SemanticLimits};
use crate::batch::BatchItem;
use crate::format::doc::Node;
use litchi_doc::parts::tap::{CellProperties, TableJustification, TableProperties, WidthType};
use litchi_doc::parts::{chp::CharacterProperties, pap::ParagraphProperties};

#[derive(Default)]
pub(in crate::batch::dump) struct Tables {
    pub(in crate::batch::dump) locations: super::pictures::Locations,
    pub(super) pictures: super::pictures::Pictures,
    pub(in crate::batch::dump) plan: super::pictures::Plan,
    pending: Vec<BatchItem<'static>>,
    bytes: usize,
    exhausted: bool,
    omitted: Vec<&'static str>,
    check_layout: bool,
    formatting: Vec<BatchItem<'static>>,
    row_edits: Vec<BatchItem<'static>>,
}

impl Tables {
    fn omit(&mut self, group: &'static str) {
        if !self.omitted.contains(&group) {
            self.omitted.push(group);
        }
    }

    pub(in crate::batch::dump) fn queue(&mut self, node: &Node<'_>, at: usize) {
        let before = self.pending.len();
        let start = self.locations.0.len();
        self.queue_table(node, at);
        if self.pending.len() == before {
            // The whole table was skipped. Include nested cells, without
            // counting a picture twice if an earlier cell was inspected.
            self.locations.0.truncate(start);
            self.locations.omitted(node);
        }
    }

    fn queue_table(&mut self, node: &Node<'_>, at: usize) {
        // Even the table marks alone would fill the replay history. Do not
        // keep constructing commands for the tail of a long document.
        if self.bytes.saturating_mul(self.pending.len())
            > SemanticLimits::default().max_snapshot_bytes()
        {
            self.exhausted = true;
            self.omit("tables beyond replay limits");
            return;
        }
        let Some(table) = node.replay_table() else {
            self.omit("table structure");
            return;
        };
        if table.iter_rows().any(|r| {
            r.properties().is_some_and(|p| {
                p.positioning.is_some()
                    || p.horizontal_position != Default::default()
                    || p.vertical_position != Default::default()
            })
        }) {
            self.omit("floating table position (table skipped)");
            return;
        }
        let widths = Node::replay_widths(table);
        if widths.is_none()
            && !table.iter_rows().any(|r| {
                r.properties().is_some_and(|p| {
                    table
                        .properties()
                        .is_some_and(|first| p.cell_boundaries != first.cell_boundaries)
                })
            })
        {
            self.omit("table width or grid (table skipped)");
            return;
        }
        let fallback = widths
            .is_none()
            .then_some((self.omitted.len(), self.check_layout));
        let before = self.formatting.len();
        let rows_before = self.row_edits.len();
        let Some((props, bytes)) = self.properties(table, widths, node) else {
            self.formatting.truncate(before);
            self.row_edits.truncate(rows_before);
            if let Some((warnings, layout)) = fallback {
                // No row was emitted. Discard any cell-specific diagnostics
                // and trial requirement collected for this grid.
                self.omitted.truncate(warnings);
                self.check_layout = layout;
                self.omit("table width or grid (table skipped)");
            } else {
                self.omit("table content or layout (table skipped)");
            }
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
        widths: Option<String>,
        node: &Node<'_>,
    ) -> Option<(Props<'static>, usize)> {
        let first = table.iter_rows().next()?.properties()?;
        let separate = widths.is_none();
        let mut widths = widths.unwrap_or_default();
        let cols = if separate {
            table
                .iter_rows()
                .map(|r| r.properties().map_or(0, |p| p.cell_count))
                .max()?
        } else {
            first.cell_count
        };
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
        // Describe what add will reproduce. Full property comparisons below
        // also catch future fields without a separate list of unsupported keys.
        let mut expected = TableProperties {
            cell_count: cols,
            cell_boundaries: first.cell_boundaries.clone(),
            justification: first.justification,
            auto_fit: first.auto_fit,
            cell_spacing: first.cell_spacing,
            preferred_width: first.preferred_width.filter(|w| match w.width_type {
                WidthType::Twips => (1..=31680).contains(&w.value),
                WidthType::Percentage => (0..=30000).contains(&w.value),
                WidthType::Auto => false,
            }),
            preferred_indent: first.preferred_indent.filter(|w| {
                w.width_type == WidthType::Twips && (-31560..=31680).contains(&w.value)
            }),
            indent_left: first.preferred_indent.map_or(0, |w| w.value),
            ..Default::default()
        };
        for (key, side, dest) in [
            ("border.top", first.border_top, &mut expected.border_top),
            (
                "border.bottom",
                first.border_bottom,
                &mut expected.border_bottom,
            ),
            ("border.left", first.border_left, &mut expected.border_left),
            (
                "border.right",
                first.border_right,
                &mut expected.border_right,
            ),
            (
                "border.horizontal",
                first.border_horizontal,
                &mut expected.border_horizontal,
            ),
            (
                "border.vertical",
                first.border_vertical,
                &mut expected.border_vertical,
            ),
        ] {
            if let Some(b) = side
                && let Some(value) = crate::format::doc::replay_border(b)
            {
                props.push(Key::wire(key), value);
                *dest = Some(litchi_doc::parts::tap::BorderStyle {
                    shadow: false,
                    frame: false,
                    ..b
                });
            }
        }
        for (r, row) in table.iter_rows().enumerate() {
            let p = row.properties()?;
            if separate {
                use std::fmt::Write;
                if p.cell_count == 0
                    || p.cell_count != row.cell_count().ok()?
                    || p.cell_boundaries.len() != p.cell_count + 1
                    || p.cell_properties.len() != p.cell_count
                {
                    return None;
                }
                if r != 0 {
                    widths.push(';');
                }
                let mut total = indent.max(0);
                for (i, edges) in p.cell_boundaries.windows(2).enumerate() {
                    let width = match p.cell_properties[i].preferred_width {
                        Some(w) if w.width_type == WidthType::Twips => i32::from(w.value),
                        None => i32::from(edges[1]) - i32::from(edges[0]),
                        _ => return None,
                    };
                    total += width;
                    if width <= 0 || total > 31680 {
                        return None;
                    }
                    if i != 0 {
                        widths.push(',');
                    }
                    write!(widths, "{width}dxa").ok()?;
                }
                expected.cell_count = p.cell_count;
                expected.cell_boundaries.clone_from(&p.cell_boundaries);
            } else if p.cell_boundaries != first.cell_boundaries || row.cell_count().ok()? != cols {
                return None;
            }
            if p.preferred_width != first.preferred_width
                || p.preferred_indent != first.preferred_indent
                || p.justification != first.justification
                || p.auto_fit != first.auto_fit
                || p.cell_spacing != first.cell_spacing
            {
                return None;
            }
            if p.table_style_index.is_some() || p.table_look.is_some() {
                self.omit("table style");
            }
            if p.preferred_width != expected.preferred_width {
                self.omit("table width");
            }
            if p.preferred_indent != expected.preferred_indent {
                self.omit("table indent");
            }
            // The command supplies the resolved justification. A cleared
            // cell side, in contrast, must still override the table line.
            expected.legacy_physical_justification = p.legacy_physical_justification;
            expected.modern_logical_justification = p.modern_logical_justification;
            expected.cell_properties.clear();
            if r != 0 {
                data.push(';');
            }
            let before = self.formatting.len();
            let mut cleared = 0;
            for (c, cell) in row.cells().ok()?.iter().enumerate() {
                let value = crate::format::doc::cell_text(node.doc(), cell).ok()?;
                let pictures = value.contains('\u{1}');
                if pictures && matches!(self.plan, super::pictures::Plan::Without(_)) {
                    return None;
                }
                let value = if pictures {
                    self.pictures.pictured_cell = true;
                    std::borrow::Cow::Owned(value.replace('\u{1}', ""))
                } else {
                    value
                };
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
                data.push_str(&value);
                let cell_props = cell.properties()?;
                if [
                    cell_props.padding_top,
                    cell_props.padding_left,
                    cell_props.padding_bottom,
                    cell_props.padding_right,
                ]
                .iter()
                .any(|&side| side != padding)
                {
                    self.omit("cell margins");
                    padding = None;
                }
                let projected = CellProperties {
                    preferred_width: cell_props.preferred_width,
                    direct_style: cell_props.direct_style,
                    padding_top: padding,
                    padding_left: padding,
                    padding_bottom: padding,
                    padding_right: padding,
                    ..Default::default()
                };
                if cell_props != &projected {
                    self.omit("cell formatting");
                }
                expected.cell_properties.push(projected);
                let mut edits = Props::new();
                self.clears(cell_props, &expected, &mut edits);
                cleared += edits.len();
                for para in cell.paragraphs_including_nested() {
                    self.paragraph(node, para, &mut edits);
                }
                self.cell_edit(edits, r, c);
                if pictures {
                    let [para] = cell.paragraphs_including_nested() else {
                        return None;
                    };
                    self.cell_pictures(node, para, r, c)?;
                }
            }
            // Check the inline formatting page with the actual writer if
            // the grid or the added border modifiers could crowd it out.
            self.check_layout |= (cols > 8 && self.formatting.len() > before) || cleared > 4;
            // Leave space for these modifiers in the replayed row PAPX.
            expected.is_header_row = false;
            expected.allow_row_break = true;
            expected.row_height = None;
            if (p.is_header_row || !p.allow_row_break || p.row_height.is_some())
                && cols <= 8
                && cleared == 0
                && Self::room(self.row_edits.len())
            {
                let mut edits = Props::new();
                if p.is_header_row {
                    edits.push(Key::wire("header"), true);
                    expected.is_header_row = true;
                }
                if !p.allow_row_break {
                    edits.push(Key::wire("cantSplit"), true);
                    expected.allow_row_break = false;
                }
                if let Some(h) = p
                    .row_height
                    .filter(|h| (1..=31680).contains(&h.unsigned_abs()))
                {
                    edits.push(
                        Key::wire(if h < 0 { "height.exact" } else { "height" }),
                        i64::from(h).abs(),
                    );
                    expected.row_height = Some(h);
                }
                if !edits.is_empty() {
                    let mut item = BatchItem::new("set");
                    item.path =
                        Some(format!("/body/tbl[{}]/tr[{}]", self.pending.len() + 1, r + 1).into());
                    item.props = Some(edits);
                    self.row_edits.push(item);
                }
            }
            if p != &expected {
                self.omit("row or table formatting");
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
        if let Some(w) = expected.preferred_width {
            if w.width_type == WidthType::Percentage {
                props.push(
                    Key::wire("width"),
                    format!("{}%", f64::from(w.value) / 50.0),
                );
            } else {
                props.push(Key::wire("width"), i64::from(w.value));
            }
        }
        if let Some(w) = expected.preferred_indent {
            props.push(Key::wire("indent"), i64::from(w.value));
        }
        if let Some(s) = first.cell_spacing {
            props.push(Key::wire("cellSpacing"), i64::from(s.width));
        }
        if let Some(p) = padding
            && (0..=31680).contains(&p)
        {
            props.push(Key::wire("padding"), i64::from(p));
        }
        Some((props, bytes))
    }

    fn clears(
        &mut self,
        cell: &CellProperties,
        table: &TableProperties,
        edits: &mut Props<'static>,
    ) {
        let d = cell.direct_style;
        if d.shading && cell.shading.is_none() && !cell.shading_inherits_from_style {
            self.omit("cleared cell shading");
        }
        let b = &cell.borders;
        let t = cell.border_type_overrides;
        let h = table.border_horizontal.is_some();
        let v = table.border_vertical.is_some();
        // A missing border with a direct flag suppresses an inherited line.
        // Without a matching table line the cell setter cannot store nil.
        let mut side = |key: &'static str,
                        direct,
                        line: Option<litchi_doc::parts::tap::BorderStyle>,
                        kind,
                        inherited: bool| {
            use litchi_doc::parts::tap::BorderType::None as Off;
            if (direct && line.is_none_or(|b| b.border_type == Off)) || kind == Some(Off) {
                if inherited && Self::room(self.formatting.len()) {
                    edits.push(Key::wire(key), "none");
                } else {
                    self.omit(key);
                }
            }
        };
        side(
            "border.top",
            d.border_top,
            b.top,
            t.top,
            h || table.border_top.is_some(),
        );
        side(
            "border.left",
            d.border_left,
            b.left,
            t.left,
            v || table.border_left.is_some(),
        );
        side(
            "border.bottom",
            d.border_bottom,
            b.bottom,
            t.bottom,
            h || table.border_bottom.is_some(),
        );
        side(
            "border.right",
            d.border_right,
            b.right,
            t.right,
            v || table.border_right.is_some(),
        );
        side(
            "border.tl2br",
            d.border_diagonal_down,
            b.diagonal_down,
            None,
            false,
        );
        side(
            "border.tr2bl",
            d.border_diagonal_up,
            b.diagonal_up,
            None,
            false,
        );
        // Only the four outer sides can produce edits here. A single
        // modifier leaves room on the row's formatting page for later cells.
        if edits.len() == 4 {
            *edits = Props::from_wire([("border.all", "none")]);
        }
    }

    // Each set retains both endpoints of a growing document. Bound the
    // queue before allocating paths and property maps for thousands of cells.
    fn room(n: usize) -> bool {
        n.saturating_mul(n)
            .saturating_mul(super::limits::BODY_EDIT_BYTES)
            <= SemanticLimits::default().max_snapshot_bytes()
    }

    fn paragraph(
        &mut self,
        node: &Node<'_>,
        para: &litchi_doc::Paragraph,
        props: &mut Props<'static>,
    ) {
        let p = para.properties();
        if p.style_index.unwrap_or_default() != 0 {
            self.omit("paragraph style");
        }
        if para.needs_list_label_context()
            || p.list_level.is_some()
            || p.list_format_override.is_some()
        {
            self.omit("list");
        }
        if p != &(ParagraphProperties {
            in_table: true,
            table_nesting_level: 1,
            is_table_cell_end: true,
            style_index: Some(0),
            ..Default::default()
        }) {
            self.omit("paragraph formatting");
        }
        let mut runs = para
            .iter_runs()
            .filter(|r| !r.has_image() && r.properties().is_revision_deleted != Some(true));
        let Some(run) = runs.next() else { return };
        let ch = run.properties();
        if runs.any(|other| other.properties() != ch) {
            self.omit("mixed character formatting");
            return;
        }
        if ch.style_index.is_some() {
            self.omit("character style");
        }
        if !Self::room(self.formatting.len()) || para.text().is_ok_and(str::is_empty) {
            if ch != &CharacterProperties::default() {
                self.omit("character formatting");
            }
            return;
        }
        let mut expected = CharacterProperties::default();
        if let Some(v) = ch.is_bold {
            props.push(Key::wire("bold"), v);
            expected.is_bold = Some(v);
        }
        if let Some((r, g, b)) = ch.color {
            props.push(Key::wire("color"), format!("#{r:02X}{g:02X}{b:02X}"));
            expected.color = ch.color;
        }
        if let Some(size) = ch.font_size.filter(|s| (2..=3276).contains(s)) {
            props.push(Key::wire("size"), format!("{}pt", f64::from(size) / 2.0));
            expected.font_size = Some(size);
        }
        if let Some(slot) = ch.font_index
            && let Ok(Some(name)) = node.doc().parsed().font_name(slot)
            && !name.trim().is_empty()
        {
            props.push(Key::wire("font"), name.to_owned());
            expected.font_index = Some(slot);
        }
        if ch != &expected {
            self.omit("character formatting");
        }
    }

    fn cell_pictures(
        &mut self,
        node: &Node<'_>,
        para: &litchi_doc::Paragraph,
        r: usize,
        c: usize,
    ) -> Option<()> {
        let parent = format!(
            "/body/tbl[{}]/tr[{}]/tc[{}]/p[1]",
            self.pending.len() + 1,
            r + 1,
            c + 1
        );
        let start = self.formatting.len();
        let mut prefix = start;
        let mut text = false;
        let mut remaining = para.text().ok()?.trim_end_matches('\u{1}').len();
        for run in para.iter_runs() {
            let content = run.text().ok()?;
            remaining = remaining.saturating_sub(content.len());
            if !content.contains('\u{1}') {
                text |= !content.is_empty();
                continue;
            }
            let usable = run.properties().is_revision_deleted != Some(true)
                && (!text || remaining == 0)
                && Self::room(self.formatting.len());
            let props = usable
                .then(|| self.pictures.props(node.doc().parsed(), run))
                .flatten();
            let n = content.matches('\u{1}').count();
            let lost = n - usize::from(props.is_some());
            if lost != 0 {
                self.locations.record(
                    &format!("{}/tr[{}]/tc[{}]", node.positional_path(), r + 1, c + 1),
                    lost,
                );
            }
            let Some(props) = props else { continue };
            let mut item = BatchItem::new("add");
            item.parent = Some(parent.clone().into());
            item.kind = Some("picture".into());
            item.props = Some(props);
            if !text {
                item.index = Some(0);
                prefix += 1;
            }
            self.formatting.push(item);
        }
        // Insertions before all text replay in reverse order.
        self.formatting[start..prefix].reverse();
        Some(())
    }

    fn cell_edit(&mut self, props: Props<'static>, r: usize, c: usize) {
        if props.is_empty() {
            return;
        }
        if self.formatting.len() >= SemanticLimits::default().max_operations() {
            self.omit("cell formatting");
            return;
        }
        let mut item = BatchItem::new("set");
        item.path = Some(
            format!(
                "/body/tbl[{}]/tr[{}]/tc[{}]",
                self.pending.len() + 1,
                r + 1,
                c + 1
            )
            .into(),
        );
        item.props = Some(props);
        self.formatting.push(item);
    }

    /// With pictures, check the entire plan together, after the comments.
    pub(super) fn finish(mut self, out: &mut Out) -> bool {
        let mut check_pictures = false;
        let start = out.items.len();
        let count = self.pending.len();
        if count != 0 && self.pictures.any() {
            // Even the set of tables can change when pictures are omitted.
            // Never choose a prefix of this larger set at the expense of
            // the tables and cell edits available without pictures.
            out.items.extend(self.pending.drain(..).rev());
            out.items.append(&mut self.formatting);
            out.items.append(&mut self.row_edits);
            check_pictures = self.check_layout || !super::limits::certainly_fits(&out.items);
            if self.exhausted {
                out.doc_marks.tables.plan = super::pictures::Plan::Retry;
            }
        } else if count != 0 && (!self.exhausted || super::limits::certainly_fits(&out.items)) {
            out.items.extend(self.pending.drain(..).rev());
            out.items.append(&mut self.formatting);
            // Row overrides are optional. They must never displace a table
            // or a cell edit, or require an additional trial replay.
            if !self.row_edits.is_empty() {
                let before = out.items.len();
                out.items.append(&mut self.row_edits);
                if self.check_layout || !super::limits::certainly_fits(&out.items) {
                    out.items.truncate(before);
                    self.omit("row formatting");
                }
            }
            // Give the data priority over separate text edits. Do not try
            // per-cell edits on a large table already near the history cap.
            let mut fits = super::limits::tables_fit(&out.items);
            if out.items.len() > start + count && !fits {
                out.items.truncate(start + count);
                fits = super::limits::tables_fit(&out.items);
                self.omit("cell borders or character formatting");
            }
            if self.check_layout || !fits {
                // Insert backwards to preserve paragraph positions. Keep earlier
                // tables first and rank cell edits after the tables they address.
                let mut ranks = vec![0; start];
                ranks.extend((1..=count as u32).rev());
                ranks.extend(count as u32 + 1..=(out.items.len() - start) as u32);
                super::super::trial::settle(
                    FileFormat::Doc,
                    &mut out.items,
                    &mut ranks,
                    true,
                    &|items, _| super::limits::retained(items),
                    &mut |_, _, item| {
                        self.omit(if item.path.is_some() {
                            "cell borders or character formatting"
                        } else {
                            "tables beyond replay limits"
                        })
                    },
                );
            }
        } else if count != 0 {
            self.omit("tables beyond replay limits");
        }
        if !self.omitted.is_empty() {
            out.warnings.push(
                Error::new(
                    Code::UnsupportedProperty,
                    format!("DOC table replay omitted {}", self.omitted.join(", ")),
                )
                .with_format(FileFormat::Doc),
            );
        }
        check_pictures
    }
}
