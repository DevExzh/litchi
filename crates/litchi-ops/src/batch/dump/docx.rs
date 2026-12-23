//! Replay direct Word table formatting after each row has its final cell count.
use super::{Code, Error, Node, Out, Props, Result};
use crate::Key;
use std::fmt::Write as _;

#[derive(Default)]
struct Omitted {
    table: usize,
    rows: usize,
    merges: usize,
    budget: usize,
    bad_cells: usize,
    first_bad: String,
}

impl Omitted {
    fn report(&self, out: &mut Out) {
        for (n, unit, what) in [
            (
                self.rows,
                "row",
                "with unsupported or unreadable formatting",
            ),
            (
                self.merges,
                "cell",
                "with merge markers outside a rectangular grid",
            ),
            (
                self.budget,
                "row or cell edit",
                "to fit the replay history limit",
            ),
        ] {
            if n != 0 {
                out.warnings.push(Error::new(
                    Code::UnsupportedProperty,
                    format!(
                        "dump skipped {n} {unit}{} {what} at /body/tbl[{}]",
                        if n == 1 { "" } else { "s" },
                        self.table
                    ),
                ));
            }
        }
        if self.bad_cells != 0 {
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                format!(
                    "dump skipped unreadable formatting in {} cells starting at {}",
                    self.bad_cells, self.first_bad
                ),
            ));
        }
    }
}

#[derive(Default)]
pub(super) struct Tables {
    extra: Vec<(usize, usize, bool)>,
    cells: usize,
    bytes: Option<usize>,
    omitted: Vec<Omitted>,
    rows: bool,
    merges: bool,
    skip: bool,
}

impl Tables {
    pub(super) fn finish(out: &mut Out) {
        let tables = std::mem::take(&mut out.docx_tables);
        let mut omitted = tables.omitted;
        if !tables.extra.is_empty() && Self::exceeds(out, tables.cells) {
            let mut extra = tables.extra.iter().copied().peekable();
            let mut index = 0;
            out.items.retain_mut(|item| {
                let drop = extra.next_if(|(i, ..)| *i == index);
                index += 1;
                let Some((_, table, standalone)) = drop else {
                    return true;
                };
                omitted[table].budget += 1;
                if standalone {
                    return false;
                }
                if let Some(props) = item.props.as_mut() {
                    *props = std::mem::take(props)
                        .into_iter()
                        .filter(|(k, _)| {
                            !matches!(k.as_str(), "vmerge" | "hmerge" | "cnfStyle" | "width")
                        })
                        .collect();
                }
                true
            });
        }
        for entry in omitted {
            entry.report(out);
        }
    }

    // Every additional cell edit keeps two complete XML snapshots. Reserve
    // room for generated paragraphs, table markup and XML escaping. If the
    // edit budget is tight, keep all of the original content operations.
    fn exceeds(out: &Out, cells: usize) -> bool {
        let limits = crate::transaction::SemanticLimits::default();
        let count = out.items.len();
        let text: usize = out
            .items
            .iter()
            .filter_map(|i| i.props.as_ref())
            .flat_map(|p| p.iter())
            .filter_map(|(_, v)| v.as_text())
            .map(str::len)
            .sum();
        let bytes = 8192usize
            .saturating_add(cells.saturating_mul(128))
            .saturating_add(count.saturating_mul(256))
            .saturating_add(text.saturating_mul(6));
        count > limits.max_operations() || bytes > limits.max_snapshot_bytes() / count / 2
    }

    pub(super) fn grid(
        out: &mut Out,
        table: &crate::format::docx::Node<'_>,
        index: usize,
        rows: usize,
        cols: usize,
        add: &mut Props<'static>,
    ) -> Result<Vec<u32>> {
        let state = &mut out.docx_tables;
        state.omitted.push(Omitted {
            table: index,
            ..Default::default()
        });
        state.cells = state.cells.saturating_add(rows.saturating_mul(cols));
        // Each additional edit can retain both XML snapshots. Account for
        // all tables up front so a sequence of small tables has one budget.
        let bytes = *state.bytes.get_or_insert_with(|| table.dump_table_bytes());
        let limits = crate::transaction::SemanticLimits::default();
        let edits = out.items.len().saturating_add(state.cells.max(bytes / 128));
        let estimate = bytes.max(state.cells.saturating_mul(128));
        state.skip =
            edits >= limits.max_operations() || estimate > limits.max_snapshot_bytes() / 2 / edits;
        state.rows = false;
        state.merges = false;
        if let Some(block) = table.block()? {
            let xml = block.xml_bytes();
            state.rows = memchr::memmem::find(xml, b"trPr").is_some();
            if !state.skip
                && (memchr::memmem::find(xml, b"vMerge").is_some()
                    || memchr::memmem::find(xml, b"hMerge").is_some())
            {
                state.merges = table
                    .table()?
                    .is_some_and(|t| t.has_regular_merges().unwrap_or(false));
            }
        }
        let grid = table.dump_grid()?;
        if grid.len() != cols {
            return Ok(Vec::new());
        }
        let mut widths = Vec::with_capacity(cols);
        let mut value = String::new();
        for w in grid {
            let Some(n @ 1..) = w else {
                return Ok(Vec::new());
            };
            if !value.is_empty() {
                value.push(',');
            }
            let _ = write!(value, "{n}");
            widths.push(n);
        }
        add.push(Key::wire("colWidths"), value);
        Ok(widths)
    }

    fn set(out: &mut Out, path: &str, props: Props<'static>, row: bool) {
        if props.is_empty() {
            return;
        }
        let optional = |k: &str| matches!(k, "width" | "cnfStyle" | "vmerge" | "hmerge");
        if row || props.iter().any(|(k, _)| optional(k.as_str())) {
            let standalone = row || props.iter().all(|(k, _)| optional(k.as_str()));
            out.docx_tables.extra.push((
                out.items.len(),
                out.docx_tables.omitted.len() - 1,
                standalone,
            ));
        }
        out.set(path, props);
    }

    pub(super) fn cell(
        out: &mut Out,
        cell: &crate::format::docx::Node<'_>,
        path: &str,
        width: u32,
    ) -> Result<()> {
        let state = &mut out.docx_tables;
        let Some(report) = state.omitted.last_mut() else {
            return Ok(());
        };
        match cell.dump_cell_layout(
            width,
            state.merges,
            state.skip,
            &mut report.budget,
            &mut report.merges,
        ) {
            Ok(Some(props)) => Self::set(out, path, props, false),
            Ok(None) => {},
            Err(error) if error.code() == Code::CorruptFile => {
                if report.bad_cells == 0 {
                    report.first_bad = path.to_owned();
                }
                report.bad_cells += 1;
            },
            Err(error) => return Err(error),
        }
        Ok(())
    }

    pub(super) fn row(
        out: &mut Out,
        node: &Node<'_>,
        path: &str,
        index: usize,
        cells: usize,
        columns: usize,
    ) -> Result<()> {
        let state = &mut out.docx_tables;
        if !state.rows {
            return Ok(());
        }
        let Some(node) = node.as_docx() else {
            return Ok(());
        };
        let Some(report) = state.omitted.last_mut() else {
            return Ok(());
        };
        if state.skip
            && let Some(row) = node.as_row()?
        {
            // In a conventional row these names share the row prefix and
            // the first property is direct. Other spellings, including
            // namespace changes, go through the typed reader.
            let xml = row.xml_bytes();
            if memchr::memmem::find(xml, b"trPr").is_none() {
                return Ok(());
            }
            if let Some(tag) = xml.strip_prefix(b"<w:tr><w:trPr><w:")
                && let Some(end) = memchr::memchr(b'>', tag)
                && memchr::memmem::find(&tag[..end], b"xmlns").is_none()
                && matches!(
                    tag[..end]
                        .split(|b| b.is_ascii_whitespace() || *b == b'/')
                        .next(),
                    Some(
                        b"trHeight"
                            | b"cnfStyle"
                            | b"gridBefore"
                            | b"gridAfter"
                            | b"wBefore"
                            | b"wAfter"
                            | b"tblCellSpacing"
                            | b"cantSplit"
                            | b"tblHeader"
                            | b"hidden"
                    )
                )
            {
                report.budget += 1;
                return Ok(());
            }
        }
        match node.dump_row(cells, columns, state.skip, &mut report.budget) {
            Err(_) => report.rows += 1,
            Ok((props, omitted)) => {
                report.rows += usize::from(omitted);
                if !props.is_empty() {
                    Self::set(out, &format!("{path}/tr[{index}]"), props, true);
                }
            },
        }
        Ok(())
    }
}

// The ordinary paragraph view lists runs, not pictures. Inspect only the
// cached visible blocks, without resolving image relationships or media.
pub(super) fn skipped_pictures(blocks: &litchi_docx::Blocks) -> bool {
    use quick_xml::events::Event;
    blocks.iter().any(|block| {
        let xml = block.xml_bytes();
        if memchr::memmem::find(xml, b"blip").is_none()
            && memchr::memmem::find(xml, b"imagedata").is_none()
        {
            return false;
        }
        let mut reader = quick_xml::Reader::from_reader(xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(tag) | Event::Empty(tag))
                    if matches!(tag.local_name().as_ref(), b"blip" | b"imagedata") =>
                {
                    return true;
                },
                Ok(Event::Eof) | Err(_) => return false,
                _ => {},
            }
        }
    })
}
