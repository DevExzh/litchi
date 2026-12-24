//! Replay direct Word table formatting after each row has its final cell count.
use super::{BatchItem, Code, Error, Node, Out, Props, Result};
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
                "table, row or cell edit",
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

#[derive(Clone, Copy)]
enum Extra {
    Item,
    Cell,
    Table,
}

impl Extra {
    fn includes(self, key: &str) -> bool {
        match self {
            Self::Item => true,
            Self::Cell => matches!(key, "width" | "cnfStyle" | "vmerge" | "hmerge"),
            Self::Table => matches!(key, "colWidths" | "tblLook" | "direction"),
        }
    }
}

#[derive(Default)]
pub(super) struct Tables {
    extra: Vec<(usize, usize, Extra)>,
    counted: usize,
    text: usize,
    cells: usize,
    remaining_xml: Option<usize>,
    omitted: Vec<Omitted>,
    rows: bool,
    merges: bool,
    skip: bool,
}

impl Tables {
    pub(super) fn finish(out: &mut Out) {
        let mut tables = std::mem::take(&mut out.docx_tables);
        if !tables.extra.is_empty() && tables.exceeds(&out.items, 0, 0) {
            let mut extra = tables.extra.iter().copied().peekable();
            let mut index = 0;
            out.items.retain_mut(|item| {
                let drop = extra.next_if(|(i, ..)| *i == index);
                index += 1;
                let Some((_, table, what)) = drop else {
                    return true;
                };
                tables.omitted[table].budget += 1;
                if matches!(what, Extra::Item) {
                    return false;
                }
                if let Some(props) = item.props.as_mut() {
                    *props = std::mem::take(props)
                        .into_iter()
                        .filter(|(k, _)| !what.includes(k.as_str()))
                        .collect();
                }
                true
            });
        }
        for entry in tables.omitted {
            entry.report(out);
        }
    }

    // Every additional cell edit keeps two complete XML snapshots. Reserve
    // room for generated paragraphs, table markup and XML escaping. If the
    // edit budget is tight, keep all of the original content operations.
    fn exceeds(&mut self, items: &[BatchItem<'_>], pending: usize, xml: usize) -> bool {
        // Count text only once, even with many small tables. Use the source
        // XML to reserve space for text not yet emitted by the table walk.
        for item in &items[self.counted..] {
            if let Some(props) = &item.props {
                for (_, v) in props.iter() {
                    if let Some(t) = v.as_text() {
                        self.text = self.text.saturating_add(t.len());
                    }
                }
            }
        }
        self.counted = items.len();
        let limits = crate::transaction::SemanticLimits::default();
        let count = items.len().saturating_add(pending);
        let bytes = 8192usize
            .saturating_add(self.cells.saturating_mul(128))
            .saturating_add(count.saturating_mul(256))
            .saturating_add(self.text.saturating_mul(6))
            .saturating_add(xml);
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
        let cells = rows.saturating_mul(cols);
        state.cells = state.cells.saturating_add(cells);
        // Reserve the add, one content edit per cell and a formatting edit
        // per row. For a sequence of small tables, also estimate remaining
        // edits from the indexed XML (about 96 bytes per populated cell).
        let remaining = *state
            .remaining_xml
            .get_or_insert_with(|| table.dump_table_bytes());
        let pending = 1usize
            .saturating_add(cells)
            .saturating_add(rows)
            .max(remaining / 96);
        state.skip = state.skip || state.exceeds(&out.items, pending, remaining);
        state.rows = false;
        state.merges = false;
        if let Some(block) = table.block()? {
            let xml = block.xml_bytes();
            state.remaining_xml = Some(remaining.saturating_sub(xml.len()));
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
        // New values on the table add enlarge every retained snapshot even
        // if the dump needs no separate row or cell formatting commands.
        let widths = Self::widths(table, cols)?;
        if widths.iter().any(|&n| n != (9360 / cols).max(1) as u32)
            || add.iter().any(|(k, _)| Extra::Table.includes(k.as_str()))
        {
            state
                .extra
                .push((out.items.len(), state.omitted.len() - 1, Extra::Table));
        }
        if !widths.is_empty() {
            let mut value = String::new();
            for n in &widths {
                if !value.is_empty() {
                    value.push(',');
                }
                let _ = write!(value, "{n}");
            }
            add.push(Key::wire("colWidths"), value);
        }
        Ok(widths)
    }

    fn widths(table: &crate::format::docx::Node<'_>, cols: usize) -> Result<Vec<u32>> {
        let grid = table.dump_grid()?;
        if grid.len() != cols {
            return Ok(Vec::new());
        }
        let mut widths = Vec::with_capacity(cols);
        for w in grid {
            let Some(n @ 1..) = w else {
                return Ok(Vec::new());
            };
            widths.push(n);
        }
        Ok(widths)
    }

    fn set(out: &mut Out, path: &str, props: Props<'static>, row: bool) {
        if props.is_empty() {
            return;
        }
        if row || props.iter().any(|(k, _)| Extra::Cell.includes(k.as_str())) {
            let standalone = row || props.iter().all(|(k, _)| Extra::Cell.includes(k.as_str()));
            out.docx_tables.extra.push((
                out.items.len(),
                out.docx_tables.omitted.len() - 1,
                if standalone { Extra::Item } else { Extra::Cell },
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

#[test]
fn table_dump_budget_precedes_merge_validation_and_item_collection() {
    use litchi_core::FileFormat;

    // These adjacent sizes straddle the preflight cost of two populated
    // columns. Inspect the walk before finish can discard any items.
    for (rows, skip) in [(185, false), (186, true)] {
        let table =
            crate::NewNode::wire("table").prop(Key::wire("data"), vec!["a,b"; rows].join(";"));
        let file = crate::create(FileFormat::Docx)
            .unwrap()
            .add("/body", table)
            .unwrap()
            .file
            .set(
                "/body/tbl[1]/tr[1]/tc[1]",
                Props::from_wire([("vmerge", "restart")]),
            )
            .unwrap();
        let mut out = Out::new(FileFormat::Docx);
        out.items.push(super::meta());
        super::document(&mut out, &file.root().unwrap(), FileFormat::Docx).unwrap();
        assert_eq!(out.docx_tables.skip, skip, "{rows} rows");
        assert_eq!(out.docx_tables.merges, !skip);
        assert_eq!(out.docx_tables.extra.len(), usize::from(!skip));
        assert_eq!(out.items.len(), 2 + 2 * rows + usize::from(!skip));
    }
}
