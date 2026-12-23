//! Replay direct Word table formatting after each row has its final cell count.
use super::{Code, Error, Node, Out, Props, Result};
use crate::Key;
use std::fmt::Write as _;

#[derive(Default)]
pub(super) struct Tables {
    extra: Vec<usize>,
    cells: usize,
    pub(super) merges: bool,
    pub(super) rows: bool,
    pub(super) omit_regions: bool,
    warned_budget: bool,
}

impl Tables {
    fn warn_budget(out: &mut Out) {
        if !out.docx_tables.warned_budget {
            out.docx_tables.warned_budget = true;
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                "dump skipped DOCX row and cell formatting to fit the replay history limit",
            ));
        }
    }

    // Every additional cell edit keeps two complete XML snapshots. Reserve
    // room for generated paragraphs, table markup and XML escaping. If the
    // edit budget is tight, keep all of the original content operations.
    pub(super) fn finish(out: &mut Out) {
        let tables = &out.docx_tables;
        if tables.extra.is_empty() {
            return;
        }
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
            .saturating_add(tables.cells.saturating_mul(128))
            .saturating_add(count.saturating_mul(256))
            .saturating_add(text.saturating_mul(6));
        if count > limits.max_operations() || bytes > limits.max_snapshot_bytes() / count / 2 {
            let mut extra = tables.extra.iter().copied().peekable();
            let mut index = 0;
            out.items.retain(|_| {
                let keep = extra.next_if_eq(&index).is_none();
                index += 1;
                keep
            });
            for item in &mut out.items {
                if item.path.as_deref().is_some_and(|p| {
                    p.ends_with(']') && p.rsplit('/').next().is_some_and(|s| s.starts_with("tc["))
                }) && let Some(props) = item.props.as_mut()
                {
                    *props = std::mem::take(props)
                        .into_iter()
                        .filter(|(k, _)| {
                            !matches!(k.as_str(), "vmerge" | "hmerge" | "cnfStyle" | "width")
                        })
                        .collect();
                }
            }
            Self::warn_budget(out);
        }
    }

    pub(super) fn grid(
        out: &mut Out,
        table: &crate::format::docx::Node<'_>,
        rows: usize,
        cols: usize,
        add: &mut Props<'static>,
    ) -> Result<Vec<u32>> {
        out.docx_tables.cells = out
            .docx_tables
            .cells
            .saturating_add(rows.saturating_mul(cols));
        out.docx_tables.merges = false;
        out.docx_tables.rows = false;
        out.docx_tables.omit_regions = false;
        if let Some(block) = table.block()? {
            let bytes = block.xml_bytes();
            // Count tags before allocating per-row and per-cell commands that
            // would exceed the snapshot budget. Paired tags count twice.
            let capacity = crate::transaction::SemanticLimits::default().max_snapshot_bytes()
                / 128
                / rows
                / cols;
            let marks = memchr::memmem::find_iter(bytes, b"trPr").count();
            out.docx_tables.rows = marks > 0 && marks <= capacity;
            out.docx_tables.omit_regions = rows.saturating_mul(cols) > capacity / 2
                && memchr::memmem::find_iter(bytes, b"cnfStyle")
                    .nth(capacity)
                    .is_some();
            if marks > capacity || out.docx_tables.omit_regions {
                Self::warn_budget(out);
            }
            if memchr::memmem::find(bytes, b"vMerge").is_some()
                || memchr::memmem::find(bytes, b"hMerge").is_some()
            {
                out.docx_tables.merges = table
                    .table()?
                    .is_some_and(|t| t.has_regular_merges().unwrap_or(false));
                if !out.docx_tables.merges {
                    out.warnings.push(Error::new(
                        Code::UnsupportedProperty,
                        "dump skipped merge markers outside a rectangular grid",
                    ));
                }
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

    pub(super) fn set(out: &mut Out, path: &str, props: Props<'static>) {
        if !props.is_empty() {
            out.docx_tables.extra.push(out.items.len());
            out.set(path, props);
        }
    }

    pub(super) fn row(
        out: &mut Out,
        node: &Node<'_>,
        path: &str,
        cells: usize,
        columns: usize,
    ) -> Result<()> {
        let Some(node) = node.as_docx() else {
            return Ok(());
        };
        let Ok((props, omitted)) = node.dump_row(cells, columns) else {
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                format!("dump skipped unreadable row properties at {path}"),
            ));
            return Ok(());
        };
        if omitted {
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                format!("dump skipped unsupported row dimensions at {path}"),
            ));
        }
        Self::set(out, path, props);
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
