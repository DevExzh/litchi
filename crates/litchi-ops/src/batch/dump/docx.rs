//! Replay direct Word table formatting after each row has its final cell count.
use super::{Code, Error, Node, Out, Props, Result};
use crate::Key;
use litchi_docx::properties::{HeightRule, Twips, Width};

#[derive(Default)]
pub(super) struct Tables {
    extra: Vec<usize>,
    cells: usize,
    pub(super) merges: bool,
}

impl Tables {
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
        let bytes = 8192 + tables.cells * 128 + count * 256 + text.saturating_mul(6);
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
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                "dump skipped DOCX row and cell formatting to fit the replay history limit",
            ));
        }
    }

    pub(super) fn grid(
        out: &mut Out,
        table: &crate::format::docx::Node<'_>,
        rows: usize,
        cols: usize,
        add: &mut Props<'static>,
    ) -> Result<Vec<u32>> {
        out.docx_tables.cells += rows * cols;
        out.docx_tables.merges = false;
        if let Some(block) = table.block()? {
            let bytes = block.xml_bytes();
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
        let Some(table) = table.table()? else {
            return Ok(Vec::new());
        };
        let Some(grid) = table.properties()?.grid.filter(|g| g.len() == cols) else {
            return Ok(Vec::new());
        };
        let Some(widths) = grid
            .iter()
            .map(|w| u32::try_from((*w)?.0).ok().filter(|n| *n > 0))
            .collect::<Option<Vec<_>>>()
        else {
            return Ok(Vec::new());
        };
        add.push(
            Key::wire("colWidths"),
            widths
                .iter()
                .map(u32::to_string)
                .collect::<Vec<_>>()
                .join(","),
        );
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
        let Some(row) = node.as_row()? else {
            return Ok(());
        };
        let Ok(row) = row.properties() else {
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                format!("dump skipped unreadable row properties at {path}"),
            ));
            return Ok(());
        };
        let mut props = Props::new();
        if let Some(style) = row.conditional_style {
            props.push(Key::wire("cnfStyle"), format!("{:012b}", style.mask()));
        }
        if let Some(h) = row.height {
            let key = match h.rule {
                Some(HeightRule::Exact) => "height.exact",
                Some(HeightRule::AtLeast) => "height.atLeast",
                _ => "height",
            };
            props.push(Key::wire(key), format!("{}dxa", h.value.0));
        }
        for (key, flag) in [
            ("cantSplit", row.cant_split),
            ("header", row.header),
            ("hidden", row.hidden),
        ] {
            if flag == Some(true) {
                props.push(Key::wire(key), true);
            }
        }
        if let Some(Width::Twips(Twips(n @ 0..))) = row.cell_spacing {
            props.push(Key::wire("cellSpacing"), n);
        }
        if cells as u64
            + u64::from(row.grid_before.unwrap_or(0))
            + u64::from(row.grid_after.unwrap_or(0))
            == columns as u64
        {
            for (key, n) in [
                ("gridBefore", row.grid_before),
                ("gridAfter", row.grid_after),
            ] {
                if let Some(n) = n {
                    props.push(Key::wire(key), n.to_string());
                }
            }
        } else if row.grid_before.is_some() || row.grid_after.is_some() {
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                format!("dump skipped grid offsets that do not fit the replayed row at {path}"),
            ));
        }
        for (key, w) in [("wBefore", row.width_before), ("wAfter", row.width_after)] {
            if let Some(w) = w {
                let value = crate::format::docx::replay_width(w);
                if let Some(value) = value {
                    props.push(Key::wire(key), value);
                }
            }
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
