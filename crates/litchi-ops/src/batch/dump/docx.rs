//! Replay direct Word table formatting after each row has its final cell count.
use super::{Code, Error, Node, Out, Result};
use crate::Key;
use crate::format::docx::Node as WordNode;
use crate::format::docx::stories::{Losses, Selection, Stories};
use std::fmt::Write as _;

mod breaks;
mod frames;
mod history;
pub(super) use history::{metadata_near, tail_near};
mod lists;
mod shading;
pub(super) use breaks::Breaks;
pub(super) use frames::Frames;
pub(super) use lists::Lists;

#[derive(Default)]
struct Table {
    block: usize,
    add: usize,
    columns: usize,
    grid: bool,
    changes_grid: bool,
    has_rows: bool,
    row_edits: usize,
    cell_edits: usize,
    shared: usize,
    markers: usize,
    index: usize,
    bad_rows: usize,
    bad_merges: usize,
    budget: usize,
    bad_cells: usize,
    first_bad: String,
}

impl Table {
    fn report(&self, out: &mut Out) {
        let index = self.index;
        let mut skipped = |n: usize, unit: &str, what: &str| {
            if n != 0 {
                let s = if n == 1 { "" } else { "s" };
                warn(
                    out,
                    format!("dump skipped {n} {unit}{s} {what} at /body/tbl[{index}]"),
                );
            }
        };
        skipped(
            self.bad_rows,
            "row",
            "with unsupported or unreadable formatting",
        );
        skipped(
            self.bad_merges,
            "cell",
            "with merge markers outside a rectangular grid",
        );
        skipped(
            self.budget,
            "table, row or cell edit",
            "to fit the replay history limit",
        );
        if self.bad_cells != 0 {
            warn(
                out,
                format!(
                    "dump skipped unreadable formatting in {} cells starting at {}",
                    self.bad_cells, self.first_bad
                ),
            );
        }
    }
}

// Warnings are rare: keep their construction out of the callers.
#[inline(never)]
fn warn(out: &mut Out, message: String) {
    out.warnings
        .push(Error::new(Code::UnsupportedProperty, message));
}

/// Complete a dump whose content is known: table formatting and pictures.
pub(super) fn finish(
    out: &mut Out,
    body: &litchi_docx::Blocks,
    docx: &crate::format::docx::Docx,
) -> Result<()> {
    if out.docx_frames.read.omitted {
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                "dump skipped unrecognized DOCX paragraph frame settings",
            )
            .with_property_wire("framePr"),
        );
    }
    let shading = std::mem::take(&mut out.docx_tables.shading);
    Tables::finish(out, body)?;
    // Last of the content: the formatting of tables goes first when both
    // do not fit.
    Breaks::finish(out, body);
    match if out.docx_stories.as_ref().is_some_and(|s| s.headers) {
        Ok(None)
    } else {
        docx.dump_watermark()
    } {
        Ok(None) => {},
        Ok(Some((props, others)))
            if out.items.len() < crate::transaction::SemanticLimits::default().max_operations() =>
        {
            // Every text watermark has a colour; it is absent when the stored
            // name is not one litchi knows.
            let has = |key: &'static str| props.get(Key::wire(key)).is_some();
            if has("text") && !has("color") {
                warn(
                    out,
                    "dump skipped the color of the DOCX watermark, which litchi does not know"
                        .to_owned(),
                );
            }
            if others {
                warn(
                    out,
                    "dump kept only the first of the different DOCX watermarks".to_owned(),
                );
            }
            out.add("/body", crate::ElementKind::Watermark, props);
        },
        _ => warn(
            out,
            "dump skipped a DOCX watermark that cannot be replayed".to_owned(),
        ),
    }
    // Ignore symbols in deleted or moved text.
    if has_element(out, body, &[b"sym"], &[b"del", b"moveFrom"]) {
        warn(
            out,
            "dump writes characters of symbol fonts without their font".into(),
        );
    }
    // Display blocks already receive their own skipped-element warning.
    if has_element(out, body, &[b"oMath"], &[b"oMathPara", b"del", b"moveFrom"]) {
        compact_paragraphs(out);
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "dump skipped inline math in the DOCX body",
        ));
    }
    Lists::finish(out, docx)?;
    shading.emit(out);
    Ok(())
}

// A plain first run can share its paragraph add without moving any
// subsequent addresses. Reserve the final import and document settings.
fn compact_paragraphs(out: &mut Out) {
    let stories = out
        .docx_stories
        .as_ref()
        .map_or(0, |stories| stories.operations());
    if out.items.len() + stories > crate::transaction::SemanticLimits::default().max_operations() {
        // A table containing a chart can still have its own add command.
        // Update its pending layout index while compacting the prefix.
        let mut entries = out.docx_tables.entries.iter_mut().peekable();
        let (mut index, mut removed) = (0, 0);
        out.items.dedup_by(|run, paragraph| {
            index += 1;
            if let Some(table) = entries.next_if(|t| t.add == index) {
                table.add -= removed;
            }
            if paragraph.kind.as_deref() == Some("paragraph")
                && paragraph.parent.as_deref() == Some("/body")
                && paragraph.props.is_none()
                && run.kind.as_deref() == Some("run")
                && run.props.as_ref().is_some_and(|p| {
                    p.len() == 1
                        && p.get(Key::wire("text"))
                            .and_then(|v| v.as_text())
                            .is_some_and(|t| !t.is_empty() && !t.contains(['\r', '\n']))
                })
            {
                paragraph.props = run.props.take();
                removed += 1;
                true
            } else {
                false
            }
        });
    }
}

#[derive(Default)]
pub(super) struct Tables {
    cells: usize,
    entries: Vec<Table>,
    shading: shading::Shading,
    shading_displaced: bool,
}

impl Tables {
    fn finish(out: &mut Out, body: &litchi_docx::Blocks) -> Result<()> {
        let tables = std::mem::take(&mut out.docx_tables);
        if tables.entries.is_empty() {
            return Ok(());
        }
        // Only the completed document knows how many commands its content
        // needs, including every run in a cell and paragraphs after a table.
        let limits = crate::transaction::SemanticLimits::default();
        let mut text: usize = out
            .items
            .iter()
            .filter_map(|i| i.props.as_ref())
            .flat_map(|p| p.iter())
            .filter_map(|(_, v)| v.as_text())
            .map(str::len)
            .sum();
        let mut moved = 0;
        for mut entry in tables.entries {
            let pending = entry.cell_edits + entry.row_edits;
            let count = (out.items.len() - moved).saturating_add(pending - entry.shared);
            // Reserve column widths and bounded row and cell scalars before
            // formatting them. Each edit can keep two full XML snapshots.
            let projected = text
                .saturating_add(pending.saturating_mul(48))
                .saturating_add(entry.columns.saturating_mul(11));
            let bytes = 8192usize
                .saturating_add(tables.cells.saturating_mul(128))
                .saturating_add(count.saturating_mul(256))
                .saturating_add(projected.saturating_mul(6));
            if count > limits.max_operations() || bytes > limits.max_snapshot_bytes() / count / 2 {
                let Some(props) = out.items[entry.add].props.as_mut() else {
                    continue;
                };
                let before = props.len();
                *props = std::mem::take(props)
                    .into_iter()
                    .filter(|(k, _)| !matches!(k.as_str(), "tblLook" | "direction"))
                    .collect();
                entry.budget = pending + usize::from(props.len() != before || entry.changes_grid);
            } else if pending != 0 || entry.grid {
                text = projected;
                let start = out.items.len();
                let mut shared = Vec::with_capacity(entry.shared);
                entry.emit(out, body, &mut shared)?;
                // One command sets the layout and the extra properties of a
                // cell. It takes the later place: a merge can only continue
                // after the commands of the cells before it. Both walks visit
                // the cells in document order.
                let (before, extras) = out.items.split_at_mut(start);
                let mut layouts = before[entry.add..].iter_mut();
                for index in shared {
                    let item = &mut extras[index - start];
                    if let Some(layout) = layouts
                        .find(|i| i.path == item.path)
                        .and_then(|i| i.props.take())
                        && let Some(props) = &mut item.props
                    {
                        props.extend(layout);
                        moved += 1;
                    }
                }
            }
            entry.report(out);
        }
        if moved != 0 {
            out.items
                .retain(|i| i.command != "set" || i.props.is_some());
        }
        Ok(())
    }

    pub(super) fn grid(
        out: &mut Out,
        table: &WordNode<'_>,
        index: usize,
        rows: usize,
        cols: usize,
    ) -> Result<Vec<u32>> {
        let Some(block) = table.block()? else {
            return Ok(Vec::new());
        };
        let position = block.position();
        let has_rows = memchr::memmem::find(block.xml_bytes(), b"trPr").is_some();
        let widths = Self::widths(block, cols)?;
        let state = &mut out.docx_tables;
        state.cells = state.cells.saturating_add(rows.saturating_mul(cols));
        state.entries.push(Table {
            index,
            block: position.get(),
            add: out.items.len(),
            columns: cols,
            grid: !widths.is_empty(),
            changes_grid: widths.iter().any(|&n| n != (9360 / cols).max(1) as u32),
            has_rows,
            ..Default::default()
        });
        Ok(widths)
    }

    fn widths(block: litchi_docx::IndexedBlock, cols: usize) -> Result<Vec<u32>> {
        let grid = WordNode::dump_grid(block)?;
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

    pub(super) fn cell(out: &mut Out, cell: &WordNode<'_>, path: &str, width: u32) -> Result<()> {
        let Some(report) = out.docx_tables.entries.last_mut() else {
            return Ok(());
        };
        let before = report.cell_edits;
        let mut shading = None;
        match cell.dump_cell_layout(
            width,
            &mut report.cell_edits,
            &mut report.markers,
            &mut shading,
        ) {
            Ok(Some(props)) => {
                if let Some(value) = shading {
                    out.docx_tables.shading.note(report.index, path, value);
                }
                report.shared += usize::from(!props.is_empty() && report.cell_edits != before);
                out.set(path, props);
            },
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

    pub(super) fn row(out: &mut Out, node: &Node<'_>) -> Result<()> {
        let Some(report) = out.docx_tables.entries.last_mut() else {
            return Ok(());
        };
        if report.has_rows
            && let Some(node) = node.as_docx()
            && let Some(row) = node.as_row()?
        {
            // In a conventional row the common names share the row prefix
            // and the first property is direct. Other properties and
            // spellings, including namespace changes, go through the typed
            // reader.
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
                    Some(b"trHeight" | b"cnfStyle" | b"cantSplit" | b"tblHeader")
                )
            {
                report.row_edits += 1;
            } else {
                match row.properties() {
                    Ok(p) => report.row_edits += usize::from(p != Default::default()),
                    Err(_) => report.row_edits += 1,
                }
            }
        }
        Ok(())
    }
}

impl Table {
    fn emit(
        &mut self,
        out: &mut Out,
        body: &litchi_docx::Blocks,
        shared: &mut Vec<usize>,
    ) -> Result<()> {
        let Some(block) = body.get(litchi_core::Position::new(self.block)) else {
            return Ok(());
        };
        let table = block.table();
        let mut widths = Vec::new();
        if self.grid {
            widths = Tables::widths(block, self.columns)?;
            let mut value = String::new();
            for n in &widths {
                if !value.is_empty() {
                    value.push(',');
                }
                let _ = write!(value, "{n}");
            }
            if let Some(props) = out.items[self.add].props.as_mut() {
                props.push(Key::wire("colWidths"), value);
            }
        }
        if self.cell_edits + self.row_edits == 0 {
            return Ok(());
        }
        let Some(table) = table else { return Ok(()) };
        let width = |c: usize| {
            widths
                .get(c)
                .copied()
                .unwrap_or_else(|| (9360 / self.columns).max(1) as u32)
        };
        let emit_cell = |out: &mut Out,
                         shared: &mut Vec<usize>,
                         r: usize,
                         c: usize,
                         p: &litchi_docx::properties::Cell,
                         merges: bool| {
            let props = WordNode::dump_cell_extras(p, width(c), merges);
            if !props.is_empty() {
                let path = format!("/body/tbl[{}]/tr[{}]/tc[{}]", self.index, r + 1, c + 1);
                if self.shared != 0 && WordNode::has_dumped_layout(p) {
                    shared.push(out.items.len());
                }
                out.set(&path, props);
            }
        };
        let emit_row = |out: &mut Out,
                        skipped: &mut usize,
                        r: usize,
                        p: &litchi_docx::properties::Row,
                        fits: bool| {
            let (props, omitted) = WordNode::dump_row(p, fits);
            *skipped += usize::from(omitted);
            if !props.is_empty() {
                out.set(&format!("/body/tbl[{}]/tr[{}]", self.index, r + 1), props);
            }
        };
        if self.markers != 0 {
            // Validation already needs the direct properties of every cell.
            // Avoid parsing them a second time on regular tables.
            let start = out.items.len();
            let old_rows = self.bad_rows;
            if table
                .visit_regular_cells(&mut |r, c, row, cell| {
                    emit_cell(out, shared, r, c, cell, true);
                    if self.row_edits != 0 && c + 1 == self.columns {
                        emit_row(out, &mut self.bad_rows, r, row, true);
                    }
                })
                .unwrap_or(false)
            {
                return Ok(());
            }
            out.items.truncate(start);
            shared.clear();
            self.bad_rows = old_rows;
            self.bad_merges = self.markers;
        }
        for (r, row) in table.rows()?.iter().enumerate() {
            if self.cell_edits != 0 {
                for (c, cell) in row.cells()?.iter().enumerate() {
                    if let Ok(p) = cell.properties()
                        && p.invalid_properties().next().is_none()
                    {
                        emit_cell(out, shared, r, c, &p, false);
                    }
                }
            }
            if self.row_edits != 0 {
                let Ok(p) = row.properties() else {
                    self.bad_rows += 1;
                    continue;
                };
                let fits = p.grid_before.is_none() && p.grid_after.is_none()
                    || row.cell_count()? as u64
                        + u64::from(p.grid_before.unwrap_or(0))
                        + u64::from(p.grid_after.unwrap_or(0))
                        == self.columns as u64;
                emit_row(out, &mut self.bad_rows, r, &p, fits);
            }
        }
        Ok(())
    }
}

// Whether the cached visible blocks have one of the elements, apart from what
// is inside an `except` element and from blocks that travel unchanged.
fn has_element(out: &Out, blocks: &litchi_docx::Blocks, names: &[&[u8]], except: &[&[u8]]) -> bool {
    use quick_xml::events::Event;
    let stories = out.docx_stories.as_deref();
    blocks.iter().any(|block| {
        if stories.is_some_and(|stories| stories.holds(block.position().get())) {
            return false;
        }
        let xml = block.xml_bytes();
        if names
            .iter()
            .all(|name| memchr::memmem::find(xml, name).is_none())
        {
            return false;
        }
        let mut reader = quick_xml::Reader::from_reader(xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(tag) | Event::Empty(tag))
                    if names.contains(&tag.local_name().as_ref()) =>
                {
                    return true;
                },
                Ok(Event::Start(tag)) if except.contains(&tag.local_name().as_ref()) => {
                    if reader.read_to_end(tag.name()).is_err() {
                        return false;
                    }
                },
                Ok(Event::Eof) | Err(_) => return false,
                _ => {},
            }
        }
    })
}

#[test]
fn table_dump_budgets_all_content_before_collecting_formatting() {
    use crate::tests::{content_type, minimal_ooxml};
    use litchi_core::FileFormat;

    let row = r#"<w:tr><w:trPr><w:trHeight w:val="400" w:hRule="exact"/><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc></w:tr>"#;
    // The first two sizes straddle the budget. The same small table
    // fits on its own and exceeds the limit with the following text.
    for (rows, paragraphs, fits) in [
        (131, 0, true),
        (132, 0, false),
        (170, 0, false),
        (60, 0, true),
        (60, 300, false),
    ] {
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>{}</w:tbl><w:p/>{}</w:body></w:document>"#,
            row.repeat(rows),
            "<w:p><w:r><w:t>after</w:t></w:r></w:p>".repeat(paragraphs)
        );
        let file = crate::open_bytes(minimal_ooxml(
            "word/document.xml",
            content_type::DOCX,
            xml.as_bytes(),
            None,
        ))
        .unwrap();
        let mut out = Out::new(FileFormat::Docx);
        out.items.push(super::meta());
        super::document(&mut out, &file.root().unwrap(), FileFormat::Docx).unwrap();
        let crate::File::Docx(doc) = &file else {
            panic!("expected DOCX")
        };
        let base = out.items.len();
        let entry = &out.docx_tables.entries[0];
        assert_eq!(
            (entry.row_edits, entry.cell_edits, entry.markers),
            (rows, rows, rows)
        );
        assert!(
            out.items[entry.add]
                .props
                .as_ref()
                .unwrap()
                .get(Key::wire("colWidths"))
                .is_none()
        );
        assert!(
            !out.items
                .iter()
                .any(|i| i.path.as_deref().is_some_and(|p| p.contains("/tr[")))
        );
        Tables::finish(&mut out, doc.cached_body().unwrap()).unwrap();
        assert_eq!(
            out.items.len() - base,
            if fits { 2 * rows } else { 0 },
            "{rows} rows and {paragraphs} following paragraphs"
        );
        assert_eq!(
            out.warnings
                .iter()
                .filter(|w| w.message().contains("history limit"))
                .count(),
            usize::from(!fits)
        );
    }
}

#[test]
fn table_dump_keeps_merges_on_existing_cell_edits() {
    use crate::tests::{content_type, minimal_ooxml};
    let cell = r#"<w:tc><w:tcPr><w:vAlign w:val="center"/></w:tcPr><w:p><w:r><w:t>text</w:t></w:r></w:p></w:tc>"#;
    let merged = cell.replace("<w:vAlign", r#"<w:vMerge w:val="restart"/><w:vAlign"#);
    let row = format!("<w:tr><w:trPr><w:tblHeader/></w:trPr>{merged}{cell}</w:tr>");
    let xml = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>{}</w:tbl></w:body></w:document>"#,
        row.repeat(100)
    );
    let file = crate::open_bytes(minimal_ooxml(
        "word/document.xml",
        content_type::DOCX,
        xml.as_bytes(),
        None,
    ))
    .unwrap();
    let dump = file.dump().unwrap();
    let count = dump
        .items()
        .iter()
        .filter_map(|i| i.props.as_ref())
        .filter(|p| p.get(Key::wire("vmerge")).is_some() && p.get(Key::wire("valign")).is_some())
        .count();
    assert_eq!(count, 100);
}

pub(super) fn document(
    out: &mut Out,
    doc: &crate::format::docx::Docx,
    root: &Node<'_>,
    blocks: Option<usize>,
) -> Result<()> {
    let selection = match blocks {
        None => Selection::None,
        Some(0) => Selection::Anchors,
        Some(_) => Selection::All,
    };
    let format = out.format;
    let mut styled = doc.dump_layout()?;
    if !styled {
        prepare(out, doc, selection)?;
        styled = out.docx_stories.as_ref().is_some_and(|s| s.related_table());
    }
    if styled && selection == Selection::All && packed(out, doc, root, Selection::Styled)? {
        return Ok(());
    }
    if styled && out.docx_stories.is_none() {
        prepare(out, doc, selection)?;
    }
    super::document(out, root, format)?;
    // If even the required cell commands cannot fit, try all tables in
    // the same checked import. Rebuild positions with the ordinary walk.
    if selection == Selection::All
        && !out.docx_tables.entries.is_empty()
        // A mixed import would otherwise drop its extra blocks before
        // retrying the anchors, adding even more cell commands.
        && (out.docx_stories.as_ref().is_some_and(|s| s.selection == Selection::All)
            && !history::packed_fits(out)
            || history::tables_exceed(&out.items))
    {
        // Each list reference closes a best-effort append group. When
        // tables alone do not suffice, keep those paragraphs with them.
        if !packed(out, doc, root, Selection::Tables)?
            && out.items.iter().any(|i| {
                i.props
                    .as_ref()
                    .is_some_and(|p| p.get(Key::wire("numId")).is_some())
            })
        {
            packed(out, doc, root, Selection::Report)?;
        }
    }
    if styled && !out.docx_stories.as_ref().is_some_and(|s| s.has_styles()) {
        let tables = doc
            .cached_body()
            .is_some_and(|b| b.count(litchi_docx::BlockKind::Table) != 0)
            || out.docx_stories.as_ref().is_some_and(|s| s.related_table());
        let message = if tables {
            "dump could not import DOCX table style borders, shading, cell margins, conditional formatting and default typography together"
        } else {
            "dump skipped the DOCX default typography"
        };
        warn(out, message.into());
    }
    Ok(())
}

fn packed(
    out: &mut Out,
    doc: &crate::format::docx::Docx,
    root: &Node<'_>,
    selection: Selection,
) -> Result<bool> {
    let mut packed = Out::new(out.format);
    packed.items.push(super::meta());
    prepare(&mut packed, doc, selection)?;
    if packed.docx_stories.is_some() {
        super::document(&mut packed, root, out.format)?;
        compact_paragraphs(&mut packed);
        if history::packed_fits(&packed) && crate::batch::execute::permits_stories(&packed.items) {
            *out = packed;
            return Ok(true);
        }
    }
    Ok(false)
}

fn prepare(out: &mut Out, doc: &crate::format::docx::Docx, mut selection: Selection) -> Result<()> {
    let mut losses = loop {
        let mut losses = Losses::default();
        match Stories::read(
            doc,
            &mut |n| out.docx_lists.place(n),
            &mut losses,
            selection,
        ) {
            Ok(stories) => {
                out.docx_stories = stories;
                break losses;
            },
            Err(error) if error.code() == Code::IoError => return Err(error),
            Err(_) => out.docx_lists = Lists::default(),
        }
        selection = match selection {
            Selection::All if losses.additional => Selection::Anchors,
            Selection::All | Selection::Anchors if losses.independent => Selection::Independent,
            _ => break losses,
        };
    };
    let mut omitted = Vec::new();
    losses.report(doc, out.docx_stories.as_deref(), &mut |message| {
        omitted.push(message)
    });
    for message in omitted {
        warn(out, message);
    }
    out.docx_notes = losses.notes();
    out.embedded.unseen = losses.charts;
    Ok(())
}

/// A retry rebuilds the ordinary commands at their new positions. Keep the
/// original anchors when only the additional blocks failed to fit.
pub(super) fn publish(out: &mut Out) -> Option<bool> {
    let Some(mut stories) = out.docx_stories.take() else {
        Frames::finish(out, out.items.len(), 0);
        return None;
    };
    let selection = stories.selection;
    // A larger import can leave less room for the ordinary cell edits.
    // Rebuild with their original budget and positions before any trial.
    if selection != Selection::Anchors && out.docx_tables.shading_displaced {
        return Some(selection == Selection::All);
    }
    let limits = crate::transaction::SemanticLimits::default();
    let operations = stories.operations();
    let ordinary = out.items.len();
    let bytes = stories.bytes();
    out.set("/", std::mem::take(&mut stories.settings));
    out.items.push(stories.item());
    // Independent blocks may follow commands for content whose parts
    // could not be imported. Check the batch grammar before testing size.
    if selection == Selection::Independent
        && !crate::batch::execute::permits_stories(&out.items[..ordinary])
    {
        return Some(false);
    }
    // Rebuilding without the original anchors would only increase the
    // number of items if the ordinary commands alone pass the limit.
    let fits = (selection == Selection::Anchors && ordinary > limits.max_operations())
        || (ordinary + operations <= limits.max_operations()
            && history::fits(out, ordinary, bytes, selection));
    if fits {
        Frames::finish(out, ordinary, bytes);
        None
    } else {
        Some(selection == Selection::All)
    }
}

const TOKEN: usize = 4 * 1024 * 1024;

/// Whether a run needs a character-by-character size check.
fn check_run_size(text: &str) -> bool {
    if text.len() <= TOKEN / 6 || text.len() > TOKEN {
        return text.len() > TOKEN;
    }
    // Count the five ASCII escapes in bulk. Only a run that really
    // needs splitting requires individual Unicode boundaries.
    let bytes = text.as_bytes();
    let count = |value| memchr::memchr_iter(value, bytes).count();
    let quotes = count(b'"') + count(b'\'');
    let markup = if memchr::memchr3(b'&', b'<', b'>', bytes).is_some() {
        4 * count(b'&') + 3 * (count(b'<') + count(b'>'))
    } else {
        0
    };
    bytes.len() + 5 * quotes + markup > TOKEN
}

/// XML publication limits a token to 4 MiB. Split a long run on character
/// boundaries, allowing for expansion of the escaped text in each token.
pub(super) fn split_run(
    out: &mut Out,
    path: &str,
    text: &str,
    add: &crate::Props<'static>,
    rest: &crate::Props<'static>,
    runs: &mut usize,
) -> bool {
    if !check_run_size(text) {
        return false;
    }
    let mut start = 0;
    let mut bytes = 0;
    for (at, c) in text.char_indices() {
        let n = match c {
            '&' => 5,
            '<' | '>' => 4,
            '"' | '\'' => 6,
            _ => c.len_utf8(),
        };
        if bytes + n > TOKEN {
            let mut props = add.clone();
            props.push(Key::wire("text"), super::break_lines(&text[start..at]));
            out.add(path, crate::ElementKind::Run, props);
            *runs += 1;
            out.set(&format!("{path}/r[{runs}]"), rest.clone());
            bytes = 0;
            start = at;
        }
        bytes += n;
    }
    if start == 0 {
        return false;
    }
    let mut props = add.clone();
    props.push(Key::wire("text"), super::break_lines(&text[start..]));
    out.add(path, crate::ElementKind::Run, props);
    *runs += 1;
    out.set(&format!("{path}/r[{runs}]"), rest.clone());
    true
}

#[test]
fn long_quoted_runs_need_no_character_walk_until_the_xml_token_is_full() {
    let mut text = "x".repeat(TOKEN - 6);
    text.push('\'');
    assert!(!check_run_size(&text));
    text.push('x');
    assert!(check_run_size(&text));
    let prose = "Jane's little box of \"paper\" books is in a lovely quiet nook. ".repeat(50_000);
    assert!(!check_run_size(&prose));
    for (c, bytes) in [('&', 5), ('<', 4), ('>', 4), ('"', 6), ('\'', 6)] {
        let mut run = c.to_string().repeat(TOKEN / bytes);
        assert!(!check_run_size(&run));
        run.push(c);
        assert!(check_run_size(&run));
    }
}

/// Budget the default after content selection. The story import must stay last.
pub(super) fn locale(
    out: &mut Out,
    doc: &crate::format::docx::Docx,
    stories: Option<usize>,
) -> Result<()> {
    if stories.is_some()
        && out
            .items
            .last()
            .and_then(|i| i.props.as_ref())
            .is_some_and(|p| p.get(Key::wire("styles")).is_some())
    {
        return Ok(());
    }
    let locale = match doc.dump_locale() {
        Ok(None) => return Ok(()),
        Ok(Some(locale)) => locale,
        Err(e) if e.code() == Code::IoError => return Err(e),
        Err(_) => {
            warn(
                out,
                "dump skipped unreadable DOCX default language".to_owned(),
            );
            return Ok(());
        },
    };
    let count = out.items.len();
    if crate::format::docx::metadata::valid_locale(&locale)
        && count < crate::transaction::SemanticLimits::default().max_operations()
    {
        out.set("/", crate::Props::new().with(Key::wire("locale"), locale));
        let index = count - usize::from(stories.is_some());
        out.items.swap(index, count);
        let bytes = stories.unwrap_or(0).saturating_add(64 * 1024);
        if history::fits_with_optional(out, index, bytes, Selection::Independent, index) {
            return Ok(());
        }
        // A trial removes the optional command itself. A size estimate
        // can also rule it out before any trial runs.
        if out.items.len() > count {
            out.items.remove(index);
        }
    }
    warn(out, "dump skipped the DOCX default language".to_owned());
    Ok(())
}
