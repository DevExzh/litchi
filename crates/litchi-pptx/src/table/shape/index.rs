//! Frame-local spans shared by table navigation and value reads.

use std::ops::Range;
use std::sync::Arc;

use quick_xml::events::Event;
use quick_xml::name::NamespaceResolver;

use super::{Cell, MAX_ROWS, NamespaceContext, Namespaced, Row, Span, Table, invalid, limit, scan};
use crate::shape::owned::Handle;
use crate::table::GridNode;
use crate::{Error, Result};

/// Row and cell positions in one retained graphic frame. Only the spans
/// and inherited namespaces are shared. Text and properties remain lazy.
#[derive(Debug)]
pub struct TableIndex {
    frame: Handle,
    grid: Arc<Vec<u32>>,
    spans: Spans,
    properties: std::sync::OnceLock<Option<super::Properties>>,
    anchors: std::sync::OnceLock<Option<Vec<u32>>>,
}

#[derive(Debug, Default)]
pub(super) struct Spans {
    table: Range<u32>,
    rows: Vec<(Range<u32>, Range<u32>)>,
    cells: Vec<(Range<u32>, u32)>,
    scope: NamespaceResolver,
    // Each link holds the offset of a declaring start tag below the table
    // and the link to its nearest declaring ancestor. Zero selects the table scope.
    declarations: Vec<(u32, u32)>,
}

impl TableIndex {
    /// Locate the first table and index its contents in the same frame scan.
    ///
    /// # Errors
    /// Returns the errors of [`Handle::table`].
    pub fn read(frame: &Handle) -> Result<Self> {
        let builder = Builder::read(frame.view().xml()?, frame.table_scope()?)?;
        Ok(Self {
            frame: frame.clone(),
            grid: Arc::new(builder.grid),
            spans: builder.spans,
            properties: std::sync::OnceLock::new(),
            anchors: std::sync::OnceLock::new(),
        })
    }

    fn inherited_scope(&self) -> NamespaceResolver {
        // The index retained the scope inside tbl for cell reads. The table
        // reader pushes the table's own declarations when it sees that tag.
        let mut scope = self.spans.scope.clone();
        scope.pop();
        scope
    }

    /// The indexed table element, excluding its surrounding frame.
    #[doc(hidden)]
    pub fn xml(&self) -> Result<&[u8]> {
        Span::from(&self.spans.table).get(self.frame.view().xml()?)
    }

    /// Read the frame with the shape tree's cached namespace bindings.
    #[doc(hidden)]
    pub fn frame_reader(&self) -> Result<quick_xml::NsReader<&[u8]>> {
        let mut reader = quick_xml::NsReader::from_reader(self.frame.view().xml()?);
        *reader.resolver_mut() = self.frame.table_scope()?;
        Ok(reader)
    }

    /// Read the table properties with the frame's inherited namespaces.
    #[doc(hidden)]
    pub fn properties(&self) -> Result<Option<&super::Properties>> {
        if let Some(props) = self.properties.get() {
            return Ok(props.as_ref());
        }
        let props = super::parse_properties(self.xml()?, Some(self.inherited_scope()))?;
        Ok(self.properties.get_or_init(|| props).as_ref())
    }

    /// Project the layout from the indexed table without scanning the slide again.
    #[doc(hidden)]
    pub fn display_layout(&self) -> Result<crate::table::Layout> {
        crate::table::layout::read(self.xml()?, Some(self.inherited_scope()), true)
    }

    /// Direct child counts for path navigation, as in [`super::Table::row_cell_counts`].
    ///
    /// # Errors
    /// Reports a row limit when navigation sees too many direct rows.
    pub fn grid(&self) -> Result<Arc<Vec<u32>>> {
        if self.grid.len() > MAX_ROWS {
            return Err(limit(
                crate::CodecLimitKind::TableRows,
                MAX_ROWS + 1,
                MAX_ROWS,
            ));
        }
        Ok(Arc::clone(&self.grid))
    }

    /// Number of rows in the descendant projection, as in [`super::Table::rows`].
    ///
    /// # Errors
    /// Reports a row limit if the table contains too many rows.
    pub fn row_count(&self) -> Result<usize> {
        self.spans.row_count()
    }

    /// Number of descendant cells in a zero-based row, or zero for an absent row.
    ///
    /// # Errors
    /// Returns the errors of [`Self::row_count`].
    pub fn cell_count(&self, row: usize) -> Result<usize> {
        self.row_count()?;
        Ok(self.spans.rows.get(row).map_or(0, |(_, cells)| cells.len()))
    }

    /// Height of a zero-based row in EMUs.
    ///
    /// # Errors
    /// Reports excessive rows or a malformed row height.
    pub fn row_height(&self, row: usize) -> Result<Option<i64>> {
        self.row_count()?;
        let Some((span, _)) = self.spans.rows.get(row) else {
            return Ok(None);
        };
        Row {
            xml: self.frame.view().xml()?,
            span: span.into(),
            context: None,
        }
        .height()
    }

    /// The visible cell of a covered position. Validate the physical
    /// rectangles only on the first edit of a continuation in this frame.
    #[doc(hidden)]
    pub fn format_anchor(&self, row: usize, column: usize) -> Result<Option<(usize, usize)>> {
        use crate::table::{Merge, unknown_merge};
        let Some(cell) = self.cell(row, column)? else {
            return Ok(None);
        };
        let xml = cell.xml()?;
        if xml.starts_with(b"<a:tc>") || memchr::memmem::find(xml, b"Merge").is_none() {
            return Ok(None);
        }
        let read = |xml: &[u8], spans| {
            let mut reader = quick_xml::Reader::from_reader(xml);
            let (Event::Start(tag) | Event::Empty(tag)) = reader.read_event()? else {
                return Err(unknown_merge());
            };
            Merge::for_cell(&tag, spans)
        };
        let current = read(xml, false)?;
        if !current.h_merge && !current.v_merge {
            return Ok(None);
        }
        let width = self.cell_count(0)?;
        let anchors = self
            .anchors
            .get_or_init(|| {
                let rows = self.spans.row_count().ok()?;
                if width == 0
                    || rows.checked_mul(width)? != self.spans.cells.len()
                    || self.grid.len() != rows
                    || self.grid.iter().any(|&n| n as usize != width)
                    || self
                        .spans
                        .rows
                        .iter()
                        .any(|(_, cells)| cells.len() != width)
                {
                    return None;
                }
                let mut result = vec![0; self.spans.cells.len()];
                Merge::visit_rectangles(
                    rows,
                    width,
                    &|r, c| read(self.cell(r, c).ok()??.xml().ok()?, true).ok(),
                    &mut |r, c, merge| {
                        let anchor = u32::try_from(r * width + c).ok()?;
                        for y in r..r + merge.row_span as usize {
                            let at = y * width + c;
                            result[at..at + merge.grid_span as usize].fill(anchor);
                        }
                        Some(())
                    },
                )?;
                Some(result)
            })
            .as_ref()
            .ok_or_else(unknown_merge)?;
        let index = anchors[row * width + column] as usize;
        Ok(Some((index / width, index % width)))
    }

    /// A borrowed cell at zero-based descendant row and column positions.
    ///
    /// # Errors
    /// Returns the errors of [`Self::row_count`].
    pub fn cell(&self, row: usize, column: usize) -> Result<Option<Cell<'_>>> {
        self.row_count()?;
        let Some((_, cells)) = self.spans.rows.get(row) else {
            return Ok(None);
        };
        // The frame node limit also bounds the number of cells in any row.
        let Some(i) = cells.clone().nth(column) else {
            return Ok(None);
        };
        Ok(Some(self.spans.cell(self.frame.view().xml()?, i)))
    }
}

impl Spans {
    fn row_count(&self) -> Result<usize> {
        if self.rows.len() > MAX_ROWS {
            return Err(limit(
                crate::CodecLimitKind::TableRows,
                self.rows.len(),
                MAX_ROWS,
            ));
        }
        Ok(self.rows.len())
    }

    fn cell<'a>(&'a self, xml: &'a [u8], i: u32) -> Cell<'a> {
        let (span, scope) = &self.cells[i as usize];
        Cell {
            xml,
            span: span.into(),
            context: Some(CellScope::Indexed(self, *scope)),
        }
    }

    // Each parent link consumes a level of the validated XML depth budget.
    fn inherit(&self, xml: &[u8], link: u32, scope: &mut NamespaceResolver) -> Result<()> {
        if link != 0 {
            let (start, parent) = self.declarations[link as usize - 1];
            self.inherit(xml, parent, scope)?;
            let mut reader = quick_xml::Reader::from_reader(&xml[start as usize..]);
            if let Event::Start(tag) = reader.read_event()? {
                scope
                    .push(&tag)
                    .map_err(|_| invalid("table XML namespace scope is invalid"))?;
            }
        }
        Ok(())
    }
}

impl From<&Range<u32>> for Span {
    fn from(span: &Range<u32>) -> Self {
        Self {
            start: span.start as usize,
            end: span.end as usize,
        }
    }
}

#[derive(Debug, Clone, Copy)]
pub(super) enum CellScope<'a> {
    Owner(NamespaceContext<'a>),
    Indexed(&'a Spans, u32),
}

impl CellScope<'_> {
    pub(super) fn resolver(self, xml: &[u8]) -> Result<NamespaceResolver> {
        match self {
            Self::Owner(context) => context.resolver(),
            Self::Indexed(index, link) => {
                let mut scope = index.scope.clone();
                index.inherit(xml, link, &mut scope)?;
                Ok(scope)
            },
        }
    }
}

struct Open {
    kind: GridNode,
    start: u32,
    first_cell: u32,
    parent_scope: u32,
}

#[derive(Default)]
pub(super) struct Builder {
    stack: Vec<Open>,
    spans: Spans,
    grid: Vec<u32>,
    link: u32,
    done: bool,
}

impl Table<'_> {
    // Batch address planning and signed text capture need the descendant
    // projection even when declarations vary from row to row.
    pub(super) fn visit_rows(
        self,
        visit: &mut dyn FnMut(&mut dyn Iterator<Item = Cell<'_>>) -> Result<()>,
    ) -> Result<()> {
        let Some(context) = self.context else {
            for row in self.rows()? {
                visit(&mut row.cells()?.into_iter())?;
            }
            return Ok(());
        };
        let xml = self.xml()?;
        let spans = Builder::read(xml, context.resolver()?)?.spans;
        spans.row_count()?;
        for (_, cells) in &spans.rows {
            visit(&mut cells.clone().map(|i| spans.cell(xml, i)))?;
        }
        Ok(())
    }
}

impl Builder {
    fn read(xml: &[u8], scope: NamespaceResolver) -> Result<Self> {
        let mut builder = Self::default();
        let tables = scan::scan_with_scope(xml, b"tbl", Some(scope), false, Some(&mut builder))?;
        if tables.is_empty() {
            return Err(Error::PartNotFound("DrawingML table not found".into()));
        }
        Ok(builder)
    }

    // The frame byte and event limits bound all offsets and counts below u32::MAX.
    pub(super) fn event(
        &mut self,
        event: &Event<'_>,
        namespace: Namespaced,
        resolver: &NamespaceResolver,
        start: usize,
        end: usize,
    ) {
        use GridNode::{Cell, Other, Row, Table};
        if self.done {
            return;
        }
        if let Event::Start(tag) | Event::Empty(tag) = event {
            let kind = match (namespace, tag.local_name().as_ref()) {
                (Namespaced::DrawingMl, b"tbl") => Table,
                (Namespaced::DrawingMl, b"tr") => Row,
                (Namespaced::DrawingMl, b"tc") => Cell,
                _ => Other,
            };
            if kind == Table {
                // The public selector takes the first closing table, including
                // when a nested table appears in extension content.
                self.stack.clear();
                self.spans.rows.clear();
                self.spans.cells.clear();
                self.grid.clear();
                self.spans.declarations.clear();
                self.link = 0;
                self.spans.scope = resolver.clone();
            } else if self.stack.is_empty() {
                return;
            }
            // Paths count direct children. Public row and cell values include
            // descendants in closing order, even inside extension markup.
            if kind == Row && self.stack.len() == 1 {
                self.grid.push(0);
            } else if kind == Cell && self.stack.len() == 2 && self.stack[1].kind == Row {
                if let Some(count) = self.grid.last_mut() {
                    *count += 1;
                }
            }
            self.stack.push(Open {
                kind,
                start: start as u32,
                first_cell: self.spans.cells.len() as u32,
                parent_scope: self.link,
            });
            if matches!(event, Event::Start(_)) {
                if kind != Table && memchr::memmem::find(tag.attributes_raw(), b"xmlns").is_some() {
                    self.spans.declarations.push((start as u32, self.link));
                    self.link = self.spans.declarations.len() as u32;
                }
                return;
            }
        } else if !matches!(event, Event::End(_)) {
            return;
        }
        if let Some(open) = self.stack.pop() {
            self.link = open.parent_scope;
            let span = open.start..end as u32;
            match open.kind {
                Table => {
                    self.spans.table = span;
                    self.done = true;
                },
                Row => self
                    .spans
                    .rows
                    .push((span, open.first_cell..self.spans.cells.len() as u32)),
                Cell => self.spans.cells.push((span, self.link)),
                _ => {},
            }
        }
    }
}

#[cfg(test)]
thread_local! {
    pub(super) static SCANS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::shape::{Limits, owned::Scene};

    fn frame(rows: &str) -> Handle {
        let xml = format!(
            r#"<p:spTree xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:graphicFrame xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                <p:nvGraphicFramePr><p:cNvPr id="5" name="Grid"/></p:nvGraphicFramePr>
                <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                  <a:tbl>{rows}</a:tbl>
                </a:graphicData></a:graphic>
              </p:graphicFrame>
            </p:spTree>"#
        );
        Scene::read(xml.into_bytes(), Limits::DEFAULT)
            .unwrap()
            .shape("Grid")
            .unwrap()
            .unwrap()
    }

    #[test]
    fn sibling_tables_share_the_tree_scope_but_not_frame_declarations() -> Result<()> {
        let handle = frame(r#"<d:tr h="42"><a:tc/></d:tr>"#);
        let xml = std::str::from_utf8(handle.view().xml()?).unwrap();
        let frames = (0..24)
            .map(|i| {
                xml.replace(r#"id="5""#, &format!(r#"id="{}""#, i + 2))
                    .replace("xmlns:a", &format!("xmlns:t{i}"))
                    .replace("<a:", &format!("<t{i}:"))
                    .replace("</a:", &format!("</t{i}:"))
            })
            .collect::<String>();
        let xml = format!(
            r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
            <p:cSld><p:spTree xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/main">{frames}</p:spTree></p:cSld></p:sld>"#
        );
        let scene = Scene::read(xml.into_bytes(), Limits::DEFAULT)?;
        SCANS.set(0);
        for handle in scene.roots() {
            let index = TableIndex::read(&handle)?;
            assert_eq!(index.grid()?.as_slice(), [1]);
        }
        assert_eq!(
            SCANS.get(),
            25,
            "one inherited scope plus one scan per table"
        );
        Ok(())
    }

    #[test]
    fn reading_all_cells_scans_the_frame_and_its_inherited_scope_once() -> Result<()> {
        let cell = r#"<a:tc><a:txBody><a:p><a:r><a:t>word</a:t></a:r></a:p></a:txBody><a:tcPr vert="vert"/></a:tc>"#;
        let row = format!(
            r#"<d:tr h="42" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{}</d:tr>"#,
            cell.repeat(6)
        );
        let handle = frame(&row.repeat(40));
        SCANS.set(0);
        let index = TableIndex::read(&handle)?;
        assert_eq!(index.grid()?.as_slice(), [6; 40]);
        for row in 0..index.row_count()? {
            assert_eq!(index.row_height(row)?, Some(42));
            for column in 0..index.cell_count(row)? {
                let cell = index.cell(row, column)?.unwrap();
                assert_eq!(cell.text()?, "word");
                assert!(cell.properties()?.direction.is_some());
                assert_eq!(cell.display_text_body()?.unwrap().body.text(), "word");
                assert_eq!(cell.text_body()?.unwrap().text(), "word");
            }
        }
        assert_eq!(SCANS.get(), 2, "one owner scope and one frame scan");
        SCANS.set(0);
        let text = handle.cell_text_index()?;
        assert_eq!(text.paragraph_count(39, 5), Some(1));
        assert!(SCANS.get() <= 6, "batch indexing rescanned the owner");
        SCANS.set(0);
        assert_eq!(handle.table()?.cell_contents()?.len(), 40);
        assert_eq!(
            SCANS.get(),
            4,
            "one scan and scope each for frame and table"
        );
        Ok(())
    }

    #[test]
    fn direct_grid_and_descendant_values_keep_distinct_positions_and_scopes() -> Result<()> {
        let handle = frame(
            r#"
          <a:tr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
            <a:extLst xmlns:a="urn:foreign"><a:tc/><d:tc><a:t>hidden</a:t><d:t>shown</d:t></d:tc></a:extLst>
            <a:tc xmlns:d="urn:foreign"><a:t>tail</a:t><d:t>hidden</d:t></a:tc>
          </a:tr>
          <a:extLst><d:tr><d:tc/></d:tr></a:extLst>
          <d:tr/><a:tr><a:tc/></a:tr>"#,
        );
        let table = handle.table()?;
        let index = TableIndex::read(&handle)?;
        assert_eq!(index.grid()?.as_slice(), [1, 0, 1]);
        assert_eq!(index.row_count()?, 4);
        for (r, row) in table.rows()?.into_iter().enumerate() {
            assert_eq!(index.cell_count(r)?, row.cell_count());
            for (c, cell) in row.cells()?.into_iter().enumerate() {
                let read = index.cell(r, c)?.unwrap();
                assert_eq!(read.xml()?, cell.xml()?);
                assert_eq!(read.text()?, cell.text()?);
            }
        }
        assert!(index.cell(0, usize::MAX)?.is_none());
        Ok(())
    }
}
