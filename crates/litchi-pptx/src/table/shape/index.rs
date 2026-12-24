//! Frame-local spans shared by table navigation and value reads.

use std::ops::Range;
use std::sync::Arc;

use quick_xml::events::Event;
use quick_xml::name::NamespaceResolver;

use super::{Cell, MAX_ROWS, NamespaceContext, Namespaced, Row, Span, invalid, limit, scan};
use crate::shape::owned::{Handle, raw};
use crate::table::GridNode;
use crate::{Error, Result};

/// Row and cell positions in one retained graphic frame. Only the spans
/// and inherited namespaces are shared. Text and properties remain lazy.
#[derive(Debug)]
pub struct TableIndex {
    frame: Handle,
    rows: Vec<(Range<u32>, Range<u32>)>,
    cells: Vec<(Range<u32>, u32)>,
    grid: Arc<Vec<u32>>,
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
        let scene = frame.scene();
        let owner = raw::xml(&scene);
        let offset = frame.view().span()?.start() as usize;
        let scope = NamespaceContext { owner, offset }.resolver()?;
        let mut builder = Builder::default();
        let spans = scan::scan_with_scope(
            frame.view().xml()?,
            b"tbl",
            Some(scope),
            false,
            Some(&mut builder),
        )?;
        if spans.is_empty() {
            return Err(Error::PartNotFound("DrawingML table not found".into()));
        }
        Ok(Self {
            frame: frame.clone(),
            rows: builder.rows,
            cells: builder.cells,
            grid: Arc::new(builder.grid),
            scope: builder.scope,
            declarations: builder.declarations,
        })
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
        if self.rows.len() > MAX_ROWS {
            return Err(limit(
                crate::CodecLimitKind::TableRows,
                self.rows.len(),
                MAX_ROWS,
            ));
        }
        Ok(self.rows.len())
    }

    /// Number of descendant cells in a zero-based row, or zero for an absent row.
    ///
    /// # Errors
    /// Returns the errors of [`Self::row_count`].
    pub fn cell_count(&self, row: usize) -> Result<usize> {
        self.row_count()?;
        Ok(self.rows.get(row).map_or(0, |(_, cells)| cells.len()))
    }

    /// Height of a zero-based row in EMUs.
    ///
    /// # Errors
    /// Reports excessive rows or a malformed row height.
    pub fn row_height(&self, row: usize) -> Result<Option<i64>> {
        self.row_count()?;
        let Some((span, _)) = self.rows.get(row) else {
            return Ok(None);
        };
        Row {
            xml: self.frame.view().xml()?,
            span: span.into(),
            context: None,
        }
        .height()
    }

    /// A borrowed cell at zero-based descendant row and column positions.
    ///
    /// # Errors
    /// Returns the errors of [`Self::row_count`].
    pub fn cell(&self, row: usize, column: usize) -> Result<Option<Cell<'_>>> {
        self.row_count()?;
        let Some((_, cells)) = self.rows.get(row) else {
            return Ok(None);
        };
        // The frame node limit also bounds the number of cells in any row.
        let Some(i) = cells.clone().nth(column) else {
            return Ok(None);
        };
        let (span, scope) = &self.cells[i as usize];
        Ok(Some(Cell {
            xml: self.frame.view().xml()?,
            span: span.into(),
            context: Some(CellScope::Indexed(self, *scope)),
        }))
    }

    // Each parent link consumes a level of the validated XML depth budget.
    fn inherit(&self, link: u32, scope: &mut NamespaceResolver) -> Result<()> {
        if link != 0 {
            let (start, parent) = self.declarations[link as usize - 1];
            self.inherit(parent, scope)?;
            let mut reader =
                quick_xml::Reader::from_reader(&self.frame.view().xml()?[start as usize..]);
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
    Indexed(&'a TableIndex, u32),
}

impl CellScope<'_> {
    pub(super) fn resolver(self) -> Result<NamespaceResolver> {
        match self {
            Self::Owner(context) => context.resolver(),
            Self::Indexed(index, link) => {
                let mut scope = index.scope.clone();
                index.inherit(link, &mut scope)?;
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
    rows: Vec<(Range<u32>, Range<u32>)>,
    cells: Vec<(Range<u32>, u32)>,
    grid: Vec<u32>,
    scope: NamespaceResolver,
    declarations: Vec<(u32, u32)>,
    link: u32,
    done: bool,
}

impl Builder {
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
                self.rows.clear();
                self.cells.clear();
                self.grid.clear();
                self.declarations.clear();
                self.link = 0;
                self.scope = resolver.clone();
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
                first_cell: self.cells.len() as u32,
                parent_scope: self.link,
            });
            if matches!(event, Event::Start(_)) {
                if kind != Table && memchr::memmem::find(tag.attributes_raw(), b"xmlns").is_some() {
                    self.declarations.push((start as u32, self.link));
                    self.link = self.declarations.len() as u32;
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
                Table => self.done = true,
                Row => self
                    .rows
                    .push((span, open.first_cell..self.cells.len() as u32)),
                Cell => self.cells.push((span, self.link)),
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
