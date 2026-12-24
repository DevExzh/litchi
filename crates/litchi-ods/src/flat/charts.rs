//! Keep an embedded chart's document, metadata and local table out of the
//! host sheet projection. The envelope reader still validates every event.
use super::{FamilyResult, FlatNamespace, Result, Workbook, invalid, office_attribute};
use crate::{
    advanced::sheet_features::charts::{self, Frame},
    charts::codec,
};
use quick_xml::{NsReader, events::BytesStart};
use std::{borrow::Cow, ops::Range};

#[derive(Debug)]
pub(super) struct Inline {
    pub(super) sheet: usize,
    pub(super) document: Range<usize>,
    pub(super) body: Range<usize>,
}

fn project<'a>(source: &'a str, charts: &[Inline], keep_root: bool) -> Cow<'a, str> {
    if charts.is_empty() {
        return Cow::Borrowed(source);
    }
    let mut xml = String::new();
    let mut from = 0;
    for chart in charts {
        let part = if keep_root {
            &chart.body
        } else {
            &chart.document
        };
        xml.push_str(&source[from..part.start]);
        from = part.end;
    }
    xml.push_str(&source[from..]);
    Cow::Owned(xml)
}

pub(super) fn host(source: &std::sync::Arc<str>, charts: &[Inline]) -> std::sync::Arc<str> {
    if charts.is_empty() {
        return source.clone();
    }
    std::sync::Arc::from(project(source, charts, false).as_ref())
}

impl Workbook {
    fn charts(&self, sheet: usize) -> &[Inline] {
        let all = &self.state.charts;
        &all[all.partition_point(|c| c.sheet < sheet)..all.partition_point(|c| c.sheet <= sheet)]
    }

    /// Spreadsheet XML without the bodies of inline chart subdocuments.
    /// Use this for package projection and restore the bodies after editing.
    #[must_use]
    pub fn projection_xml(&self) -> Cow<'_, str> {
        project(&self.state.source, &self.state.charts, true)
    }

    /// Restore inline chart bodies after editing a worksheet projection.
    ///
    /// # Errors
    /// Returns an error if the projected edit changed the chart inventory.
    pub fn restore_charts(&self, bytes: Vec<u8>) -> FamilyResult<Vec<u8>> {
        if self.state.charts.is_empty() {
            return Ok(bytes);
        }
        let mut index = Index::default();
        super::validate_flat_xml(
            std::str::from_utf8(&bytes)
                .map_err(|_| invalid("invalid flat spreadsheet encoding"))?,
            &mut index,
        )?;
        let changed = || {
            litchi_core::Error::Unsupported("the worksheet edit changed inline chart frames".into())
        };
        if index.charts.len() != self.state.charts.len() {
            return Err(changed().into());
        }
        let mut out = Vec::new();
        let mut from = 0;
        for (old, new) in self.state.charts.iter().zip(index.charts) {
            if old.sheet != new.sheet
                || !new.body.is_empty()
                || self.as_bytes()[old.document.start..old.body.start]
                    != bytes[new.document.start..new.body.start]
            {
                return Err(changed().into());
            }
            out.extend_from_slice(&bytes[from..new.body.start]);
            out.extend_from_slice(&self.as_bytes()[old.body.clone()]);
            from = new.body.end;
        }
        out.extend_from_slice(&bytes[from..]);
        if out.len() > self.state.limits.output_bytes {
            return Err(self.state.limits.output_exceeded(out.len()).into());
        }
        Ok(out)
    }

    /// Number of embedded charts on a zero-based sheet.
    #[must_use]
    pub fn chart_count(&self, sheet: usize) -> usize {
        self.charts(sheet).len()
    }

    /// Read a chart as standalone content XML.
    ///
    /// # Errors
    /// Returns an error for a missing chart or invalid chart root.
    pub fn chart_content(&self, sheet: usize, index: usize) -> FamilyResult<String> {
        let c = self
            .charts(sheet)
            .get(index)
            .ok_or_else(|| invalid("missing inline chart"))?;
        Ok(codec::inline_content(
            &self.state.source[c.document.clone()],
        )?)
    }

    /// Append chart frames to a sheet, preserving the surrounding flat XML.
    ///
    /// # Errors
    /// Returns an error if the sheet is missing or the chart is invalid.
    pub fn append_charts(&self, sheet: &str, frames: &[Frame]) -> FamilyResult<Vec<u8>> {
        for frame in frames {
            litchi_odf_common::chart::read(&frame.xml, self.options().xml_limits_value())?;
        }
        let edit = charts::append(&self.state.source, sheet, frames, &[])?;
        Ok(self.splice(edit)?)
    }

    /// Replace the chart content or remove the frame if no content is supplied.
    ///
    /// # Errors
    /// Returns an error for an invalid index or an unsafe frame edit.
    pub fn edit_chart(
        &self,
        sheet: usize,
        index: usize,
        content: Option<&str>,
    ) -> FamilyResult<Vec<u8>> {
        let c = self
            .charts(sheet)
            .get(index)
            .ok_or_else(|| invalid("missing inline chart"))?;
        let edit = if let Some(xml) = content {
            litchi_odf_common::chart::read(xml, self.options().xml_limits_value())?;
            (c.document.clone(), codec::content_inline(xml)?.into_bytes())
        } else {
            let host = self
                .sheets()
                .get(sheet)
                .ok_or_else(|| invalid("missing chart sheet"))?;
            charts::remove(&self.state.source, &host.name, None, index)?.0
        };
        Ok(self.splice(edit)?)
    }

    fn splice(&self, (range, markup): (Range<usize>, Vec<u8>)) -> Result<Vec<u8>> {
        let src = self.as_bytes();
        let size = (src.len() - range.len()).saturating_add(markup.len());
        if size > self.state.limits.output_bytes {
            return Err(self.state.limits.output_exceeded(size));
        }
        let mut out = Vec::with_capacity(size);
        out.extend_from_slice(&src[..range.start]);
        out.extend(markup);
        out.extend_from_slice(&src[range.end..]);
        Ok(out)
    }
}

#[derive(Default)]
pub(super) struct Index {
    pub(super) charts: Vec<Inline>,
    sheets: usize,
    object: Option<usize>,
    open: Option<(usize, usize, usize)>,
}

impl Index {
    pub(super) fn start(
        &mut self,
        reader: &NsReader<&[u8]>,
        ns: FlatNamespace,
        tag: &BytesStart<'_>,
        depth: usize,
        start: usize,
    ) -> Result<bool> {
        if self.open.is_some() {
            return Ok(true);
        }
        match (ns, tag.local_name().as_ref()) {
            (FlatNamespace::Table, b"table") if depth == 3 => self.sheets += 1,
            (FlatNamespace::Draw, b"object") => self.object = Some(depth + 1),
            (FlatNamespace::Office, b"document")
                if self.object == Some(depth)
                    && self.sheets > 0
                    && office_attribute(reader, tag, b"mimetype")?
                        .is_some_and(|m| crate::worksheet::codec::objects::is_chart(&m)) =>
            {
                self.open = Some((depth, start, reader.buffer_position() as usize));
            },
            _ => {},
        }
        Ok(false)
    }

    pub(super) fn empty(&mut self, ns: FlatNamespace, tag: &BytesStart<'_>, depth: usize) {
        if depth == 3 && ns == FlatNamespace::Table && tag.local_name().as_ref() == b"table" {
            self.sheets += 1;
        }
    }

    pub(super) fn end(&mut self, depth: usize, start: usize, end: usize) {
        if let Some((at, begin, content)) = self.open
            && at == depth
        {
            self.charts.push(Inline {
                sheet: self.sheets - 1,
                document: begin..end,
                body: content..start,
            });
            self.open = None;
        }
        if self.object == Some(depth + 1) {
            self.object = None;
        }
    }
}
