//! Keep an embedded chart's document, metadata and local table out of the
//! host sheet projection. The envelope reader still validates every event.
use super::{FamilyResult, FlatNamespace, Result, Workbook, invalid, office_attribute};
use crate::{
    advanced::sheet_features::charts::{self, Frame},
    charts::codec,
    model::protection::optional_attribute_resolved,
};
use litchi_core::xml::escape_xml;
use litchi_odf_common::namespace as ns;
use quick_xml::{NsReader, events::BytesStart, name::PrefixDeclaration};
use std::{borrow::Cow, ops::Range, sync::Arc};

/// A document inside a drawing object. Only charts are offered for edits.
#[derive(Debug)]
pub(super) struct Inline {
    sheet: usize,
    chart: bool,
    document: Range<usize>,
    body: Range<usize>,
    /// Namespace declarations the document takes from its host.
    scope: Arc<str>,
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

pub(super) fn host(source: &Arc<str>, charts: &[Inline]) -> Arc<str> {
    if charts.is_empty() {
        return source.clone();
    }
    Arc::from(project(source, charts, false).as_ref())
}

impl Workbook {
    fn charts(&self, sheet: usize) -> impl Iterator<Item = &Inline> {
        let all = &self.state.charts;
        all[all.partition_point(|c| c.sheet < sheet)..all.partition_point(|c| c.sheet <= sheet)]
            .iter()
            .filter(|c| c.chart)
    }

    fn chart(&self, sheet: usize, index: usize) -> FamilyResult<&Inline> {
        Ok(self
            .charts(sheet)
            .nth(index)
            .ok_or_else(|| invalid("missing inline chart"))?)
    }

    /// Spreadsheet XML without the bodies of inline chart subdocuments.
    /// Use this for package projection and restore the bodies after editing.
    ///
    /// An edit of the projection sees no reference that a chart holds. Before
    /// a sheet goes, give [`Self::charts_beside`] to the edit. An edit that
    /// moves rows or columns, or renames a sheet, has to do the same.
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
        // Sheets keep their names, or their places if one was renamed.
        let names: Vec<_> = self.sheets().iter().map(|s| s.name.as_str()).collect();
        let mut place = vec![None; names.len()];
        for (at, name) in index.names.iter().enumerate() {
            let old = names.iter().position(|n| n == name).unwrap_or(at);
            if let Some(slot) = place.get_mut(old) {
                *slot = Some(at);
            }
        }
        // The charts of a removed sheet go with it.
        let kept = self.state.charts.iter().filter_map(|old| {
            let sheet = place.get(old.sheet).copied().flatten()?;
            Some((sheet, old))
        });
        if kept.clone().count() != index.charts.len() {
            return Err(changed().into());
        }
        let mut out = Vec::new();
        let mut from = 0;
        for ((sheet, old), new) in kept.zip(index.charts) {
            if sheet != new.sheet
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
        self.charts(sheet).count()
    }

    /// Read a chart as standalone content XML.
    ///
    /// # Errors
    /// Returns an error for a missing chart or invalid chart root.
    pub fn chart_content(&self, sheet: usize, index: usize) -> FamilyResult<String> {
        Ok(self.content(self.chart(sheet, index)?)?)
    }

    fn content(&self, chart: &Inline) -> Result<String> {
        let mut xml = codec::inline_content(&self.state.source[chart.document.clone()])?;
        let at = xml
            .find(|c: char| c.is_whitespace() || c == '>')
            .ok_or_else(|| invalid("missing inline chart root"))?;
        xml.insert_str(at, &chart.scope);
        Ok(xml)
    }

    /// The charts on all other sheets, each with a description of its place.
    ///
    /// # Errors
    /// Returns an error for an invalid chart root.
    pub fn charts_beside(&self, sheet: &str) -> FamilyResult<Vec<(String, String)>> {
        let mut found = Vec::new();
        for (position, other) in self.sheets().iter().enumerate() {
            if other.name == sheet {
                continue;
            }
            for (index, chart) in self.charts(position).enumerate() {
                let place = format!("chart {} on '{}'", index + 1, other.name);
                found.push((place, self.content(chart)?));
            }
        }
        Ok(found)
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
        let c = self.chart(sheet, index)?;
        let edit = if let Some(xml) = content {
            litchi_odf_common::chart::read(xml, self.options().xml_limits_value())?;
            // The host still declares the inherited prefixes.
            let xml = codec::content_inline(xml)?.replacen(&*c.scope, "", 1);
            (c.document.clone(), xml.into_bytes())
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
        let host = host(&self.state.source, &self.state.charts);
        crate::protection::admit_flat(&host, &self.options().xml_limits_value())?;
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
    names: Vec<String>,
    object: Option<usize>,
    open: Option<Open>,
}

/// The nested document being read.
struct Open {
    depth: usize,
    start: usize,
    content: usize,
    chart: bool,
    scope: String,
}

/// The declarations in force at `tag` that it does not make itself.
fn inherited(reader: &NsReader<&[u8]>, tag: &BytesStart<'_>) -> String {
    let mut scope = String::new();
    for (prefix, uri) in reader.resolver().bindings() {
        let name = match prefix {
            PrefixDeclaration::Default => "xmlns".to_owned(),
            PrefixDeclaration::Named(prefix) => {
                format!("xmlns:{}", String::from_utf8_lossy(prefix.as_ref()))
            },
        };
        let own = tag
            .attributes()
            .with_checks(false)
            .flatten()
            .any(|a| a.key.as_ref() == name.as_bytes());
        if !own && !uri.as_ref().is_empty() {
            let uri = String::from_utf8_lossy(uri.as_ref());
            scope.push_str(&format!(r#" {name}="{}""#, escape_xml(&uri)));
        }
    }
    scope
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
            (FlatNamespace::Table, b"table") if depth == 3 => self.sheet(reader, tag)?,
            (FlatNamespace::Draw, b"object") => self.object = Some(depth + 1),
            (FlatNamespace::Office, b"document")
                if self.object == Some(depth) && !self.names.is_empty() =>
            {
                self.open = Some(Open {
                    depth,
                    start,
                    content: reader.buffer_position() as usize,
                    chart: office_attribute(reader, tag, b"mimetype")?
                        .is_some_and(|m| crate::worksheet::codec::objects::is_chart(&m)),
                    scope: inherited(reader, tag),
                });
            },
            _ => {},
        }
        Ok(false)
    }

    fn sheet(&mut self, reader: &NsReader<&[u8]>, tag: &BytesStart<'_>) -> Result<()> {
        let name = optional_attribute_resolved(
            reader.resolver(),
            reader.decoder(),
            tag,
            ns::TABLENS.as_bytes(),
            b"name",
        )?;
        self.names.push(name.unwrap_or_default());
        Ok(())
    }

    pub(super) fn empty(
        &mut self,
        reader: &NsReader<&[u8]>,
        ns: FlatNamespace,
        tag: &BytesStart<'_>,
        depth: usize,
    ) -> Result<()> {
        if depth == 3 && ns == FlatNamespace::Table && tag.local_name().as_ref() == b"table" {
            self.sheet(reader, tag)?;
        }
        Ok(())
    }

    pub(super) fn end(&mut self, depth: usize, start: usize, end: usize) {
        if let Some(open) = self.open.take_if(|open| open.depth == depth) {
            // Charts of one sheet mostly share the same declarations.
            let scope = self
                .charts
                .last()
                .filter(|last| *last.scope == *open.scope)
                .map_or_else(|| Arc::from(open.scope), |last| last.scope.clone());
            self.charts.push(Inline {
                sheet: self.names.len() - 1,
                chart: open.chart,
                document: open.start..end,
                body: open.content..start,
                scope,
            });
        }
        if self.object == Some(depth + 1) {
            self.object = None;
        }
    }
}
