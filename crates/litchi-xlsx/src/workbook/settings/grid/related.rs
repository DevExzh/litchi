//! Worksheet dependencies stored in separate package parts.

use super::{
    GridResult, Shift, Staged,
    body::{Edits, RangeKind},
    guard, splice, unsupported,
};
use crate::{
    Address, Rect, Result, part_edit::WorksheetLayout, workbook::comments::edit::relocate,
};
use litchi_opc::{PackURI, constants::content_type as ct};
use quick_xml::{NsReader, events::Event};

type Field = (u32, std::ops::Range<usize>);

impl Shift<'_> {
    #[inline(never)]
    pub(super) fn marker(
        self,
        marker: &[u8],
        start: usize,
    ) -> GridResult<(u32, Field, Option<Field>)> {
        let children = WorksheetLayout::scan(marker).map_err(|_| "invalid drawing anchor")?;
        let axis = |key: &str| -> GridResult<_> {
            let bad = "ambiguous drawing anchor";
            let field = children.child(key).ok_or(bad)?.span.clone();
            let raw = &marker[field.clone()];
            let span =
                memchr::memchr(b'>', raw).ok_or(bad)? + 1..memchr::memrchr(b'<', raw).ok_or(bad)?;
            let n = std::str::from_utf8(raw.get(span.clone()).ok_or(bad)?)
                .map_err(|_| bad)?
                .trim()
                .parse::<u32>()
                .map_err(|_| bad)?;
            let base = start + field.start;
            Ok((n, base + span.start..base + span.end))
        };
        let (r, c) = (axis("row")?, axis("col")?);
        let off = if self.rows { "rowOff" } else { "colOff" };
        let offset = children.child(off).map(|_| axis(off)).transpose()?;
        Ok(if self.rows {
            (c.0, r, offset)
        } else {
            (r.0, c, offset)
        })
    }

    #[inline(never)]
    pub(super) fn related(
        self,
        package: &crate::Package,
        staged: &mut Staged,
        owner: &PackURI,
        sheet: &str,
        parts: &mut std::collections::HashMap<String, bool>,
    ) -> Result<bool> {
        let mut changed = false;
        let opc = package.opc();
        let past_edge = std::cell::Cell::new(false);
        let dest = |at: Address| {
            let (r, c) = (at.row().get(), at.column().get());
            if !self.inside(r, c, r, c) {
                return Some(at);
            }
            if self.rows {
                Address::at(self.point(r)?, c)
            } else {
                Address::at(r, self.point(c)?)
            }
            .inspect_err(|_| past_edge.set(true))
            .ok()
        };
        let rels = opc.get_part(owner)?.rels();
        let objects = super::embedded::present(rels)
            || rels
                .iter()
                .any(|r| matches!(r.reltype().rsplit('/').next(), Some("ctrlProp" | "control")));
        for rel in rels.iter() {
            let kind = rel.reltype().rsplit('/').next().unwrap_or_default();
            if !matches!(
                kind,
                "table" | "drawing" | "comments" | "vmlDrawing" | "threadedComment"
            ) {
                continue;
            }
            let name = rel.target_partname()?;
            let bytes = staged.blob(&name)?;
            // Attachment drawings are handled together with the worksheet
            // markers. Other alternate anchors were checked by the link pass.
            if kind == "drawing" && (objects || super::links::alternate(bytes)) {
                continue;
            }
            let updated = match kind {
                "comments" => relocate::shift_notes(bytes, &dest),
                "threadedComment" => Self::threads(bytes, &dest),
                "vmlDrawing" => relocate::shift_boxes(
                    bytes,
                    &litchi_spreadsheet_drawing::vml::Limits::from_source_limits(opc.read_limits()),
                    &dest,
                    None,
                ),
                "drawing" => self.anchors(bytes),
                _ => self.references(bytes, sheet, Some(true)),
            }
            .map_err(|error| {
                self.dependency(
                    &name,
                    match kind {
                        "drawing" => unsupported("cannot move a picture or drawing anchor"),
                        "table" => error,
                        _ => unsupported("cannot move a comment or its VML box"),
                    },
                )
            })?;
            if past_edge.get() {
                return Err(unsupported(
                    "a note would cross the worksheet edge. Move it first",
                ));
            }
            if updated != bytes {
                changed |= staged.replace_blob(&name, updated)?;
            }
        }
        for rel in crate::part_edit::internal_links(opc) {
            // A fragment-only link navigates within the workbook. Its
            // destination was checked by moved_link before this pass.
            if rel.target_ref().starts_with('#') && rel.reltype().ends_with("/hyperlink") {
                continue;
            }
            if let Some(seen) = parts.get_mut(&rel.target_partname()?.as_str().to_ascii_lowercase())
                && std::mem::replace(seen, true)
            {
                return Err(unsupported(
                    "shared worksheet, drawing, comment or table ownership",
                ));
            }
        }
        if parts.values().any(|seen| !seen) {
            return Err(unsupported("missing worksheet or related part owner"));
        }
        if !self.is_cut() {
            return Ok(changed);
        }
        for part in opc
            .iter_parts()
            .filter(|p| matches!(p.content_type(), ct::DML_CHART | ct::SML_TABLE))
        {
            let name = part.partname();
            let table = part.content_type() == ct::SML_TABLE;
            if table && parts.contains_key(&name.as_str().to_ascii_lowercase()) {
                continue;
            }
            let updated = self
                .references(staged.blob(name)?, sheet, table.then_some(false))
                .map_err(|_| {
                    self.dependency(
                        name,
                        unsupported(if table {
                            "cannot adjust a table formula"
                        } else {
                            "cannot adjust a chart reference"
                        }),
                    )
                })?;
            changed |= staged.replace_blob(name, updated)?;
        }
        Ok(changed)
    }

    // A threaded comment and the note that represents it in older
    // versions of Excel use the same cell. Replies carry that ref too.
    fn threads(bytes: &[u8], dest: &dyn Fn(Address) -> Option<Address>) -> Result<Vec<u8>> {
        let mut edits = Edits::default();
        let xml = std::str::from_utf8(bytes).map_err(crate::error::malformed)?;
        let mut reader = NsReader::from_reader(bytes);
        loop {
            let start = bytes.len() - reader.get_ref().len();
            let (ns, event) = reader
                .read_resolved_event()
                .map_err(crate::error::malformed)?;
            match event {
                Event::Start(tag) | Event::Empty(tag)
                    if tag.local_name().as_ref() == b"threadedComment" =>
                {
                    if guard::bound(ns) != crate::threaded_comments::NAMESPACE {
                        return Err(super::invalid());
                    }
                    let span = guard::attribute(bytes, start, &tag, b"ref")?;
                    let at = Address::from_a1(&xml[span.clone()])?;
                    let moved = dest(at).ok_or_else(super::invalid)?;
                    if moved != at {
                        edits.push((span, moved.a1()));
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }
        splice(bytes, edits.0)
    }

    fn references(self, bytes: &[u8], sheet: &str, table: Option<bool>) -> Result<Vec<u8>> {
        let changes = self
            .scan_references(bytes, sheet, table)
            .map_err(unsupported)?;
        splice(bytes, changes.0)
    }

    // As in the worksheet scan, build the package error just once at the boundary.
    #[inline(never)]
    fn scan_references(self, bytes: &[u8], sheet: &str, table: Option<bool>) -> GridResult<Edits> {
        let bad = "cannot read table or chart markup";
        let xml = std::str::from_utf8(bytes).map_err(|_| bad)?;
        let mut reader = NsReader::from_reader(bytes);
        let mut edits = Edits::default();
        let steps = [(self, Default::default())];
        let mut stale = false;
        loop {
            let start = bytes.len() - reader.get_ref().len();
            let (ns, event) = reader.read_resolved_event().map_err(|_| bad)?;
            let empty = matches!(event, Event::Empty(_));
            let tag = match event {
                Event::Start(tag) | Event::Empty(tag) => tag,
                Event::End(_) => {
                    stale = false;
                    continue;
                },
                Event::Eof => break,
                _ => continue,
            };
            let uri = guard::bound(ns);
            if table.is_some() && guard::main_namespace(uri).is_none() {
                continue;
            }
            let key = tag.local_name();
            let key = key.as_ref();
            if stale
                && uri.ends_with(b"/chart")
                && matches!(key, b"numCache" | b"strCache" | b"multiLvlStrCache")
            {
                if !empty {
                    reader.read_to_end(tag.name()).map_err(|_| bad)?;
                }
                edits.remove(start..bytes.len() - reader.get_ref().len());
                stale = false;
                continue;
            }
            if table == Some(true)
                && matches!(
                    key,
                    b"table" | b"autoFilter" | b"sortState" | b"sortCondition"
                )
            {
                let range = guard::attribute(bytes, start, &tag, b"ref").map_err(|_| bad)?;
                let input = &xml[range.clone()];
                let rect = Rect::from_a1(input).map_err(|_| bad)?;
                let reason = "cannot split a table or its filter";
                if !self.intact(rect, reason)? {
                    continue;
                }
                let (r, c) = (rect.start().row().get(), rect.start().column().get());
                if self.rows && key == b"table" {
                    let count = |key: &[u8], default: u32| -> GridResult<u32> {
                        let span = guard::attribute(bytes, start, &tag, key).map_err(|_| bad)?;
                        if span.is_empty() {
                            Ok(default)
                        } else {
                            xml[span].parse().map_err(|_| "invalid table row count")
                        }
                    };
                    let headers = count(b"headerRowCount", 1)?;
                    let totals = count(b"totalsRowCount", 0)?;
                    let end = rect.end().0;
                    let cut = self.at + self.count;
                    if headers > 0 && cut > r && self.at < r.saturating_add(headers) {
                        return Err("cell shift deletes a table header row");
                    }
                    if totals > 0 && self.at < end && cut > end.saturating_sub(totals) {
                        return Err("cell shift deletes a table totals row");
                    }
                    let remaining = self.boundary(end) - self.boundary(r);
                    if !crate::sheet::settings::table_rows_fit(remaining, headers, totals, false) {
                        return Err("cell shift leaves a table without a data row");
                    }
                } else if (!self.rows && self.at + self.count > c)
                    || (self.rows && self.point(r).is_none())
                {
                    return Err(reason);
                }
                let (out, _) = self.ranges(input, RangeKind::Cells)?;
                if out.is_empty() {
                    return Err(reason);
                }
                edits.replace(xml, range, out);
            } else if !empty
                && if table.is_some() {
                    matches!(key, b"calculatedColumnFormula" | b"totalsRowFormula")
                } else {
                    matches!(key, b"f" | b"sqref") && uri.ends_with(b"/chart")
                }
            {
                let pos = bytes.len() - reader.get_ref().len();
                let value = reader.read_text(tag.name()).map_err(|_| bad)?;
                edits.formula(xml, pos..pos + value.len(), &steps, sheet, table)?;
                // A series can change order even when its range stays put.
                if table.is_none()
                    && let Some(order) = self.order()
                    && key == b"f"
                {
                    let text =
                        quick_xml::escape::unescape(std::str::from_utf8(&value).map_err(|_| bad)?)
                            .map_err(|_| bad)?;
                    stale = litchi_spreadsheet_drawing::grid::is_moved(
                        &text,
                        sheet,
                        &|(r, c, s, d)| {
                            let (a, b) = if self.rows { (r, s) } else { (c, d) };
                            order.translation(a, b).is_none()
                        },
                    );
                }
            }
        }
        Ok(edits)
    }

    fn anchors(self, bytes: &[u8]) -> Result<Vec<u8>> {
        let layout = WorksheetLayout::scan(bytes)?;
        let mut anchors = layout
            .children
            .into_iter()
            .map(|child| (child.span, child.name));
        self.move_anchors(bytes, &mut anchors)
    }

    pub(super) fn sibling_anchor(self, bytes: &[u8], sheet: &str) -> Result<Option<String>> {
        let mut reader = quick_xml::Reader::from_reader(bytes);
        if self.is_cut()
            && let Ok(Event::Start(tag)) = reader.read_event()
            && matches!(
                tag.local_name().as_ref(),
                b"oneCellAnchor" | b"twoCellAnchor" | b"absoluteAnchor"
            )
        {
            let mut one = std::iter::once((0..bytes.len(), tag.local_name().as_ref().to_vec()));
            let moved = self.move_anchors(bytes, &mut one)?;
            return if moved == bytes {
                Ok(None)
            } else {
                String::from_utf8(moved)
                    .map(Some)
                    .map_err(crate::error::malformed)
            };
        }
        // Other compatibility branches and whole-line drawing edits still
        // need the normal check that their anchors are stationary.
        self.check_links(bytes, sheet, Some(true), true)
            .map_err(unsupported)?;
        Ok(None)
    }

    fn move_anchors(
        self,
        bytes: &[u8],
        anchors: &mut dyn Iterator<Item = (std::ops::Range<usize>, Vec<u8>)>,
    ) -> Result<Vec<u8>> {
        let mut edits = Edits::default();
        for (span, name) in anchors {
            let body = &bytes[span.clone()];
            let mode = &body[super::super::sort::attribute(body, b"editAs")?];
            if name == b"absoluteAnchor" || mode == b"absolute" {
                continue;
            }
            let layout = WorksheetLayout::scan(body)?;
            let marker = |name: &str| -> GridResult<_> {
                let at = layout
                    .child(name)
                    .ok_or("missing drawing anchor")?
                    .span
                    .clone();
                self.marker(&body[at.clone()], span.start + at.start)
            };
            let (first, (old, from_span), start_offset) = marker("from").map_err(unsupported)?;
            if let Some(order) = self.order() {
                let mut update = |(n, span): Field, next: u32| {
                    if n != next {
                        edits.push((span, next.to_string()));
                    }
                };
                if name == b"twoCellAnchor" {
                    let (_, (edge, tail), end_offset) = marker("to").map_err(unsupported)?;
                    let [start, end, near, far] = order
                        .markers(
                            old,
                            edge,
                            start_offset.as_ref().map_or(0, |p| p.0),
                            end_offset.as_ref().map_or(0, |p| p.0),
                            mode == b"oneCell",
                        )
                        .map_err(unsupported)?;
                    if end >= self.limit() {
                        return Err(super::invalid());
                    }
                    update((old, from_span), start);
                    update((edge, tail), end);
                    if let Some(field) = start_offset {
                        update(field, near);
                    }
                    if let Some(field) = end_offset {
                        update(field, far);
                    }
                } else {
                    update((old, from_span), order.point(old));
                }
                continue;
            }
            let (lo, hi) = self.bounds().ok_or_else(super::invalid)?;
            if !(lo..=hi).contains(&first) {
                continue;
            }
            let new = self.boundary(old);
            let clipped = self.point(old).is_none();
            let mut reset = |offset: Option<(u32, std::ops::Range<usize>)>| {
                if let Some((n, range)) = offset
                    && n != 0
                {
                    edits.push((range, "0".to_owned()));
                }
            };
            if name == b"twoCellAnchor" {
                let (last, (edge, tail), end_offset) = marker("to").map_err(unsupported)?;
                // The trailing marker is the far boundary. Excel leaves
                // a resizable drawing spanning other strips in place.
                if mode != b"oneCell" && last > hi + 1 {
                    continue;
                }
                let end = if mode == b"oneCell" {
                    if clipped {
                        if start_offset.as_ref().map(|v| v.0) != end_offset.as_ref().map(|v| v.0) {
                            return Err(unsupported("cannot preserve drawing size at the cut"));
                        }
                        reset(end_offset);
                    }
                    edge.checked_sub(old - new)
                        .ok_or_else(|| unsupported("invalid drawing anchor"))?
                } else {
                    if self.point(edge).is_none() {
                        reset(end_offset);
                    }
                    self.boundary(edge)
                };
                if end < new || (end == new && clipped && self.point(edge).is_none()) {
                    return Err(unsupported("collapsed drawing anchor"));
                }
                if clipped {
                    reset(start_offset);
                }
                if edge != end {
                    edits.push((tail, end.to_string()));
                }
            } else if clipped {
                reset(start_offset);
            }
            if old != new {
                edits.push((from_span, new.to_string()));
            }
        }
        splice(bytes, edits.0)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn up() -> Shift<'static> {
        Shift {
            context: None,
            cuts: &[],
            band: Some(Rect::from_a1("A2:C3").unwrap()),
            at: 1,
            count: 2,
            first_cut: 1,
            rows: true,
            insert: false,
            live: &[],
        }
    }

    #[test]
    fn filtered_series_move_visible_full_and_hidden_references_together() {
        let source=br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c:f>Data!$B$2:$B$8</c:f><c15:fullRef><c15:sqref>Data!$B$2:$B$8</c15:sqref></c15:fullRef><c15:formulaRef><c15:sqref>Data!$B$6:$B$8</c15:sqref></c15:formulaRef><c15:f>Data!$B$6</c15:f><c15:sqref>Other!$B$8</c15:sqref></c:chartSpace>"#;
        let shift = Shift {
            at: 2,
            count: 1,
            band: Some(Rect::from_a1("B3").unwrap()),
            ..up()
        };
        let output = String::from_utf8(shift.references(source, "Data", None).unwrap()).unwrap();
        assert_eq!(output.matches("$B$2:$B$7").count(), 2, "{output}");
        assert!(output.contains("$B$5:$B$7") && output.contains("$B$5</c15:f>"));
        assert!(output.contains("Other!$B$8"));
    }

    #[test]
    fn table_edges_and_last_data_row_cannot_be_deleted() {
        for (rows, flags, expected) in [
            ("B6:C6", "", "header"),
            ("B7:C9", "", "data row"),
            ("B7:C8", r#"totalsRowCount="1""#, "data row"),
            ("B9:C9", r#"totalsRowCount="1""#, "totals"),
            ("B8:C9", r#"totalsRowCount="1""#, "totals"),
            ("B7:C7", r#"headerRowCount="2""#, "header"),
            ("B8:C8", r#"totalsRowCount="2""#, "totals"),
            ("B6:C6", r#"headerRowCount="0""#, ""),
        ] {
            let area = Rect::from_a1(rows).unwrap();
            let shift = Shift {
                context: None,
                band: Some(area),
                at: area.start().row().get(),
                count: area.rows(),
                ..up()
            };
            let table = format!(
                r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ref="B6:C9" {flags}/>"#
            );
            let result = shift.references(table.as_bytes(), "Data", Some(true));
            if expected.is_empty() {
                assert!(result.is_ok(), "{result:?}");
            } else {
                assert!(
                    result.unwrap_err().to_string().contains(expected),
                    "{rows} {flags}"
                );
            }
        }
    }

    #[test]
    fn table_filter_chart_and_picture_follow_their_cells() {
        let table = r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ref="A1:C8"><autoFilter ref="A1:C8"/></table>"#;
        assert_eq!(
            up().references(table.as_bytes(), "Sheet1", Some(true))
                .unwrap(),
            table.replace("C8", "C6").as_bytes()
        );
        let chart = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:numRef><c:f>Sheet1!$B$2:$B$7</c:f></c:numRef></c:chartSpace>"#;
        assert_eq!(
            up().references(chart.as_bytes(), "Sheet1", None).unwrap(),
            chart.replace("$B$7", "$B$5").as_bytes()
        );
        let drawing = r#"<wsDr><twoCellAnchor editAs="oneCell"><from><col>1</col><row>5</row></from><to><col>7</col><row>10</row></to><pic/></twoCellAnchor></wsDr>"#;
        assert_eq!(
            up().anchors(drawing.as_bytes()).unwrap(),
            drawing
                .replace(">5<", ">3<")
                .replace(">10<", ">8<")
                .as_bytes()
        );
    }

    #[test]
    fn resizable_anchor_stays_whole_across_a_partial_shift() {
        let drawing = r#"<wsDr><twoCellAnchor><from><col>1</col><row>2</row><rowOff>20</rowOff></from><to><col>5</col><row>6</row></to><pic/></twoCellAnchor></wsDr>"#;
        assert_eq!(
            up().anchors(drawing.as_bytes()).unwrap(),
            drawing.as_bytes()
        );
        let within = drawing.replace("<col>5", "<col>3");
        assert_eq!(
            up().anchors(within.as_bytes()).unwrap(),
            within
                .replace(">2<", ">1<")
                .replace(">20<", ">0<")
                .replace(">6<", ">4<")
                .as_bytes()
        );
    }

    #[test]
    fn internal_drawing_link_is_not_a_second_owner() {
        let blob = include_bytes!("../../../../../../test-data/ooxml/xlsx/chart_hyperlink.xlsx");
        let book = crate::Package::from_bytes(blob).unwrap();
        let edit = |sheet, area| {
            book.edit_grid(
                sheet,
                super::super::Change::Cells {
                    area: Rect::from_a1(area).unwrap(),
                    up: true,
                },
                crate::EditOptions::default(),
            )
        };
        assert!(edit(0, "A4:Z4").unwrap().diagnostics().changed());
        assert!(matches!(
            edit(1, "A1"),
            Err(crate::Error::InternalLink { .. })
        ));
    }

    #[test]
    fn cell_hyperlink_fragment_is_not_a_worksheet_owner() {
        let package = crate::Package::new().unwrap();
        let uri = package.workbook_ref().inner.sheets[0].part_uri.clone();
        let mut edit = package.edit_opc().unwrap();
        edit.update(|opc| {
            opc.get_part_mut(&uri)?.rels_mut().get_or_add(
                litchi_opc::constants::relationship_type::HYPERLINK,
                "#Sheet1!A1",
            );
            Ok(())
        })
        .unwrap();
        let book = edit.commit().unwrap().into_package();
        let shift = |at| {
            book.edit_grid(
                0,
                super::super::Change::Cells {
                    area: Rect::from_a1(at).unwrap(),
                    up: true,
                },
                crate::EditOptions::default(),
            )
        };
        assert!(shift("B2").is_ok());
        assert!(matches!(
            shift("A1"),
            Err(crate::Error::InternalLink { .. })
        ));
    }

    #[test]
    fn note_and_box_move_into_a_deleted_notes_cell() {
        let book = crate::Package::new().unwrap();
        let mut edit = book.edit_comments().unwrap();
        edit.set(0, "B2", "A", "removed").unwrap();
        edit.set(0, "B4", "A", "retained").unwrap();
        let book = edit.commit().unwrap().into_package();
        let change = super::super::Change::Cells {
            area: up().band.unwrap(),
            up: true,
        };
        let (after, _) = book
            .edit_grid(0, change, crate::EditOptions::default())
            .unwrap()
            .into_parts();
        let comments = after.edit_comments().unwrap().comments(0).unwrap().unwrap();
        assert_eq!(comments.get("B2").unwrap().text, "retained");
        assert!(comments.get("B4").is_none());
    }
}
