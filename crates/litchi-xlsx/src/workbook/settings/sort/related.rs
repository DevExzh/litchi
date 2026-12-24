//! Coordinate-bearing records outside sheetData.

use super::{Order, Rect, Result, Staged, attribute, overlaps, refused, splice};
use crate::{Address, error::malformed};
use litchi_opc::PackURI;
use litchi_spreadsheet_drawing::vml::{Limits, shapes};
use quick_xml::events::Event;

impl Order {
    // Split at the edges of the sorted band, then coalesce consecutive
    // destinations. A rule covering all sorted rows retains its original ref.
    fn ranges(&self, original: &str, out: &mut Vec<String>) -> Result<()> {
        let range = Rect::from_a1(original)
            .map_err(|_| refused("cannot remap a validation or hyperlink range"))?;
        let tab = self.area;
        let top = range.start().row().get();
        let left = range.start().column().get();
        let (bottom, right) = range.end();
        if !overlaps(range, tab) || top <= tab.start().row().get() && bottom >= tab.end().0 {
            out.push(original.to_owned());
            return Ok(());
        }
        let mut push = |t, l, b, r| -> Result<()> {
            if t < b && l < r {
                out.push(Rect::new(Address::at(t, l)?, b, r)?.a1());
            }
            Ok(())
        };
        let l = left.max(tab.start().column().get());
        let r = right.min(tab.end().1);
        let t = top.max(tab.start().row().get());
        let b = bottom.min(tab.end().0);
        push(top, left, bottom, l)?;
        push(top, r, bottom, right)?;
        push(top, l, t, r)?;
        let mut rows: Vec<_> = (t..b).map(|row| self.destination(row)).collect();
        rows.sort_unstable();
        let mut first = rows[0];
        let mut last = first;
        for row in rows.into_iter().skip(1) {
            if row != last + 1 {
                push(first, l, last + 1, r)?;
                first = row;
            }
            last = row;
        }
        push(first, l, last + 1, r)?;
        push(b, l, bottom, r)
    }

    pub(super) fn references(&self, xml: &[u8]) -> Result<Vec<u8>> {
        let mut reader = quick_xml::NsReader::from_reader(xml);
        let mut edits = Vec::new();
        let mut anchors: Option<(Address, Address)> = None;
        loop {
            let start = xml.len() - reader.get_ref().len();
            let (ns, event) = reader.read_resolved_event().map_err(malformed)?;
            let empty = matches!(event, Event::Empty(_));
            let tag = match event {
                Event::Start(tag) | Event::Empty(tag) => tag,
                Event::End(tag) if tag.local_name().as_ref() == b"dataValidation" => {
                    anchors = None;
                    continue;
                },
                Event::Eof => break,
                _ => continue,
            };
            let local = tag.local_name();
            if !crate::raw::namespace::is_spreadsheetml_name(&ns, tag.name(), local.as_ref())
                && local.as_ref() != b"ThreadedComment"
            {
                if local.as_ref() == b"dataValidation"
                    && matches!(ns,quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref()==b"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main")
                {
                    return Err(refused("cannot remap an extended validation range"));
                }
                continue;
            }
            // Validation expressions are relative to the first sqref cell.
            if !empty
                && matches!(local.as_ref(), b"formula1" | b"formula2")
                && let Some((from, to)) = anchors
            {
                let offset = xml.len() - reader.get_ref().len();
                let bytes = reader.read_text(tag.name()).map_err(malformed)?;
                let raw = std::str::from_utf8(&bytes).map_err(malformed)?;
                if raw.contains('<') {
                    return Err(refused("cannot move complex validation formula markup"));
                }
                let formula = quick_xml::escape::unescape(raw).map_err(malformed)?;
                let shifted = crate::formula::shared::translate_formula(
                    &formula,
                    from.row().get(),
                    from.column().get(),
                    to.row().get(),
                    to.column().get(),
                );
                if shifted != formula {
                    edits.push((
                        offset..offset + bytes.len(),
                        litchi_core::xml::escape_xml(&shifted),
                    ));
                }
                continue;
            }
            let key = match local.as_ref() {
                b"comment" | b"ThreadedComment" | b"hyperlink" => &b"ref"[..],
                b"dataValidation" => b"sqref",
                _ => continue,
            };
            let end = xml.len() - reader.get_ref().len();
            let span = attribute(&xml[start..end], key)?;
            let span = start + span.start..start + span.end;
            let original = std::str::from_utf8(&xml[span.clone()]).map_err(malformed)?;
            if original.is_empty() {
                return Err(refused("a validation or link has no direct range"));
            }
            let mut ranges = Vec::new();
            for part in original.split_ascii_whitespace() {
                self.ranges(part, &mut ranges)?;
            }
            if ranges.len() > 1 && key == b"ref" {
                if !empty || tag.local_name().as_ref() != b"hyperlink" {
                    return Err(refused("sorting would split a complex hyperlink"));
                }
                let mut replacement = String::new();
                for r in ranges {
                    replacement
                        .push_str(std::str::from_utf8(&xml[start..span.start]).map_err(malformed)?);
                    replacement.push_str(&r);
                    replacement
                        .push_str(std::str::from_utf8(&xml[span.end..end]).map_err(malformed)?);
                }
                edits.push((start..end, replacement));
            } else {
                let text = ranges.join(" ");
                if text != original {
                    if key == b"sqref" && !empty {
                        let first = |s: &str| {
                            Rect::from_a1(s.split_ascii_whitespace().next().unwrap_or_default())
                                .map(|r| r.start())
                        };
                        let (from, to) = (first(original)?, first(&text)?);
                        anchors = (from != to).then_some((from, to));
                    }
                    edits.push((span, text));
                }
            }
        }
        splice(xml, edits)
    }

    pub(super) fn notes(&self, staged: &mut Staged, sheet: &PackURI) -> Result<()> {
        let mut parts = Vec::new();
        for rel in staged.opc().get_part(sheet)?.rels().iter() {
            if let Some("comments" | "threadedComment" | "vmlDrawing") =
                rel.reltype().rsplit('/').next()
            {
                parts.push((
                    rel.target_partname()?,
                    rel.reltype().ends_with("/vmlDrawing"),
                ));
            }
        }
        for (uri, drawing) in parts {
            let bytes = staged.blob(&uri)?;
            let after = if drawing {
                let mut edits = Vec::new();
                let limits = Limits::from_source_limits(staged.opc().read_limits());
                for shape in shapes(bytes, &limits)? {
                    let Some((r, c)) = shape.note else { continue };
                    let from = Address::at(r, c)?;
                    if !self.area.contains(from) || self.destination(r) == r {
                        continue;
                    }
                    let to = Address::at(self.destination(r), c)?;
                    let raw = &bytes[shape.span.clone()];
                    let moved = litchi_sheet::note::retarget_vml(
                        raw,
                        std::iter::once((0..raw.len(), shape.note)),
                        from,
                        to,
                    )
                    .ok_or_else(|| refused("cannot move the note's VML box"))?;
                    edits.push((shape.span, String::from_utf8(moved).map_err(malformed)?));
                }
                splice(bytes, edits)?
            } else {
                self.references(bytes)?
            };
            if after != bytes && !crate::part_edit::exclusively_owned(staged.opc(), [&uri])? {
                return Err(refused("a note part is shared by multiple worksheets"));
            }
            staged.replace_blob(&uri, after)?;
        }
        Ok(())
    }
}
