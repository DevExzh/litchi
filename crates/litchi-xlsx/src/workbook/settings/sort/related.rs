//! Coordinate-bearing records outside sheetData.

use super::{Order, Rect, Result, Staged, attribute, overlaps, refused, splice};
use crate::workbook::comments::edit::relocate;
use crate::{Address, error::malformed};
use litchi_opc::PackURI;
use litchi_spreadsheet_drawing::vml::Limits;
use quick_xml::events::Event;

// The cells a validation formula can count from: the start of the first
// area, and the top left corner of the box around all areas. Producers
// disagree, so a formula moves only if both lead to the same result.
fn origins<'a>(areas: impl Iterator<Item = &'a str>) -> Result<[Address; 2]> {
    let mut found: Option<[Address; 2]> = None;
    for area in areas {
        let at = Rect::from_a1(area)?.start();
        found = Some(match found {
            None => [at; 2],
            Some([first, corner]) => [
                first,
                Address::new(corner.row().min(at.row()), corner.column().min(at.column())),
            ],
        });
    }
    found.ok_or_else(|| refused("a validation has no range"))
}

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
        let mut anchors: Option<[(Address, Address); 2]> = None;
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
            if local.as_ref() == b"threadedComment" {
                if !matches!(ns,quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref()==crate::threaded_comments::NAMESPACE)
                {
                    continue;
                }
            } else if !crate::raw::namespace::is_spreadsheetml_name(&ns, tag.name(), local.as_ref())
            {
                if local.as_ref() == b"dataValidation"
                    && matches!(ns,quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref()==b"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main")
                {
                    return Err(refused("cannot remap an extended validation range"));
                }
                continue;
            }
            // Validation expressions are relative to one cell of the rule.
            if !empty
                && matches!(local.as_ref(), b"formula1" | b"formula2")
                && let Some(origins) = anchors
            {
                let offset = xml.len() - reader.get_ref().len();
                let bytes = reader.read_text(tag.name()).map_err(malformed)?;
                let raw = std::str::from_utf8(&bytes).map_err(malformed)?;
                if raw.contains('<') {
                    return Err(refused("cannot move complex validation formula markup"));
                }
                let formula = quick_xml::escape::unescape(raw).map_err(malformed)?;
                let [shifted, other] = origins.map(|(from, to)| {
                    crate::raw::formula::translate(
                        &formula,
                        from.row().get(),
                        from.column().get(),
                        to.row().get(),
                        to.column().get(),
                    )
                });
                if shifted != other {
                    return Err(refused(
                        "sorting would split a validation with relative references over several areas",
                    ));
                }
                if shifted != formula {
                    if let Some(reason) = litchi_sheet::formula::rule::text_refusal(
                        litchi_core::FileFormat::Xlsx,
                        &shifted,
                    ) {
                        return Err(refused(reason));
                    }
                    edits.push((
                        offset..offset + bytes.len(),
                        litchi_core::xml::escape_xml(&shifted),
                    ));
                }
                continue;
            }
            let key = match local.as_ref() {
                b"threadedComment" | b"hyperlink" => &b"ref"[..],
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
                let mut text = ranges.join(" ");
                if text != original {
                    if key == b"sqref" && !empty {
                        let from = origins(original.split_ascii_whitespace())?;
                        let mut to = origins(ranges.iter().map(String::as_str))?;
                        let step = |a: Address, b: Address| {
                            (
                                i64::from(b.row().get()) - i64::from(a.row().get()),
                                i64::from(b.column().get()) - i64::from(a.column().get()),
                            )
                        };
                        let corner = step(from[1], to[1]);
                        if step(from[0], to[0]) != corner {
                            // List an area first whose start moves as far as
                            // the corner, so that both readings agree.
                            for i in 1..ranges.len() {
                                let at = Rect::from_a1(&ranges[i])?.start();
                                if step(from[0], at) == corner {
                                    ranges.swap(0, i);
                                    text = ranges.join(" ");
                                    to[0] = at;
                                    break;
                                }
                            }
                        }
                        anchors = (from != to).then_some([(from[0], to[0]), (from[1], to[1])]);
                    }
                    edits.push((span, text));
                }
            }
        }
        splice(xml, edits)
    }

    pub(super) fn notes(&self, staged: &mut Staged, sheet: &PackURI) -> Result<()> {
        let dest = |at: Address| {
            if self.area.contains(at) {
                Address::new(
                    crate::RowIndex::new(self.destination(at.row().get()))
                        .expect("permutation stays inside the grid"),
                    at.column(),
                )
            } else {
                at
            }
        };
        let rels = staged.opc().get_part(sheet)?.rels();
        let mut parts = Vec::new();
        for rel in rels.iter() {
            let kind = match rel.reltype().rsplit('/').next() {
                Some("comments") => 0,
                Some("threadedComment") => 1,
                Some("vmlDrawing") => 2,
                _ => continue,
            };
            parts.push((rel.target_partname()?, kind));
        }
        for (uri, kind) in parts {
            let bytes = staged.blob(&uri)?;
            let after = match kind {
                0 => relocate::notes(bytes, &dest),
                1 => self.references(bytes),
                _ => relocate::boxes(
                    bytes,
                    &Limits::from_source_limits(staged.opc().read_limits()),
                    &dest,
                    None,
                ),
            }
            .map_err(|_| refused("cannot move a note or its VML box safely"))?;
            if after != bytes && !crate::part_edit::exclusively_owned(staged.opc(), [&uri])? {
                return Err(refused("a note part is shared by multiple worksheets"));
            }
            staged.replace_blob(&uri, after)?;
        }
        Ok(())
    }
}
