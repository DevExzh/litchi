//! PowerPoint's OfficeArt metroBlob contains a second, editable table.
//! Keep the package members and the original XML for surviving cells.
use super::{
    Error, MAX_SLOTS, Refusal, Result, TableChange, TableShape, blank, edges, unique, wire,
};
use litchi_opc::{OpcPackage, PackURI, PackageWriter, SourceLimits, phys_pkg::PhysPkgReader};
use quick_xml::{Reader, events::Event};
use std::fmt::Write as _;

mod hidden;
const FRAME: &str = "drs/e2oDoc.xml";

fn invalid() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "table",
        reason: "PowerPoint's second table grid cannot be synchronized. Save a fresh copy in PowerPoint",
    })
}

fn limits() -> Option<SourceLimits> {
    SourceLimits::builder()
        .max_entry_bytes(16 << 20)
        .ok()?
        .max_aggregate_bytes(32 << 20)
        .ok()?
        .build()
        .ok()
}

fn payload(props: &[u8]) -> Option<&[u8]> {
    // Table flags, tableRowProperties and metroBlob, in property ID order.
    if props.get(12..14)? != [0xa9, 0xc3] {
        return None;
    }
    let word = |i: usize| Some(u32::from_le_bytes(props.get(i..i + 4)?.try_into().ok()?) as usize);
    let tail = props.get(18..)?.get(word(8)?..)?;
    (tail.len() == word(14)?).then_some(tail)
}

// Office writes the grid using DrawingML's a: prefix. Read sizes only;
// no text or formatting needs to be materialized to find hidden edges.
pub(crate) fn recover(
    shape: &crate::odraw::Shape<'_>,
    cols: &mut Vec<i32>,
    rows: &mut Vec<i32>,
    right: i32,
    bottom: i32,
) -> Option<bool> {
    let props = shape
        .meta()
        .children()
        .flatten()
        .find(|p| p.raw_kind() == 0xf122 && p.instance() == 3)?;
    let xml = PhysPkgReader::new(payload(props.data())?, limits()?)
        .ok()?
        .read_member(FRAME)
        .ok()?;
    let declared = u16::from_le_bytes(props.data().get(18..20)?.try_into().ok()?) as usize;
    let mut reader = Reader::from_reader(xml.as_slice());
    let (mut xs, mut ys) = (vec![0i32], vec![0i32]);
    loop {
        let tag = match reader.read_event().ok()? {
            Event::Start(tag) | Event::Empty(tag) => tag,
            Event::Eof => break,
            _ => continue,
        };
        let (axis, attr) = match tag.name().as_ref() {
            b"a:gridCol" => (&mut xs, "w"),
            // Once every native row has an origin the remaining cell
            // XML cannot contribute any more edges.
            b"a:tr" if declared == rows.len() => break,
            b"a:tr" => (&mut ys, "h"),
            _ => continue,
        };
        let value = tag.try_get_attribute(attr).ok()??;
        let n = std::str::from_utf8(&value.value)
            .ok()?
            .parse::<i32>()
            .ok()?;
        if n <= 0 || axis.len() > MAX_SLOTS {
            return None;
        }
        axis.push(axis.last()?.checked_add(n)?);
    }
    if (xs.len() - 1).checked_mul(declared.max(rows.len()))? > MAX_SLOTS
        || (declared != rows.len() && ys.len() != declared + 1)
    {
        return None;
    }
    let mut hidden = false;
    for (axis, positions, end) in [(&xs, cols, right), (&ys, rows, bottom)] {
        if axis.len() <= positions.len() + 1 {
            continue;
        }
        let first = *positions.first()?;
        let sizes = crate::shapes::shape_enum::extents(axis, end.checked_sub(first)?);
        let mut all = edges(first, &sizes).ok()?;
        all.pop();
        // Both copies round each edge on their own. Match to within one
        // master unit and keep the native position.
        let mut slots = all.iter_mut();
        if positions.iter().all(|&v| {
            slots
                .find(|edge| edge.abs_diff(v) <= 1)
                .map(|edge| *edge = v)
                .is_some()
        }) {
            hidden = true;
            *positions = all
        }
    }
    Some(hidden)
}

// Ranges of complete elements, including extension lists and any attributes
// PowerPoint added. The reader checks matching end tags and quoted values.
fn parts<'a>(xml: &'a str, name: &str) -> Option<Vec<&'a str>> {
    let mut result = Vec::new();
    let mut reader = Reader::from_str(xml);
    loop {
        let start = reader.buffer_position() as usize;
        match reader.read_event().ok()? {
            Event::Start(e) if e.name().as_ref() == name.as_bytes() => {
                reader.read_to_end(e.name()).ok()?;
            },
            Event::Empty(e) if e.name().as_ref() == name.as_bytes() => {},
            Event::Eof => return Some(result),
            _ => continue,
        }
        if result.len() == MAX_SLOTS {
            return None;
        }
        result.push(&xml[start..reader.buffer_position() as usize]);
    }
}

fn change_attr(out: &mut String, xml: &str, name: &str, value: i32, original: i32) -> Option<()> {
    let mut reader = Reader::from_str(xml);
    let tag = match reader.read_event().ok()? {
        Event::Start(e) | Event::Empty(e) => e,
        _ => return None,
    };
    let attr = tag.try_get_attribute(name).ok()??;
    // Native edges round independently to 1/576 inch. Keep Office's
    // more precise sizes when they agree to within a master unit.
    if value == original
        && std::str::from_utf8(&attr.value)
            .ok()?
            .parse::<i64>()
            .ok()?
            .abs_diff(emu(value))
            < 1587
    {
        out.push_str(xml);
        return Some(());
    }
    let at = (attr.value.as_ptr() as usize).checked_sub(xml.as_ptr() as usize)?;
    out.push_str(xml.get(..at)?);
    write!(out, "{}", emu(value)).ok()?;
    out.push_str(xml.get(at + attr.value.len()..)?);
    Some(())
}

fn emu(n: i32) -> i64 {
    (i64::from(n) * 3175 + 1) / 2
}

pub(super) struct Layout<'a> {
    pub widths: &'a [i32],
    pub heights: &'a [i32],
    pub merges: &'a [[usize; 4]],
    pub change: Option<TableChange>,
    pub texts: &'a [&'a str],
}

impl Layout<'_> {
    // Map surviving bands back to their original XML. An inserted band
    // borrows the next band's cell formatting, or the last on append.
    fn source(&self, row: bool, i: usize, count: usize) -> (usize, bool) {
        use TableChange::*;
        match (row, self.change) {
            (true, Some(InsertRow(p))) | (false, Some(InsertColumn(p))) => {
                ((i - usize::from(i > p.get())).min(count - 1), i == p.get())
            },
            (true, Some(RemoveRow(p))) | (false, Some(RemoveColumn(p))) => {
                (i + usize::from(i >= p.get()), false)
            },
            _ => (i, false),
        }
    }

    fn edit(&self, xml: &str, table: &TableShape) -> Option<String> {
        let cols = parts(xml, "a:gridCol")?;
        let rows = parts(xml, "a:tr")?;
        if cols.len() != table.columns() || rows.len() != table.rows() {
            return None;
        }
        let mut joined = String::new();
        let mut split_source = None;
        if let Some(TableChange::Merge {
            row,
            column,
            columns,
            rows: height,
        }) = self.change
        {
            if table.cell_span(row.get(), column.get()) == Some((1, 1)) {
                for (r, tr) in rows.iter().enumerate().skip(row.get()).take(height) {
                    let cells = parts(tr, "a:tc")?;
                    for (c, tc) in cells.iter().enumerate().skip(column.get()).take(columns) {
                        if !table.cell(r, c)?.is_empty() {
                            for p in parts(tc, "a:p")? {
                                joined.push_str(p)
                            }
                        }
                    }
                }
            } else {
                // All pieces inherit the original anchor, even on a one-axis split.
                split_source = Some(*parts(rows[row.get()], "a:tc")?.get(column.get())?);
            }
        }
        let mut out = String::with_capacity(xml.len());
        let offset = |part: &str| part.as_ptr() as usize - xml.as_ptr() as usize;
        let mut start = 0;
        let first = offset(cols.first()?);
        for ext in parts(&xml[..first], "a:ext")? {
            if !ext.contains(" cx=") {
                continue;
            }
            out.push_str(&xml[start..offset(ext)]);
            let mut sized = String::new();
            change_attr(
                &mut sized,
                ext,
                "cx",
                self.widths.iter().sum(),
                table.width(),
            )?;
            change_attr(
                &mut out,
                &sized,
                "cy",
                self.heights.iter().sum(),
                table.height(),
            )?;
            start = offset(ext) + ext.len();
        }
        out.push_str(&xml[start..first]);
        let widths = table.column_widths();
        let heights = table.row_heights();
        for (i, &width) in self.widths.iter().enumerate() {
            let (c, new) = self.source(false, i, cols.len());
            if new {
                write!(out, "<a:gridCol w=\"{}\"/>", emu(width)).ok()?
            } else {
                change_attr(&mut out, cols[c], "w", width, widths[c])?
            }
        }
        let last = *cols.last()?;
        out.push_str(xml.get(offset(last) + last.len()..offset(rows.first()?))?);
        let mut spans = vec![[0; 4]; self.widths.len() * self.heights.len()];
        for &[x, y, right, bottom] in self.merges {
            for r in y..bottom {
                for c in x..right {
                    spans[r * self.widths.len() + c] = [x, y, right, bottom]
                }
            }
        }
        for (r, &height) in self.heights.iter().enumerate() {
            let (source_row, new_row) = self.source(true, r, rows.len());
            let row = rows[source_row];
            if self.change.is_none() {
                change_attr(&mut out, row, "h", height, heights[source_row])?;
                continue;
            }
            let cells = parts(row, "a:tc")?;
            if cells.len() != cols.len() {
                return None;
            }
            let first = offset(cells.first()?);
            if new_row {
                write!(out, "<a:tr h=\"{}\">", emu(height)).ok()?
            } else {
                change_attr(
                    &mut out,
                    &xml[offset(row)..first],
                    "h",
                    height,
                    heights[source_row],
                )?
            }
            for c in 0..self.widths.len() {
                let (source_col, new_col) = self.source(false, c, cols.len());
                let mut cell = cells[source_col];
                let [x, y, right, bottom] = spans[r * self.widths.len() + c];
                let span = right > 0;
                let old = table.cell_span(source_row, source_col);
                let seed = if let Some(source) = split_source
                    && old.is_none()
                    && (!span || (x, y) == (c, r))
                {
                    cell = source;
                    Some(None)
                } else if new_row {
                    Some(self.texts.get(c))
                } else if new_col {
                    Some(self.texts.first())
                } else {
                    None
                };
                let joining = matches!(self.change, Some(TableChange::Merge {row,column,..}) if span && (x,y)==(column.get(),row.get()) && !joined.is_empty());
                let anchor = !span || (x, y) == (c, r);
                if seed.is_none() && !span && old == Some((1, 1)) {
                    out.push_str(cell);
                    continue;
                }
                let mut reader = Reader::from_str(cell);
                let Event::Start(tc) = reader.read_event().ok()? else {
                    return None;
                };
                let mut body = &cell[reader.buffer_position() as usize..];
                out.push_str("<a:tc");
                use litchi_opc::xml_attributes::BytesStartExt as _;
                for prop in tc.checked_attributes() {
                    let prop = prop.ok()?;
                    let name = prop.key.as_ref();
                    if !matches!(name, b"hMerge" | b"vMerge" | b"rowSpan" | b"gridSpan") {
                        let from = offset(std::str::from_utf8(name).ok()?);
                        let value = std::str::from_utf8(&prop.value).ok()?;
                        let end = offset(value) + value.len() + 1;
                        out.push(' ');
                        out.push_str(xml.get(from..end)?);
                    }
                }
                if span {
                    if c > x {
                        out.push_str(" hMerge=\"1\"")
                    } else if right > x + 1 {
                        write!(out, " gridSpan=\"{}\"", right - x).ok()?
                    }
                    if r > y {
                        out.push_str(" vMerge=\"1\"")
                    } else if bottom > y + 1 {
                        write!(out, " rowSpan=\"{}\"", bottom - y).ok()?
                    }
                }
                out.push('>');
                if seed.is_some() || joining {
                    if let Some(tx) = parts(cell, "a:txBody")?.first() {
                        body = &xml[offset(tx) + tx.len()..offset(cell) + cell.len()];
                    }
                    if joining && anchor {
                        out.push_str("<a:txBody><a:bodyPr/><a:lstStyle/>");
                        out.push_str(&joined);
                        out.push_str("</a:txBody>");
                    } else {
                        text_body(&mut out, cell, seed.flatten().copied().unwrap_or_default())?;
                    }
                } else if old.is_none()
                    && anchor
                    && !matches!(self.change, Some(TableChange::Merge { .. }))
                {
                    // A deletion exposes the former continuation's own fill.
                    if let Some(tx) = parts(cell, "a:txBody")?.first() {
                        body = &xml[offset(tx) + tx.len()..offset(cell) + cell.len()];
                    }
                }
                out.push_str(body);
            }
            let last = *cells.last()?;
            if new_row {
                out.push_str("</a:tr>")
            } else {
                out.push_str(&xml[offset(last) + last.len()..offset(row) + row.len()])
            }
        }
        let last = *rows.last()?;
        out.push_str(&xml[offset(last) + last.len()..]);
        Some(out)
    }
}

// Replace the text and keep the body, paragraph and character formats of
// the last paragraph, like the native records of an inserted cell.
fn text_body(out: &mut String, cell: &str, text: &str) -> Option<()> {
    let body = parts(cell, "a:txBody")?.pop().unwrap_or_default();
    let paragraphs = parts(body, "a:p")?;
    let last = paragraphs.last().copied().unwrap_or_default();
    let ppr = parts(last, "a:pPr")?.pop().unwrap_or_default();
    // Keep only the character properties. The enclosing tag is a run
    // for a non-empty paragraph and its final mark otherwise.
    let run = parts(last, "a:rPr")?
        .pop()
        .or(parts(last, "a:endParaRPr")?.pop())
        .filter(|run| !run.contains("<a:hlink"));
    if let Some(first) = paragraphs.first() {
        out.push_str(&body[..first.as_ptr() as usize - body.as_ptr() as usize]);
    } else {
        out.push_str("<a:txBody><a:bodyPr/><a:lstStyle/>");
    }
    for p in text.split('\r') {
        out.push_str("<a:p>");
        out.push_str(ppr);
        if !p.is_empty() {
            out.push_str("<a:r>");
        }
        if let Some(run) = run {
            let tag = if p.is_empty() {
                "a:endParaRPr"
            } else {
                "a:rPr"
            };
            let tail = run
                .strip_prefix("<a:rPr")
                .or_else(|| run.strip_prefix("<a:endParaRPr"))?;
            out.push('<');
            out.push_str(tag);
            if tail.ends_with("/>") {
                out.push_str(tail);
            } else {
                out.push_str(tail.rsplit_once("</")?.0);
                out.push_str("</");
                out.push_str(tag);
                out.push('>');
            }
        }
        if !p.is_empty() {
            out.push_str("<a:t>");
            out.push_str(&quick_xml::escape::escape(p));
            out.push_str("</a:t></a:r>");
        }
        out.push_str("</a:p>");
    }
    out.push_str("</a:txBody>");
    Some(())
}

pub(super) fn update(header: &[u8], table: &TableShape, layout: Layout<'_>) -> Result<Vec<u8>> {
    patch(header, Some(table), &|xml| layout.edit(xml, table))
}

pub(in crate::slide_order) fn rewrite_text(
    slide: &[u8],
    (id, owner, row, column): (u32, Option<u32>, super::Position, super::Position),
    text: &str,
    repairs: &mut crate::ToleranceReport,
    notices: (super::Position, &mut Vec<String>),
) -> Result<Option<Vec<u8>>> {
    let updated = crate::text_edit::rewrite_shape_text_by_id(slide, id, text, repairs, notices)?;
    let (Some(group), Some(bytes)) = (owner, &updated) else {
        return Ok(updated);
    };
    // The native shape editor invalidates alternate drawings. Text has
    // an exact DrawingML target, so put the updated header back on the
    // same group. Appearance edits keep the native editor's invalidation.
    let original = super::selected_table(
        unique(slide, &[super::DRAWING, super::DG, super::GROUP])?,
        group,
    )?;
    let header = wire::children(original)?
        .next()
        .transpose()?
        .ok_or_else(invalid)?;
    replace_header(bytes, group, &|_| {
        patch(header, None, &|xml| {
            let tr = *parts(xml, "a:tr")?.get(row.get())?;
            let cell = *parts(tr, "a:tc")?.get(column.get())?;
            let tx = parts(cell, "a:txBody")?;
            let body = tx
                .first()
                .copied()
                .unwrap_or(cell.get(cell.find('>')? + 1..)?.get(..0)?);
            let start = body.as_ptr() as usize - xml.as_ptr() as usize;
            let mut out = String::with_capacity(xml.len());
            out.push_str(&xml[..start]);
            text_body(&mut out, cell, text)?;
            out.push_str(&xml[start + body.len()..]);
            Some(out)
        })
    })
    .map(Some)
}

// PowerPoint scales the margins when the alternate frame still has the
// old extent. Only a hidden boundary requires keeping the alternate frame.
pub(crate) fn resize(bytes: &[u8], table: &TableShape, after: crate::Anchor) -> Result<Vec<u8>> {
    replace_header(bytes, table.id(), &|header| {
        if !table.has_hidden_edges() {
            let mut native = header.to_vec();
            wire::drop_metro_blob(&mut native, 0)?;
            return Ok(native);
        }
        let (xs, ys) = table.grid_edges();
        let sizes = |axis: &[i32], len: i64| -> Result<Vec<i32>> {
            let n = i32::try_from(len)
                .ok()
                .filter(|&n| n > 0)
                .ok_or_else(invalid)?;
            let scaled = crate::shapes::shape_enum::extents(axis, n);
            if scaled.contains(&0) {
                return Err(invalid());
            }
            Ok(scaled)
        };
        update(
            header,
            table,
            Layout {
                widths: &sizes(xs, after.width())?,
                heights: &sizes(ys, after.height())?,
                merges: &[],
                change: None,
                texts: &[],
            },
        )
    })
}

fn replace_header(
    bytes: &[u8],
    group: u32,
    change: &dyn Fn(&[u8]) -> Result<Vec<u8>>,
) -> Result<Vec<u8>> {
    let drawing = unique(bytes, &[super::DRAWING])?;
    let dg = unique(drawing, &[super::DG])?;
    let parent = unique(dg, &[super::GROUP])?;
    let target = super::selected_table(parent, group)?;
    let old = wire::children(target)?
        .next()
        .transpose()?
        .ok_or_else(invalid)?;
    let new = change(old)?;
    let at = old.as_ptr() as usize - bytes.as_ptr() as usize;
    let mut out = bytes[..at].to_vec();
    out.extend(new);
    out.extend_from_slice(&target[wire::HEADER_LEN + old.len()..]);
    super::finish_group(&mut out, [bytes, drawing, dg, parent, target])?;
    Ok(out)
}

fn patch(
    header: &[u8],
    table: Option<&TableShape>,
    change: &dyn Fn(&str) -> Option<String>,
) -> Result<Vec<u8>> {
    let opt = unique(header, &[0xf122])?;
    let props = wire::payload(opt)?;
    let create = wire::record_instance(opt)? == 2;
    let old = if create {
        &[][..]
    } else {
        payload(props).ok_or_else(invalid)?
    };
    let edit = || -> Option<Vec<u8>> {
        let package = if create {
            hidden::package(change(&hidden::frame(table?)?)?)?
        } else {
            let mut package = OpcPackage::from_bytes(old, limits()?).ok()?;
            let path = PackURI::new("/drs/e2oDoc.xml").ok()?;
            let xml = std::str::from_utf8(package.get_part(&path).ok()?.blob()).ok()?;
            let result = change(xml)?;
            if result == xml {
                return Some(old.to_vec());
            }
            let mut edits = vec![(path, result.into_bytes())];
            // A stale group checksum makes PowerPoint import wholly
            // merged tables as ordinary shapes after a height change.
            // Each cell's own checksum stays with its native records.
            let path = PackURI::new("/drs/downrev.xml").ok()?;
            let source = std::str::from_utf8(package.get_part(&path).ok()?.blob()).ok()?;
            let prefix = " shapeCheckSum=\"";
            if let Some(at) = source.find(prefix) {
                let start = at + prefix.len();
                let end = start + source[start..].find('"')?;
                let mut member = source.as_bytes().to_vec();
                member.drain(start..end);
                edits.push((path, member));
            }
            package.replace_part_payloads(edits).ok()?;
            package
        };
        PackageWriter::to_bytes(&package).ok()
    };
    let bytes = edit().ok_or_else(invalid)?;
    let mut new = props[..props.len() - old.len()].to_vec();
    if create {
        new.splice(12..12, [0xa9, 0xc3, 0, 0, 0, 0]);
    }
    new[14..18].copy_from_slice(&(bytes.len() as u32).to_le_bytes());
    new.extend(bytes);
    let at = opt.as_ptr() as usize - header.as_ptr() as usize;
    let mut result = blank::replace_nested(header, &[0xf122], &new)?;
    result[at..at + 2].copy_from_slice(&0x33u16.to_le_bytes());
    Ok(result)
}

pub(super) fn validate(data: &[u8]) -> Result<()> {
    payload(data).ok_or_else(invalid).map(drop)
}

pub(super) fn cell_metadata(data: &[u8]) -> Result<bool> {
    // The PowerPoint 2000 paragraph extension has no external targets.
    let Some(tag) = blank::find_nested(data, &[0x1388, 0x138a])? else {
        return Ok(false);
    };
    let [name, body] = wire::child_list(tag)?[..] else {
        return Ok(false);
    };
    Ok(wire::record_type(name)? == 0xfba
        && wire::payload(name)? == wire::utf16("___PPT9")
        && wire::record_type(body)? == 0x138b
        && wire::children(body)?.all(|r| r.is_ok_and(|v| wire::record_type(v).ok() == Some(0xfac))))
}
