//! A cell's final paragraph ends at \cell. Give the body editor a \par in
//! its place and keep table membership local to empty groups while editing.

use super::{Commit, Edit, Error, Package, StoryPlaces, body, source_bytes};
use crate::edit::{
    ensure_changed_publication_allowed,
    header::{Item, Scanner},
    same_source_runs, splice_body_ranges,
};
use crate::model::provenance::CellKey;
use std::ops::Range;

#[cold]
fn boundary() -> Error {
    Error::unsupported_source(
        "this RTF cell shares controls with surrounding text, so set text on the whole cell instead",
    )
}

#[derive(Debug, Clone)]
pub(super) struct Place {
    pub(super) range: Range<usize>,
    pub(super) mark: Range<usize>,
    edges: crate::model::provenance::grid::Edges,
}

// Both ends come from the parser, including the closing braces that
// belong to this cell. A group left open can still belong to later cells.
pub(super) fn locate(
    package: &Package,
    source: &super::Source<'_>,
) -> Result<Vec<(CellKey, Place)>, Error> {
    let provenance = package.model().text_provenance();
    let Some(grid) = provenance.grid.as_deref() else {
        return Ok(Vec::new());
    };
    let grid = grid.for_edit(source_bytes(package)?, package.options())?;
    let mut places = Vec::new();
    for (index, &edges) in grid.edges.iter().enumerate() {
        let Some((key, Some(at))) = provenance.cell_end(index) else {
            continue;
        };
        let i = source.spans.partition_point(|s| s.start < at);
        if !matches!(
            source.tokens.get(i),
            Some(crate::lexer::Token::Control(
                crate::lexer::ControlWord::TableCell
            ))
        ) || edges.first as usize > i
            || edges.end as usize <= i
        {
            continue;
        }
        let mark = source.spans.get(i).ok_or_else(boundary)?.clone();
        let start = source
            .spans
            .get(edges.first as usize)
            .ok_or_else(boundary)?
            .start;
        let end = source
            .spans
            .get(edges.end as usize - 1)
            .ok_or_else(boundary)?
            .end;
        places.push((
            key,
            Place {
                range: start..end,
                mark,
                edges,
            },
        ));
    }
    Ok(places)
}

type Properties<'a> = (&'a crate::Paragraph, &'a crate::Formatting, i32, bool);

fn properties(package: &Package, index: u32) -> Result<Properties<'_>, Error> {
    package
        .model()
        .text_provenance()
        .grid
        .as_deref()
        .and_then(|g| g.properties(index))
        .ok_or_else(boundary)
}

// Write only the parts of the state that differ. A paragraph reset also
// clears table membership, and a plain reset clears character attributes.
fn controls(package: &Package, from: Properties<'_>, to: Properties<'_>) -> Result<Vec<u8>, Error> {
    let mut out = crate::edit::BoundedVec::new(package.limits().max_input_bytes());
    let mut write = crate::write::Writer::new(&mut out);
    let writer = write.shared();
    let mut emit = || -> std::io::Result<()> {
        if from.0 != to.0 || from.3 != to.3 {
            writer.write_control_word("pard", None)?;
            writer.write_paragraph_properties(to.0)?;
            // A reset takes the document's widow-control default.
            if !to.0.widow_control && package.model().document_widow_control {
                writer.write_control_word("nowidctlpar", None)?;
            }
            if to.3 {
                writer.write_control_word("intbl", None)?;
            }
        }
        if from.1 != to.1 {
            writer.write_control_word("plain", None)?;
            writer.write_formatting(to.1)?;
        }
        if from.2 != to.2 {
            writer.write_control_word("uc", Some(to.2))?;
        }
        Ok(())
    };
    emit().map_err(|e| out.map_io_error(e))?;
    let mut bytes = out.into_inner();
    if !bytes.is_empty() {
        bytes.push(b' ');
    }
    Ok(bytes)
}

impl Place {
    fn prefix(&self, package: &Package) -> Result<Vec<u8>, Error> {
        let mut state = properties(package, self.edges.before)?;
        state.3 = false;
        let default = crate::edit::paragraph_format::default_paragraph(package);
        controls(
            package,
            (&default, &crate::Formatting::default(), 1, false),
            state,
        )
    }
}

// A paragraph mark inside an ignored destination is not a cell boundary.
// Carry the entire group through both directions without touching its bytes.
fn next_item(scanner: &mut Scanner<'_>) -> Option<(Item, Range<usize>)> {
    let (item, span) = scanner.next()?;
    if item != Item::Open {
        return Some((item, span));
    }
    // A list label has its own paragraph resets. They must not consume
    // a pending table entry control for the surrounding paragraph.
    let after = scanner.bytes.get(span.end..)?.trim_ascii_start();
    if !crate::edit::producer_paragraphs::opens_destination(after)
        && !matches!(super::super::control_name(after), b"listtext" | b"pntext")
    {
        return Some((item, span));
    }
    let mut depth = 1;
    while depth > 0 {
        match scanner.next()?.0 {
            Item::Open => depth += 1,
            Item::Close => depth -= 1,
            _ => {},
        }
    }
    Some((Item::Other, span.start..scanner.pos))
}

fn isolate(bytes: &[u8], out: &mut Vec<u8>) -> Result<(), Error> {
    let mut scanner = Scanner { bytes, pos: 0 };
    while let Some((item, span)) = next_item(&mut scanner) {
        let table = matches!(item, Item::Word { word: (a, b), .. }
            if matches!(bytes.get(a..b), Some(b"intbl" | b"itap")));
        if table {
            out.push(b'{');
        }
        out.extend_from_slice(bytes.get(span).ok_or_else(boundary)?);
        if table {
            out.push(b'}');
        }
    }
    Ok(())
}

impl StoryPlaces {
    fn cell_place(&self, key: CellKey) -> Result<&Place, Error> {
        let index = self
            .cells
            .binary_search_by_key(&key, |x| x.0)
            .map_err(|_| boundary())?;
        Ok(&self.cells.get(index).ok_or_else(boundary)?.1)
    }

    pub(in crate::edit) fn cell_gap(&self, key: CellKey, after: bool) -> Result<usize, Error> {
        let place = self.cell_place(key)?;
        Ok(if after {
            place.range.end
        } else {
            place.range.start
        })
    }

    // A cell can leave paragraph and character settings active for its
    // neighbour. Reproduce that transition where the cell used to be.
    pub(in crate::edit) fn take_cell(
        &self,
        key: CellKey,
        moved: Option<&mut Vec<u8>>,
    ) -> Result<super::Splice, Error> {
        let p = self.cell_place(key)?;
        let source = source_bytes(&self.package)?;
        let before = properties(&self.package, p.edges.before)?;
        let after = properties(&self.package, p.edges.after)?;
        if let Some(out) = moved {
            out.extend_from_slice(br"{\pard\plain ");
            out.extend(p.prefix(&self.package)?);
            out.extend_from_slice(br"\intbl ");
            out.extend_from_slice(
                source_bytes(&self.package)?
                    .get(p.range.clone())
                    .ok_or_else(boundary)?,
            );
            out.extend(std::iter::repeat_n(b'}', usize::from(p.edges.open) + 1));
        }
        // Word can leave the character group open across following cells.
        // Keep the controls of the groups that stay open.
        if p.edges.open != 0 {
            let text = self
                .package
                .model()
                .text_provenance()
                .cell(key)
                .and_then(|s| s.text.clone())
                .unwrap_or(p.mark.start..p.mark.start);
            if text.start < p.range.start || text.end > p.mark.start {
                return Err(boundary());
            }
            let mut scanner = Scanner {
                bytes: source.get(..p.range.end).ok_or_else(boundary)?,
                pos: p.range.start,
            };
            let mut keep = Vec::new();
            let mut groups = Vec::new();
            while let Some((item, span)) = scanner.next() {
                match item {
                    Item::Open => groups.push(keep.len()),
                    // Notes, pictures and other closed groups belong to
                    // the cell and leave with it.
                    Item::Close => {
                        if let Some(start) = groups.pop() {
                            keep.truncate(start);
                            continue;
                        }
                    },
                    _ if span.start == p.mark.start => continue,
                    _ => {
                        for part in [
                            span.start..span.end.min(text.start),
                            span.start.max(text.end)..span.end,
                        ] {
                            keep.extend_from_slice(source.get(part).unwrap_or_default());
                        }
                        continue;
                    },
                }
                keep.extend_from_slice(source.get(span).ok_or_else(boundary)?);
            }
            return Ok((p.range.clone(), keep));
        }
        let mut keep = controls(&self.package, before, after)?;
        if keep.is_empty()
            && needs_space(source.get(p.range.end))
            && p.range
                .start
                .checked_sub(1)
                .and_then(|i| source.get(i))
                .is_some_and(u8::is_ascii_alphanumeric)
        {
            keep.push(b' ');
        }
        Ok((p.range.clone(), keep))
    }

    /// Read a top-level cell as a document. A read-only view shares the
    /// original font, color and style tables.
    ///
    /// # Errors
    /// Returns an error if the cell cannot be isolated without changing text.
    pub fn cell_document(
        &self,
        key: (usize, usize, usize),
        editable: bool,
    ) -> Result<Package, Error> {
        let (t, r, c) = key;
        let cell = self
            .package
            .tables()
            .get(t)
            .and_then(|t| t.rows().get(r))
            .and_then(|r| r.cells().get(c))
            .ok_or_else(boundary)?;
        if !cell.nested_tables().is_empty() {
            return Err(Error::unsupported_source(
                "this RTF cell contains a nested table. Edit its paragraphs in Word",
            ));
        }
        let p = self.cell_place(key)?;
        let bytes = source_bytes(&self.package)?;
        let mut content = p.prefix(&self.package)?;
        isolate(
            bytes
                .get(p.range.start..p.mark.start)
                .ok_or_else(boundary)?,
            &mut content,
        )?;
        content.extend_from_slice(br"\par ");
        content.extend_from_slice(bytes.get(p.mark.end..p.range.end).ok_or_else(boundary)?);
        content.extend(std::iter::repeat_n(b'}', usize::from(p.edges.open)));
        let doc = if editable {
            self.assemble(&content, None)?
        } else {
            Package::with_tables(
                &[&self.controls[..], super::RESET, &content, b"}"].concat(),
                &self.package,
            )?
        };
        if doc.text().strip_suffix('\n') != Some(cell.text())
            || doc.paragraph_count() != cell.paragraphs().len()
        {
            return Err(boundary());
        }
        Ok(doc)
    }
}

impl Edit {
    /// Publish a cell document against the place from which it was read.
    ///
    /// # Errors
    /// Refuses edits that would change the surrounding document or its grid.
    pub fn commit_cell_document(
        mut self,
        places: &StoryPlaces,
        key: (usize, usize, usize),
        doc: &Package,
    ) -> Result<Commit, Error> {
        if self.operation_count() != 0 || !self.source.same_snapshot(&places.package) {
            return Err(Error::PatchConflict);
        }
        self.ensure_operation_room_for(1)?;
        let p = places.cell_place(key)?;
        let bytes = source_bytes(&places.package)?;
        let (head, content) = body(doc)?;
        let prefix = p.prefix(&self.source)?;
        let content = content.strip_prefix(&prefix[..]).unwrap_or(content);
        let terminated = doc
            .body()
            .paragraphs()
            .last()
            .is_some_and(|p| p.text_range().end < doc.text().len());
        let mut new = restore(
            content,
            bytes.get(p.mark.clone()).ok_or_else(boundary)?,
            terminated,
            properties(&self.source, p.edges.before)?.3,
        )?;
        // An empty cell can start immediately after an undelimited
        // control, including the preceding cell's mark.
        if p.range
            .start
            .checked_sub(1)
            .and_then(|i| bytes.get(i))
            .is_some_and(u8::is_ascii_alphanumeric)
            && needs_space(new.first())
        {
            new.insert(0, b' ');
        }
        for _ in 0..p.edges.open {
            if new.pop() != Some(b'}') {
                return Err(boundary());
            }
        }
        let mut edits = Vec::new();
        if head != bytes.get(..places.head).ok_or_else(boundary)? {
            edits.push((0..places.head, head.to_vec()));
        }
        self.charge_replacement(new.len())?;
        edits.push((p.range.clone(), new));
        ensure_changed_publication_allowed(&self.source)?;
        let publish = |edits: &[(Range<usize>, Vec<u8>)]| -> Result<Package, Error> {
            let out = splice_body_ranges(bytes, edits, self.source.limits())?;
            Package::from_owned_bytes_with_options(out, self.source.options()).map_err(
                |e| match e {
                    crate::Error::MalformedDocument(_)
                    | crate::Error::UnexpectedEof
                    | crate::Error::ParserError(_) => boundary(),
                    e => e.into(),
                },
            )
        };
        let mut next = publish(&edits)?;
        let grid = next.model().text_provenance();
        let edge = grid
            .cell_ordinal(key)
            .and_then(|i| grid.grid.as_deref()?.edges.get(i))
            .ok_or_else(boundary)?;
        let after = properties(&next, edge.after)?;
        let original = properties(&self.source, p.edges.after)?;
        // The next cell can inherit controls from inside this one, even
        // when the previous run group stays open across the cell mark.
        if after != original {
            let reset = controls(&self.source, after, original)?;
            edits.last_mut().ok_or_else(boundary)?.1.extend(reset);
            next = publish(&edits)?;
        }
        crate::edit::destination_splice::verify_cell(
            &self.source,
            &next,
            key,
            if terminated {
                doc.text().strip_suffix('\n').ok_or_else(boundary)?
            } else {
                doc.text()
            },
        )?;
        if !same_source_runs(&self.source, &next) {
            return Err(boundary());
        }
        Ok(Commit::new(self.source, next, 1, Vec::new()))
    }
}

fn needs_space(first: Option<&u8>) -> bool {
    first.is_some_and(|c| c.is_ascii_alphanumeric() || matches!(c, b' ' | b'-'))
}

fn restore(bytes: &[u8], mark: &[u8], terminated: bool, in_table: bool) -> Result<Vec<u8>, Error> {
    let mut out = Vec::new();
    let mut scanner = Scanner { bytes, pos: 0 };
    let mut last = None;
    // Deleting the first paragraph can also delete the only table
    // entry control. Supply it if neither the enclosing state nor the
    // remaining paragraph puts the text in the cell.
    let mut reset = (!in_table).then_some(0);
    let enter = |out: &mut Vec<u8>, at: usize| {
        let control: &[u8] = if at == 0 { br"\intbl " } else { br"\intbl" };
        out.splice(at..at, control.iter().copied());
    };
    while let Some((item, span)) = next_item(&mut scanner) {
        let raw = bytes.get(span.clone()).ok_or_else(boundary)?;
        if let Item::Word { word: (a, b), .. } = item {
            match bytes.get(a..b).ok_or_else(boundary)? {
                b"par" => {
                    if let Some(at) = reset.take() {
                        enter(&mut out, at);
                    }
                    last = Some(out.len()..out.len() + raw.len());
                },
                b"intbl" | b"itap"
                    if out.last() == Some(&b'{') && bytes.get(span.end) == Some(&b'}') =>
                {
                    reset = None;
                    out.pop();
                    scanner.pos += 1;
                    if raw.last().is_some_and(u8::is_ascii_alphanumeric)
                        && needs_space(bytes.get(scanner.pos))
                    {
                        out.extend_from_slice(raw);
                        out.push(b' ');
                        continue;
                    }
                },
                b"pard" => reset = Some(out.len() + br"\pard".len()),
                _ => {},
            }
        }
        out.extend_from_slice(raw);
    }
    if let Some(at) = reset {
        enter(&mut out, at);
    }
    if terminated {
        out.splice(last.ok_or_else(boundary)?, mark.iter().copied());
    } else {
        if out.is_empty() {
            out.extend_from_slice(br"\intbl ");
        }
        out.extend_from_slice(mark);
    }
    Ok(out)
}
