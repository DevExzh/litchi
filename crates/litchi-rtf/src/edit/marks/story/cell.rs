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
        "cannot separate this RTF cell from surrounding table controls. Edit the cell text as a whole or save the table in Word",
    )
}

#[derive(Debug, Clone)]
pub(super) struct Place {
    pub(super) range: Range<usize>,
    pub(super) mark: Range<usize>,
    pub(super) prefix: Range<usize>,
    pub(super) lead: Range<usize>,
    shared: bool,
}

/// Find each cell by the terminator recorded when it was parsed. A Word
/// cell mark can be in its own character group, or share one with the text.
pub(super) fn locate(
    package: &Package,
    source: &super::Source<'_>,
) -> Result<Vec<(CellKey, Place)>, Error> {
    use crate::lexer::{ControlWord as C, Token};
    let mut places = Vec::new();
    let mut cursor = 0;
    for (t, table) in package.tables().iter().enumerate() {
        for (r, row) in table.rows().iter().enumerate() {
            let mut inherited = 0..0;
            let mut continued = false;
            for (c, cell) in row.cells().iter().enumerate() {
                let key = (t, r, c);
                let Some(story) = package.model().text_provenance().cell(key) else {
                    continue;
                };
                let Some(at) = story.terminator else { continue };
                let i = source.spans.partition_point(|s| s.start < at);
                if !matches!(source.tokens.get(i), Some(Token::Control(C::TableCell))) || i < cursor
                {
                    continue;
                }
                let mark = source.spans.get(i).ok_or_else(boundary)?.clone();
                let before = cursor;
                cursor = i + 1;
                if !cell.nested_tables().is_empty() {
                    continue;
                }
                let mut start = before;
                let mut depth = 0;
                let mut reset = None;
                let mut open = None;
                for (j, token) in source.tokens.iter().enumerate().take(i).skip(before) {
                    match token {
                        Token::Control(C::CellX(_) | C::TableRow) => {
                            start = j + 1;
                            depth = 0;
                            reset = None;
                            continued = false;
                        },
                        Token::Control(C::Pard | C::InTable) if depth == 0 && reset.is_none() => {
                            reset = Some(j)
                        },
                        Token::Control(C::Pard) if depth == 0 => reset = Some(j),
                        Token::OpenBrace => {
                            if depth == 0 {
                                open = Some(j);
                            }
                            depth += 1;
                        },
                        Token::CloseBrace if depth == 0 => {
                            start = j + 1;
                            continued = false;
                            reset = None;
                        },
                        Token::CloseBrace => depth -= 1,
                        _ => {},
                    }
                }
                let mut end = i + 1;
                while depth > 0 && matches!(source.tokens.get(end), Some(Token::CloseBrace)) {
                    depth -= 1;
                    end += 1;
                }
                if depth > 1 || (continued && depth != 0) {
                    continue;
                }
                cursor = end;
                let range = source.spans.get(start).ok_or_else(boundary)?.start
                    ..source.spans.get(end - 1).ok_or_else(boundary)?.end;
                if story
                    .text
                    .as_ref()
                    .is_some_and(|s| s.start < range.start || s.end > mark.start)
                {
                    continue;
                }
                let mut last = start;
                while last < i
                    && match source.tokens.get(last) {
                        Some(Token::Text(s)) => s.bytes().all(|c| matches!(c, b'\r' | b'\n')),
                        Some(Token::Control(c)) => {
                            !matches!(c, C::Par | C::Line | C::Tab | C::Unicode(_))
                        },
                        _ => false,
                    }
                    && source.spans.get(last).ok_or_else(boundary)?.start
                        < story.text.as_ref().map_or(at, |s| s.start)
                {
                    last += 1;
                }
                let lead = range.start..source.spans.get(last).ok_or_else(boundary)?.start;
                let prefix = if !lead.is_empty()
                    && matches!(
                        source.tokens.get(start),
                        Some(Token::Control(C::Pard | C::InTable))
                    ) {
                    inherited = lead.clone();
                    0..0
                } else {
                    inherited.clone()
                };
                // Word can leave a run group open across cell marks. Close
                // it only in the temporary document, and carry its opening
                // controls to the next cell.
                let shared = continued || depth == 1;
                if depth == 1 {
                    let Some(group) = open else { continue };
                    let mut stop = group + 1;
                    while stop < i
                        && matches!(source.tokens.get(stop),Some(Token::Control(c)) if c.is_character_formatting())
                    {
                        stop += 1;
                    }
                    inherited = source
                        .spans
                        .get(reset.unwrap_or(group))
                        .ok_or_else(boundary)?
                        .start
                        ..source.spans.get(stop).ok_or_else(boundary)?.start;
                    continued = true;
                }
                places.push((
                    key,
                    Place {
                        range,
                        mark,
                        prefix,
                        lead,
                        shared,
                    },
                ));
            }
        }
    }
    Ok(places)
}

// A paragraph mark inside an ignored destination is not a cell boundary.
// Carry the entire group through both directions without touching its bytes.
fn next_item(scanner: &mut Scanner<'_>) -> Option<(Item, Range<usize>)> {
    let (item, span) = scanner.next()?;
    if item != Item::Open
        || !crate::edit::producer_paragraphs::opens_destination(scanner.bytes.get(span.end..)?)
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
        let p = self.cell_place(key)?;
        let bytes = source_bytes(&self.package)?;
        let mut content = Vec::new();
        isolate(
            bytes.get(p.prefix.clone()).ok_or_else(boundary)?,
            &mut content,
        )?;
        isolate(
            bytes
                .get(p.range.start..p.mark.start)
                .ok_or_else(boundary)?,
            &mut content,
        )?;
        content.extend_from_slice(br"\par ");
        content.extend_from_slice(bytes.get(p.mark.end..p.range.end).ok_or_else(boundary)?);
        if p.shared {
            content.push(b'}');
        }
        let doc = if editable {
            self.assemble(&content, None)?
        } else {
            Package::with_tables(
                &[&self.controls[..], super::RESET, &content, b"}"].concat(),
                &self.package,
            )?
        };
        let (t, r, c) = key;
        let cell = self
            .package
            .tables()
            .get(t)
            .and_then(|t| t.rows().get(r))
            .and_then(|r| r.cells().get(c))
            .ok_or_else(boundary)?;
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
        let mut prefix = Vec::new();
        isolate(
            bytes.get(p.prefix.clone()).ok_or_else(boundary)?,
            &mut prefix,
        )?;
        let changed_prefix = !content.starts_with(&prefix[..]);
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
        )?;
        if p.shared && (changed_prefix || new.pop() != Some(b'}')) {
            return Err(boundary());
        }
        // A cell may set state inherited by its neighbour. If an edit
        // changes those initial controls, keep them outside a fresh scope.
        let original = bytes.get(p.lead.clone()).ok_or_else(boundary)?;
        if changed_prefix || !new.starts_with(original) {
            let inside = overrides(original, &new)?;
            let mut scanner = Scanner {
                bytes: &inside,
                pos: 0,
            };
            let mut depth = 0;
            let mut ended = false;
            while let Some((item, _)) = next_item(&mut scanner) {
                match item {
                    Item::Open => depth += 1,
                    Item::Close => depth -= 1,
                    Item::Word { word: (a, b), .. } if inside.get(a..b) == Some(br"par") => {
                        ended = true
                    },
                    _ => {},
                }
                if ended && depth == 0 {
                    break;
                }
            }
            let (first, remaining) = inside.split_at_checked(scanner.pos).ok_or_else(boundary)?;
            new = [original, b"{", first, b"}", remaining].concat();
        }
        let mut edits = Vec::new();
        if head != bytes.get(..places.head).ok_or_else(boundary)? {
            edits.push((0..places.head, head.to_vec()));
        }
        self.charge_replacement(new.len())?;
        edits.push((p.range.clone(), new));
        ensure_changed_publication_allowed(&self.source)?;
        let out = splice_body_ranges(bytes, &edits, self.source.limits())?;
        let next = Package::from_owned_bytes_with_options(out, self.source.options())?;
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

// The controls before Word's first character group can govern several
// cells. Copy just the new controls into this cell's scope, leaving shared
// formatting and unknown controls in their original positions.
fn overrides(original: &[u8], new: &[u8]) -> Result<Vec<u8>, Error> {
    let mut before = Scanner {
        bytes: original,
        pos: 0,
    };
    let mut after = Scanner { bytes: new, pos: 0 };
    let mut inside = Vec::new();
    let mut current = before.next();
    while let Some((item, range)) = after.next() {
        let raw = new.get(range.clone()).ok_or_else(boundary)?;
        if let Some((_, span)) = &current
            && original.get(span.clone()) == Some(raw)
        {
            current = before.next();
            continue;
        }
        if !matches!(item, Item::Word { .. }) || current.is_none() {
            inside.extend_from_slice(new.get(range.start..).ok_or_else(boundary)?);
            break;
        }
        inside.extend_from_slice(raw);
        // A replacement consumes one original control. An insertion leaves
        // that control in place immediately after the new one.
        if !current.as_ref().is_some_and(|(_, span)| {
            original.get(span.clone()).is_some_and(|old| {
                new.get(range.end..)
                    .is_some_and(|rest| rest.starts_with(old))
            })
        }) {
            current = before.next();
        }
    }
    Ok(inside)
}

fn restore(bytes: &[u8], mark: &[u8], terminated: bool) -> Result<Vec<u8>, Error> {
    let mut out = Vec::new();
    let mut scanner = Scanner { bytes, pos: 0 };
    let mut last = None;
    let mut reset = None;
    while let Some((item, span)) = next_item(&mut scanner) {
        let raw = bytes.get(span.clone()).ok_or_else(boundary)?;
        if let Item::Word { word: (a, b), .. } = item {
            match bytes.get(a..b).ok_or_else(boundary)? {
                b"par" => {
                    if let Some(at) = reset.take() {
                        out.splice(at..at, br"\intbl".iter().copied());
                    }
                    last = Some(out.len()..out.len() + raw.len());
                },
                b"intbl" | b"itap"
                    if out.last() == Some(&b'{') && bytes.get(span.end) == Some(&b'}') =>
                {
                    reset = None;
                    out.pop();
                    scanner.pos += 1;
                },
                b"pard" => reset = Some(out.len() + br"\pard".len()),
                _ => {},
            }
        }
        out.extend_from_slice(raw);
    }
    if let Some(at) = reset {
        out.splice(at..at, br"\intbl".iter().copied());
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
