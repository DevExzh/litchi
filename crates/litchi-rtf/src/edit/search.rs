//! Exact-source substitutions in tables, drawings and other stories.

use super::{
    Commit, Edit, Error, Package, RunTextReplacement, byte_offsets,
    destination_splice::encode_text, ensure_changed_publication_allowed, run_fields, run_transport,
    same_source_runs, splice_body_ranges,
};
use crate::model::provenance::search::{Capture, TextLocation};

/// A snapshot's searchable text outside its body runs. The ranges belong to
/// the parser that decoded the text, including Unicode fallback bytes.
pub struct DestinationText {
    source: Package,
    capture: Capture,
}

impl DestinationText {
    /// Collect destination text only for a substitution. An ordinary open,
    /// query or dump does not retain this index.
    ///
    /// # Errors
    /// Requires the original RTF transport and a successful source parse.
    pub fn new(source: &Package) -> Result<Self, Error> {
        let mut options = source.options();
        options.search = true;
        let bytes = source.source_bytes().ok_or(Error::PatchConflict)?;
        let mut tree = crate::raw::Tree::parse_transport(bytes, options, None, None)?;
        Ok(Self {
            source: source.clone(),
            capture: tree.take_search(),
        })
    }

    /// The run range of an inner cell including its descendants.
    ///
    /// # Errors
    /// Refuses a missing or ambiguous cell terminator.
    pub fn nested_cell(
        &self,
        path: &crate::TableCellPath,
    ) -> Result<std::ops::Range<usize>, Error> {
        let missing = || {
            Error::unsupported_source("cannot locate this inner cell. Save the table in Word first")
        };
        let mark = super::table::inner::story(&self.source, path)
            .and_then(|s| s.terminator)
            .ok_or_else(missing)?;
        let cells = &self.capture.nested;
        let i = cells
            .binary_search_by_key(&mark, |c| c.0)
            .map_err(|_| missing())?;
        Ok(cells.get(i).ok_or_else(missing)?.1.clone())
    }

    /// Source-ordered runs. Matches may span adjacent runs of the same group.
    pub fn runs(&self) -> impl ExactSizeIterator<Item = (TextLocation, usize, &str)> {
        self.capture.spans.iter().map(|s| {
            (
                s.location,
                s.group,
                self.capture.text.get(s.text.clone()).unwrap_or_default(),
            )
        })
    }
}

impl Edit {
    /// Replace selected destination runs and ordinary body runs atomically.
    /// Indices are zero-based positions in [DestinationText::runs], in source order.
    ///
    /// # Errors
    /// Refuses a different snapshot, invalid positions, conflicting edits,
    /// replacement limit violations or text that would not read back.
    pub fn commit_substitutions(
        self,
        text: &DestinationText,
        changes: &[(usize, String)],
        body: &[RunTextReplacement],
    ) -> Result<Commit, Error> {
        if !self.source.same_snapshot(&text.source) || self.operation_count() != 0 {
            return Err(Error::PatchConflict);
        }
        if self.framed() {
            return self.edit_frame(&mut |edit| edit.substitute(&text.capture, changes, body));
        }
        self.substitute(&text.capture, changes, body)
    }

    fn substitute(
        mut self,
        capture: &Capture,
        changes: &[(usize, String)],
        body: &[RunTextReplacement],
    ) -> Result<Commit, Error> {
        let count = changes.len().saturating_add(body.len());
        self.ensure_operation_room_for(count)?;
        ensure_changed_publication_allowed(&self.source)?;
        let mut edits = Vec::new();
        let mut expected = String::new();
        let mut updates = changes.iter().peekable();
        let mut index = 0;
        // A Unicode escape and text left after its fallback can supply
        // separate runs from the same source tokens. Rewrite them together.
        for spans in capture.spans.chunk_by(|a, b| a.source == b.source) {
            let offset = expected.len();
            let mut changed = false;
            for span in spans {
                let original = capture
                    .text
                    .get(span.text.clone())
                    .ok_or(Error::PatchConflict)?;
                if let Some((_, new)) = updates.next_if(|(at, _)| *at == index) {
                    self.charge_replacement(new.len())?;
                    expected.push_str(new);
                    changed |= new != original;
                } else {
                    expected.push_str(original);
                }
                index += 1;
            }
            if !changed {
                continue;
            }
            let span = spans.first().ok_or(Error::PatchConflict)?;
            if span.revised {
                return Err(run_fields::tracked());
            }
            let mut encoded = vec![b'{'];
            encode_text(
                expected.get(offset..).ok_or(Error::PatchConflict)?,
                false,
                &mut encoded,
            )?;
            encoded.push(b'}');
            if let Ok(i) = capture
                .copies
                .binary_search_by_key(&span.source.start, |c| c.0)
            {
                let copy = capture
                    .copies
                    .get(i)
                    .and_then(|c| c.1.clone())
                    .ok_or_else(|| {
                        Error::unsupported_source(
                            "the shape and its legacy text box differ. Update both in Word",
                        )
                    })?;
                edits.push((copy, encoded.clone()));
            }
            edits.push((span.source.clone(), encoded));
        }
        if updates.next().is_some() {
            return Err(Error::PatchConflict);
        }
        let bytes = self.source.source_bytes().ok_or(Error::PatchConflict)?;
        if !capture.copies.is_empty() {
            litchi_core::private::sort_by_key(&mut edits, |e| e.0.start);
        }
        if let Some(view) = run_transport(bytes)? {
            byte_offsets(
                &view,
                edits
                    .iter_mut()
                    .flat_map(|(r, _)| [&mut r.start, &mut r.end]),
            )?;
        }
        let output = splice_body_ranges(bytes, &edits, self.source.limits())?;
        let mut options = self.source.options();
        options.search = true;
        let mut tree = crate::raw::Tree::from_owned_bytes(output, options)?;
        let actual = tree.take_search();
        let next = Package::from_model(tree, self.source.options());
        if actual.text != expected
            || !same_source_runs(&self.source, &next)
            || next.tables().len() != self.source.tables().len()
            || next.notes().len() != self.source.notes().len()
            || next.sections().len() != self.source.sections().len()
            || next
                .sections()
                .iter()
                .zip(self.source.sections())
                .any(|(a, b)| a.headers_footers.len() != b.headers_footers.len())
            || next.shapes().len() != self.source.shapes().len()
            || next.raw().shape_groups().len() != self.source.raw().shape_groups().len()
            || next.raw().legacy_text_boxes().len() != self.source.raw().legacy_text_boxes().len()
            || next.pictures() != self.source.pictures()
            || next.objects().len() != self.source.objects().len()
            || next.annotations().len() != self.source.annotations().len()
            || next.opaque().len() != self.source.opaque().len()
        {
            return Err(Error::unsupported_source(
                "the RTF replacement would change text outside the match. Edit the runs separately",
            ));
        }
        run_fields::verify(&self.source, &next)?;
        run_fields::verify_revisions(&self.source, &next)?;
        let before = self.source;
        self.source = next;
        if !body.is_empty() {
            self.replace_body_run_texts(body)?;
        }
        Ok(Commit::new(
            before,
            self.commit()?.into_package(),
            count,
            Vec::new(),
        ))
    }
}
