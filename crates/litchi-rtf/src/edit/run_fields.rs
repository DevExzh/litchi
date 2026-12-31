//! Editing a run next to a field. The scanner skips complete destinations,
//! including the instruction and result, when mapping the editable text.

use super::{Error, OrdinaryRunSource, Package, mapped_run_sources};
use crate::lexer::{ControlWord as C, Token};

pub(super) const CHANGES_TEXT: &str =
    "this edit would change other text or formatting, choose a different run";
pub(super) const CHANGES_PARAGRAPHS: &str =
    "this run edit would change surrounding paragraphs, choose a different run";
pub(super) const UNMAPPED: &str =
    "cannot locate the RTF run boundaries safely, save a new RTF copy in Word and retry";

/// The document has already opened successfully. A failed second decoding
/// or a malformed edit candidate does not mean the source is corrupt.
pub(super) fn uneditable(error: crate::Error) -> Error {
    match error {
        crate::Error::MalformedDocument(_)
        | crate::Error::InvalidStructure(_)
        | crate::Error::InvalidUnicode(_)
        | crate::Error::InvalidControlWord(_)
        | crate::Error::UnexpectedEof
        | crate::Error::LexerError(_)
        | crate::Error::ParserError(_) => Error::unsupported_source(UNMAPPED),
        other => other.into(),
    }
}

pub(super) fn sources(
    source: &Package,
    script_edit: bool,
    boundaries: Option<&mut Vec<usize>>,
) -> Result<Vec<OrdinaryRunSource>, Error> {
    if !script_edit && revises_runs(source) {
        return Err(tracked());
    }
    mapped_run_sources(source, boundaries)
}

/// Whether a change covers ordinary runs, other than marks after tables or in
/// cells and the results of deleted fields.
pub(super) fn revises_runs(package: &Package) -> bool {
    let provenance = package.model().text_provenance();
    let count = package.revisions().len() - provenance.detached_revisions.len();
    if count == 0 {
        return false;
    }
    let mut detached = provenance.detached_revisions.iter().copied().peekable();
    count != provenance.deleted_table_marks.len()
        || package.revisions().iter().enumerate().any(|(i, revision)| {
            detached.next_if_eq(&i).is_none()
                && (revision.revision_type != crate::RevisionType::Deletion
                    || revision.content != "\n")
        })
}

pub(super) const fn tracked() -> Error {
    Error::unsupported_source("resolve tracked changes before editing RTF runs")
}

/// An insertion can shift a revision, but must never become part of it.
/// Check the actual result too, since even a paragraph mark can be revised.
pub(super) fn verify_revisions(source: &Package, next: &Package) -> Result<(), Error> {
    let (before, after) = (source.revisions(), next.revisions());
    if before.len() != after.len() {
        return Err(tracked());
    }
    if before.iter().zip(after).all(|(a, b)| same_revision(a, b)) {
        return Ok(());
    }
    // A deleted field moves with its paragraph and a cell with its table,
    // also past other revisions. Those must keep their order.
    let split = |package: &Package| {
        let mut detached = package
            .model()
            .text_provenance()
            .detached_revisions
            .iter()
            .copied()
            .peekable();
        let (mut inside, outside): (Vec<_>, Vec<_>) =
            (0..package.revisions().len()).partition(|index| detached.next_if_eq(index).is_some());
        inside.sort_by_key(|&index| {
            package
                .revisions()
                .get(index)
                .map(|r| (r.content.clone(), r.id, r.date.clone()))
        });
        inside.extend(outside);
        inside
    };
    let same = split(source).into_iter().zip(split(next)).all(|(a, b)| {
        before
            .get(a)
            .zip(after.get(b))
            .is_some_and(|(a, b)| same_revision(a, b))
    });
    if same { Ok(()) } else { Err(tracked()) }
}

pub(super) fn same_revision(a: &crate::Revision<'_>, b: &crate::Revision<'_>) -> bool {
    a.revision_type == b.revision_type
        && a.id == b.id
        && a.author == b.author
        && a.date == b.date
        && a.content == b.content
}

/// Table membership is inherited by formatting groups. Row definitions
/// alone do not put text in a cell. The reader enters one on \intbl or
/// a nested table level and restores body text on \pard.
#[derive(Clone, Copy, Default)]
pub(super) struct CellScope {
    in_table: bool,
    nested: bool,
}

impl CellScope {
    pub(super) fn skip(&mut self, token: &Token<'_>) -> bool {
        match token {
            Token::Control(C::Pard) => *self = Self::default(),
            Token::Control(C::InTable) => self.in_table = true,
            Token::Control(C::TableNestingLevel(level)) => self.nested = level.unwrap_or(1) >= 2,
            _ => {},
        }
        self.in_table || self.nested
    }
}

/// The byte offset of each run within the story, including intervening
/// line breaks, which take a byte but have no run ordinal.
pub(super) fn positions(
    p: crate::text::Paragraph<'_>,
) -> impl Iterator<Item = (usize, crate::text::Run<'_>)> {
    let mut at = p.text_range().start;
    p.inlines().filter_map(move |item| match item {
        crate::text::Inline::Text(run) => {
            let start = at;
            at += run.text().len();
            Some((start, run))
        },
        crate::text::Inline::Break(_) => {
            at += 1;
            None
        },
    })
}

pub(super) fn verify(before: &Package, after: &Package) -> Result<(), Error> {
    if !before.revisions().is_empty() && !revises_runs(before) {
        verify_revisions(before, after)?;
    }
    // Replacing earlier text can move a field. Its instruction, cached
    // result (including nested fields), status and owner must be unchanged.
    if before.fields().len() != after.fields().len()
        || before.fields().iter().zip(after.fields()).any(|(a, b)| {
            a.instruction != b.instruction
                || a.result != b.result
                || a.status != b.status
                || a.owner != b.owner
                || a.result_events != b.result_events
                || a.shapes != b.shapes
                || a.shape_groups != b.shape_groups
        })
    {
        return Err(Error::unsupported_source(
            "the RTF run overlaps a field destination",
        ));
    }
    Ok(())
}

/// A visible run can belong to a destination. Count its text for addressing,
/// but never replace the destination or insert body text into it.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(super) enum Protection {
    #[default]
    None,
    FieldResult,
    TableBoundary,
    WholeEntry,
    InsideEntry,
}

pub(super) const IN_ENTRY: &str =
    "choose a body run outside the RTF index or table of contents entry";

impl Protection {
    pub(super) fn check(self, replace: bool) -> Result<(), Error> {
        match self {
            Self::None => Ok(()),
            Self::FieldResult => Err(Error::unsupported_source(
                "the RTF run contains a detached field result",
            )),
            Self::WholeEntry | Self::TableBoundary if !replace => Ok(()),
            Self::TableBoundary => Err(blocked_text(
                "the run crosses a stray table boundary, repair the table in Word first",
            )),
            Self::WholeEntry | Self::InsideEntry => Err(blocked_text(IN_ENTRY)),
        }
    }
}

fn blocked_text(reason: &'static str) -> Error {
    Error::Refused(super::Refusal::new(
        super::RefusalKind::UnsupportedContent,
        "text",
        reason,
    ))
}

#[derive(Clone, Copy, Default)]
pub(super) struct Scope {
    pub(super) protection: Protection,
    pub(super) navigation: bool,
    pub(super) hidden: bool,
}

pub(super) fn entry(control: &C<'_>) -> bool {
    matches!(
        control,
        C::IndexEntry
            | C::TableOfContentsEntry
            | C::TableOfContentsEntryNoPage
            | C::IndexReplacementText
            | C::IndexBookmarkRange
    )
}

impl Scope {
    pub(super) fn skip_group(
        &mut self,
        tokens: &[Token<'_>],
        open: usize,
        after: Option<&[u8]>,
    ) -> bool {
        match tokens.get(open + 1) {
            Some(Token::Control(C::FieldResult)) => self.protection = Protection::FieldResult,
            Some(Token::Control(
                C::IndexEntry | C::TableOfContentsEntry | C::TableOfContentsEntryNoPage,
            )) => {
                self.navigation = true;
                self.protection = Protection::InsideEntry;
            },
            // Only subdestinations of an index entry are page references.
            Some(Token::Control(C::IndexReplacementText | C::IndexBookmarkRange))
                if self.navigation =>
            {
                return true;
            },
            Some(Token::Control(C::IndexReplacementText | C::IndexBookmarkRange)) => {
                self.protection = Protection::InsideEntry;
            },
            // Unstarred versions are ordinary text to the reader.
            Some(Token::Control(C::BookmarkStart | C::BookmarkEnd | C::AnnotationInitials)) => {},
            // A space or tab before the control word is ordinary text.
            Some(Token::Text(_)) => {},
            _ => {
                return super::ordinary_run_group_is_destination(tokens, open)
                    || super::marks::inline::holds_no_text(after);
            },
        }
        false
    }

    pub(super) fn control(&mut self, control: &C<'_>, grouped: bool) {
        match control {
            C::Hidden(on) => self.hidden = *on,
            C::Plain => self.hidden = false,
            // An entry after a formatting prefix is read as ordinary text.
            c if grouped && entry(c) => self.protection = Protection::InsideEntry,
            _ => {},
        }
    }

    /// A group holding one run can be formatted or used as an insertion
    /// boundary from outside, without touching even its nested controls.
    pub(super) fn close(
        self,
        parent: Self,
        range: std::ops::Range<usize>,
        runs: &mut [OrdinaryRunSource],
    ) {
        if self.protection == Protection::InsideEntry
            && parent.protection == Protection::None
            && let [run] = runs
            && run.protection == Protection::InsideEntry
            && range.start <= run.source.start
            && run.source.end <= range.end
        {
            run.source = range;
            run.protection = Protection::WholeEntry;
        }
    }
}

/// A token of adjacent hex escapes carries one Latin-1 scalar per escape.
/// Its decoded UTF-8 length is unrelated to the source boundary.
pub(super) fn fallback_prefix(raw: &[u8], count: usize, decoded: usize) -> Result<usize, Error> {
    let raw_start = raw.len() - raw.trim_ascii_start().len();
    if raw.get(raw_start..).is_some_and(|s| s.starts_with(br"\'")) {
        let mut end = raw_start;
        for _ in 0..count {
            if !raw.get(end..end + 4).is_some_and(|part| {
                part.strip_prefix(br"\'")
                    .is_some_and(|digits| digits.iter().all(u8::is_ascii_hexdigit))
            }) {
                return Err(Error::unsupported_source("ambiguous RTF Unicode fallback"));
            }
            end += 4;
        }
        return Ok(end);
    }
    let leading = raw
        .iter()
        .take_while(|b| matches!(b, b'\r' | b'\n'))
        .count();
    Ok(leading + decoded)
}
