//! Find tracked changes that a review leaves alone, and where they are.
use super::{RevisionKind as Kind, changes::Role};
use crate::edit::ReviewAction;
use crate::lexer::{ControlWord as C, Lexer, Token};
use std::borrow::Cow;

/// Where a change outside [`crate::Package::tracked_changes`] is stored.
#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
#[non_exhaustive]
pub enum ChangePlace {
    /// A hyperlink.
    Link,
    /// Any other field.
    Field,
    /// A native equation.
    Equation,
    /// A shape or text box.
    TextBox,
    /// The displayed result of an embedded object.
    Object,
    /// A comment.
    Comment,
    /// The properties of a paragraph.
    ParagraphFormat,
    /// The properties of a table row or cell.
    TableFormat,
    /// Any other text.
    Other,
}

/// A tracked change that needs a review in Word.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct UnlistedChange {
    /// The operation recorded by the author.
    pub kind: Kind,
    /// Zero-based index in the revision-author table, if supplied.
    pub author: Option<i32>,
    /// The content that holds the change.
    pub place: ChangePlace,
}

/// Every control that can record a change. A longer word such as
/// `\revisions` only costs an unneeded scan.
const MARKS: &[&[u8]] = &[
    b"cldel",
    b"clins",
    b"clmrgd",
    b"deleted",
    b"mvf",
    b"mvt",
    b"oldcprops",
    b"oldpprops",
    b"oldtprops",
    b"revised",
];

/// Destinations that Word generates or that repeat visible text. Word does
/// not list section properties read from RTF.
const COPIES: &[&str] = &[
    "listtext",
    "mmathPict",
    "nonshppict",
    "oldsprops",
    "pntext",
    "shprslt",
    "stylesheet",
];

#[derive(Clone, Copy, Default)]
struct Scope {
    place: Option<ChangePlace>,
    /// The outermost object, which separates changes of the same author.
    object: usize,
    inserted: bool,
    deleted: bool,
    skipped: bool,
    inner_row: bool,
    format_author: Option<i32>,
}

#[derive(Default)]
struct Scan {
    found: Vec<UnlistedChange>,
    /// The object and date of the last text change, while no other text follows.
    last: Option<(usize, Option<i32>)>,
    /// A text change whose author and date are still being read.
    open: Option<(UnlistedChange, usize, Option<i32>)>,
    /// Changes found before the properties of the current row.
    row: Option<usize>,
}

impl Scan {
    fn close(&mut self) {
        let Some((change, object, date)) = self.open.take() else {
            return;
        };
        // Word splits one change into several runs.
        if self.last != Some((object, date)) || self.found.last() != Some(&change) {
            self.found.push(change);
        }
        self.last = Some((object, date));
    }

    /// Word writes the properties of a row before and after its cells.
    fn start_row(&mut self) {
        self.close();
        if let Some(start) = self.row {
            let mut index = 0;
            self.found.retain(|change| {
                index += 1;
                index <= start || change.place != ChangePlace::TableFormat
            });
        }
        self.row = Some(self.found.len());
    }
}

impl crate::Package {
    /// Tracked changes missing from [`Self::tracked_changes`], for example in
    /// comments and table properties, and those that need Word
    /// ([`TrackedChange::needs_word`](super::TrackedChange::needs_word)). The source is read again
    /// only if it still contains a control that marks a change.
    ///
    /// # Errors
    /// Returns an error if the retained source cannot be decoded.
    pub fn unlisted_changes(&self) -> crate::Result<Vec<UnlistedChange>> {
        let Some(bytes) = self.source_bytes() else {
            return Ok(Vec::new());
        };
        let bytes = if crate::compressed::is_compressed_rtf(bytes) {
            let limits =
                crate::compressed::DecompressionLimits::new(self.limits().max_decompressed_bytes());
            Cow::Owned(crate::compressed::decompress(bytes, limits)?)
        } else {
            Cow::Borrowed(bytes)
        };
        if !bytes
            .split(|b| *b == b'\\')
            .any(|word| MARKS.iter().any(|mark| word.starts_with(mark)))
        {
            return Ok(Vec::new());
        }
        let view;
        let input = match std::str::from_utf8(&bytes) {
            Ok(text) if text.is_ascii() => text,
            _ => {
                view = crate::document::Tree::decode_latin1_transport(&bytes)?;
                &view
            },
        };
        self.scan_unlisted(input)
    }

    fn scan_unlisted(&self, input: &str) -> crate::Result<Vec<UnlistedChange>> {
        let mut listed = Vec::new();
        if let Some(t) = &self.model().text_provenance().tracking {
            listed.extend_from_slice(&t.unchanged);
            listed.extend(
                t.parts
                    .iter()
                    .filter(|part| matches!(part.role, Role::Mark | Role::Previous))
                    .filter(|part| {
                        !t.changes
                            .get(part.owner as usize)
                            .is_some_and(|c| c.needs_word(ReviewAction::Reject))
                    })
                    .map(|part| part.bytes.clone()),
            );
        }
        listed.sort_unstable_by_key(|range| range.start);
        let mut listed = listed.into_iter().peekable();

        let arena = bumpalo::Bump::new();
        let mut lexer = Lexer::new_with_limits(input, &arena, self.limits())
            .for_document(self.options().leniency_value());
        let (tokens, spans) = lexer.tokenize_with_spans()?;
        let word = |i: usize| {
            let word = input.get(spans.get(i)?.clone())?.trim_ascii();
            Some(
                word.strip_prefix('\\')?
                    .trim_end_matches(|c: char| c.is_ascii_digit() || c == '-'),
            )
        };
        let (mut stack, mut scope, mut scan) = (Vec::new(), Scope::default(), Scan::default());
        for (i, (token, span)) in tokens.iter().zip(&spans).enumerate() {
            while listed.next_if(|range| range.end <= span.start).is_some() {}
            let is_listed = listed
                .peek()
                .is_some_and(|range| range.start <= span.start && span.end <= range.end);
            match token {
                Token::OpenBrace => {
                    stack.push(scope);
                    let starred = matches!(
                        tokens.get(i + 1),
                        Some(Token::Control(C::IgnorableDestination))
                    );
                    let Some(name) = word(i + 1 + usize::from(starred)) else {
                        continue;
                    };
                    if let Some(place) = place(name, tokens.get(i + 1..).unwrap_or_default()) {
                        if scope.place.is_none() {
                            scope.object = i;
                        }
                        scope.place = Some(place);
                    }
                    let format = match name {
                        "oldcprops" => Some(ChangePlace::Other),
                        "oldpprops" => Some(ChangePlace::ParagraphFormat),
                        "oldtprops" => Some(ChangePlace::TableFormat),
                        _ => None,
                    };
                    if let Some(place) = format
                        && !is_listed
                        && !scope.skipped
                    {
                        scan.close();
                        scan.found.push(UnlistedChange {
                            kind: Kind::FormatChange,
                            author: scope.format_author,
                            place: scope.place.unwrap_or(place),
                        });
                        scan.last = None;
                    }
                    scope.inner_row |= name == "nesttableprops";
                    scope.skipped |= format.is_some() || COPIES.contains(&name);
                },
                Token::CloseBrace => {
                    scan.close();
                    scope = stack.pop().unwrap_or_default();
                },
                _ if scope.skipped => {},
                Token::Text(text) if !text.is_empty() => {
                    scan.close();
                    if !scope.inserted && !scope.deleted {
                        scan.last = None;
                    }
                },
                Token::Control(control) => {
                    let mut begin = |kind| {
                        scan.close();
                        let place = scope.place.unwrap_or(ChangePlace::Other);
                        let change = UnlistedChange {
                            kind,
                            author: None,
                            place,
                        };
                        scan.open = Some((change, scope.object, None));
                    };
                    match control {
                        C::Revised(on) => {
                            if *on && !scope.inserted && !is_listed {
                                begin(Kind::Insertion);
                            }
                            scope.inserted = *on;
                        },
                        C::Unknown("mvt", _) => {
                            if !scope.inserted && !is_listed {
                                begin(Kind::MovedTo);
                            }
                            scope.inserted = true;
                        },
                        C::Deleted(on) => {
                            if *on && !scope.deleted && !is_listed {
                                begin(if word(i) == Some("mvf") {
                                    Kind::MovedFrom
                                } else {
                                    Kind::Deletion
                                });
                            }
                            scope.deleted = *on;
                        },
                        C::RevisionAuthor(n)
                        | C::DeletedRevisionAuthor(n)
                        | C::Unknown("mvauth", Some(n)) => {
                            if let Some((change, ..)) = &mut scan.open {
                                change.author = Some(*n);
                            }
                        },
                        C::RevisionDate(n)
                        | C::DeletedRevisionDate(n)
                        | C::Unknown("mvdate", Some(n)) => {
                            if let Some((.., date)) = &mut scan.open {
                                *date = Some(*n);
                            }
                        },
                        C::ParagraphRevisionAuthor(n)
                        | C::TableRowRevisionAuthor(n)
                        | C::Unknown("crauth", Some(n)) => scope.format_author = Some(*n),
                        C::TableRowDefaults if !scope.inner_row => scan.start_row(),
                        C::TableRow => scan.row = None,
                        C::CellRevisionMark(kind) => {
                            scan.close();
                            scan.found.push(UnlistedChange {
                                kind: match kind {
                                    crate::CellRevisionKind::Inserted => Kind::Insertion,
                                    crate::CellRevisionKind::Deleted => Kind::Deletion,
                                    crate::CellRevisionKind::MergeDeleted => Kind::FormatChange,
                                },
                                author: None,
                                place: ChangePlace::TableFormat,
                            });
                            scan.last = None;
                        },
                        C::CellRevisionAuthor(_, n) => {
                            if let Some(change) = scan.found.last_mut()
                                && change.place == ChangePlace::TableFormat
                            {
                                change.author = Some(*n);
                            }
                        },
                        _ => {},
                    }
                },
                _ => {},
            }
        }
        scan.close();
        Ok(scan.found)
    }
}

/// The kind of object a destination starts. Its first tokens tell a link
/// from another field.
fn place(name: &str, tokens: &[Token<'_>]) -> Option<ChangePlace> {
    Some(match name {
        "field" => {
            let instruction = tokens
                .iter()
                .skip_while(|t| !matches!(t, Token::Control(C::FieldInstruction)))
                .find_map(|t| match t {
                    Token::Text(text) if !text.trim_ascii().is_empty() => Some(text.trim_ascii()),
                    _ => None,
                })?;
            if instruction
                .get(..9)
                .is_some_and(|name| name.eq_ignore_ascii_case("HYPERLINK"))
            {
                ChangePlace::Link
            } else {
                ChangePlace::Field
            }
        },
        "mmath" | "moMath" => ChangePlace::Equation,
        "do" | "shp" | "shpgrp" => ChangePlace::TextBox,
        "object" => ChangePlace::Object,
        "annotation" => ChangePlace::Comment,
        _ => return None,
    })
}
