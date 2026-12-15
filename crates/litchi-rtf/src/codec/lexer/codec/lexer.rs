use super::model::Token;

use crate::codec::limits::SourceLimits;
use bumpalo::Bump;
use std::mem::size_of;
use std::ops::Range;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum BinaryDestination {
    /// A `binN` payload whose destination has not been identified yet.
    Generic,
    /// A payload in a `pict` group.
    Picture,
    /// A payload in an `object`/`objdata` group.
    Object,
}

/// RTF Lexer using arena allocation.
pub(crate) struct Lexer<'a> {
    /// Source input
    pub(super) input: &'a str,
    /// Remaining original bytes and the corresponding UTF-8 offset in the
    /// one-scalar-per-byte view, advanced after each binary payload.
    pub(super) transport: Option<(&'a [u8], usize)>,
    /// Current position in bytes
    pub(in crate::codec::lexer) pos: usize,
    /// Arena allocator for temporary strings
    pub(super) arena: &'a Bump,
    /// Finite token and binary-payload ceilings.
    pub(super) limits: SourceLimits,
    /// Aggregate bytes claimed by accepted `binN` payloads.
    pub(super) total_binary_bytes: usize,
    root_cell_bytes: usize,
    /// Destination markers for open groups.  Keeping this small and bounded
    /// lets the lexer reject a destination payload before copying it into the
    /// arena while preserving the ordinary generic binary ceiling elsewhere.
    pub(super) binary_destinations: Vec<BinaryDestination>,
    /// Repairs applied while tokenizing.
    pub(super) tolerance: crate::leniency::ToleranceReport,
    /// Repair posture for opt-in lexical repairs.
    pub(super) leniency: crate::leniency::Leniency,
    /// Whether the input is a complete document whose root group ends the
    /// token stream, rather than a fragment of one.
    document: bool,
}

impl<'a> Lexer<'a> {
    /// Create a new lexer.
    #[cfg(test)]
    #[inline]
    pub(crate) fn new(input: &'a str, arena: &'a Bump) -> Self {
        Self::new_with_limits(input, arena, SourceLimits::default())
    }

    /// Create a lexer with an explicit finite resource profile.
    #[inline]
    pub(crate) fn new_with_limits(input: &'a str, arena: &'a Bump, limits: SourceLimits) -> Self {
        Self {
            input,
            transport: None,
            pos: 0,
            arena,
            limits,
            total_binary_bytes: 0,
            root_cell_bytes: 0,
            binary_destinations: Vec::with_capacity(crate::codec::parser::MAX_GROUP_NESTING_DEPTH),
            tolerance: crate::leniency::ToleranceReport::default(),
            leniency: crate::leniency::Leniency::Strict,
            document: false,
        }
    }

    /// Supply the bytes used to build this lexer's Latin-1 view. Lexers
    /// over arbitrary strings must validate each binary character instead.
    pub(crate) fn with_latin1_transport(mut self, bytes: &'a [u8]) -> Self {
        self.transport = Some((bytes, 0));
        self
    }

    /// Apply `leniency`'s opt-in lexical repairs to a document fragment or a
    /// complete source that is not tokenized as one root group.
    pub(crate) fn with_leniency(mut self, leniency: crate::leniency::Leniency) -> Self {
        self.leniency = leniency;
        self
    }

    /// Tokenize a complete document under `leniency`.
    ///
    /// Reading stops at the root group's closing brace, as Word and
    /// LibreOffice stop; anything but whitespace or NUL padding after it is
    /// ignored and recorded as
    /// [`SyntaxDefect::TrailingContentAfterRoot`](crate::leniency::SyntaxDefect::TrailingContentAfterRoot).
    /// Groups still open at end of input are closed when `leniency` allows.
    pub(crate) fn for_document(mut self, leniency: crate::leniency::Leniency) -> Self {
        self.leniency = leniency;
        self.document = true;
        self
    }

    /// Move out the repairs applied while tokenizing.
    pub(crate) fn take_tolerance_report(&mut self) -> crate::leniency::ToleranceReport {
        std::mem::take(&mut self.tolerance)
    }

    /// Return the hard destination ceiling that applies before a `binN`
    /// payload is copied.  Generic binary destinations retain the caller's
    /// configured limit; pictures and objects use their model/writer ceiling.
    pub(super) fn binary_destination_limit(&self) -> usize {
        let mut index = self.binary_destinations.len();
        while index > 0 {
            index -= 1;
            match self.binary_destinations.get(index).copied() {
                Some(BinaryDestination::Picture) => {
                    return self
                        .limits
                        .max_binary_bytes()
                        .min(crate::picture::MAX_PICTURE_WRITE_BYTES);
                },
                Some(BinaryDestination::Object) => {
                    return self
                        .limits
                        .max_binary_bytes()
                        .min(crate::object::MAX_OBJECT_DATA_BYTES);
                },
                Some(BinaryDestination::Generic) => {},
                None => {},
            }
        }
        self.limits.max_binary_bytes()
    }

    pub(super) fn observe_group_token(&mut self, token: &Token<'a>) -> crate::Result<()> {
        match token {
            Token::OpenBrace => {
                // Check before growing the destination stack. Editing
                // fragments keep the existing malformed-source diagnostic.
                // Whole documents report the measured resource limit.
                if let Err(limit) =
                    crate::codec::parser::check_group_depth(self.binary_destinations.len() + 1)
                {
                    return Err(if self.document {
                        limit
                    } else {
                        crate::Error::MalformedDocument(
                            "RTF group nesting depth exceeds the safety limit".to_owned(),
                        )
                    });
                }
                self.binary_destinations.try_reserve(1).map_err(|_err| {
                    crate::Error::AllocationFailed {
                        resource: "lexer destination stack",
                        requested: self.binary_destinations.len().saturating_add(1),
                    }
                })?;
                self.binary_destinations.push(BinaryDestination::Generic);
            },
            Token::CloseBrace => {
                self.binary_destinations.pop();
            },
            // Root-level cell terminators belong to the body. Check these
            // before collecting the token stream; the parser accounts for
            // grouped, nested and implicit cells when they are materialized.
            Token::Control(crate::codec::lexer::ControlWord::TableCell)
                if self.document && self.binary_destinations.len() == 1 =>
            {
                self.root_cell_bytes = crate::table::charge_table_bytes(
                    self.root_cell_bytes,
                    size_of::<crate::Cell<'_>>() + size_of::<crate::CellParagraph>(),
                )?;
            },
            Token::Control(crate::codec::lexer::ControlWord::Picture) => {
                if let Some(destination) = self.binary_destinations.last_mut() {
                    *destination = BinaryDestination::Picture;
                }
            },
            Token::Control(crate::codec::lexer::ControlWord::Object)
            | Token::Control(crate::codec::lexer::ControlWord::ObjectData) => {
                if let Some(destination) = self.binary_destinations.last_mut() {
                    *destination = BinaryDestination::Object;
                }
            },
            _ => {},
        }
        Ok(())
    }

    /// Tokenize the entire input.
    #[cfg(test)]
    pub(crate) fn tokenize(&mut self) -> crate::Result<Vec<Token<'a>>> {
        self.tokenize_with_spans().map(|(tokens, _)| tokens)
    }

    /// Tokenize while retaining exact source ranges for lossless syntax nodes.
    pub(crate) fn tokenize_with_spans(
        &mut self,
    ) -> crate::Result<(Vec<Token<'a>>, Vec<Range<usize>>)> {
        let mut tokens = Vec::new();
        let mut spans = Vec::new();
        let mut opened_root = false;

        while self.pos < self.input.len() {
            let observed = tokens.len().saturating_add(1);
            if observed > self.limits.max_events() {
                return Err(crate::Error::Limit {
                    kind: crate::SourceLimitKind::Events,
                    observed,
                    maximum: self.limits.max_events(),
                });
            }
            // `Vec::try_reserve` grows geometrically, so calling it for every
            // token only repeats the capacity check on the hot path. Keep the
            // same fallible growth and diagnostics, but ask for capacity only
            // when the next push would actually need it.
            if tokens.len() == tokens.capacity() {
                tokens
                    .try_reserve(1)
                    .map_err(|_err| crate::Error::AllocationFailed {
                        resource: "lexer tokens",
                        requested: observed.saturating_mul(size_of::<Token<'a>>()),
                    })?;
            }
            if spans.len() == spans.capacity() {
                spans
                    .try_reserve(1)
                    .map_err(|_err| crate::Error::AllocationFailed {
                        resource: "lexer token spans",
                        requested: observed.saturating_mul(size_of::<Range<usize>>()),
                    })?;
            }
            let start = self.pos;
            let token = self.next_token()?;
            self.observe_group_token(&token)?;
            let end = self.pos;
            let closes_root = opened_root
                && matches!(token, Token::CloseBrace)
                && self.binary_destinations.is_empty();
            opened_root |= matches!(token, Token::OpenBrace);
            tokens.push(token);
            spans.push(start..end);
            if self.document && closes_root {
                self.ignore_content_after_root();
                break;
            }
        }

        if self.document && self.leniency.tolerates_unclosed_groups() {
            self.close_unclosed_groups(&mut tokens, &mut spans)?;
        }

        Ok((tokens, spans))
    }

    /// Stop at the root group's closing brace, recording any content other
    /// than whitespace or NUL padding that follows it.
    fn ignore_content_after_root(&mut self) {
        let trailing = self
            .input
            .get(self.pos..)
            .unwrap_or_default()
            .char_indices()
            .find(|(_, character)| *character != '\0' && !character.is_whitespace());
        if let Some((offset, _)) = trailing {
            self.tolerance.record(
                crate::leniency::SyntaxDefect::TrailingContentAfterRoot,
                self.pos.saturating_add(offset),
            );
        }
        self.pos = self.input.len();
    }

    /// Close every group still open at end of input with a zero-width
    /// closing brace, recording one repair per group.
    fn close_unclosed_groups(
        &mut self,
        tokens: &mut Vec<Token<'a>>,
        spans: &mut Vec<Range<usize>>,
    ) -> crate::Result<()> {
        let open = self.binary_destinations.len();
        if open == 0 {
            return Ok(());
        }
        let observed = tokens.len().saturating_add(open);
        if observed > self.limits.max_events() {
            return Err(crate::Error::Limit {
                kind: crate::SourceLimitKind::Events,
                observed,
                maximum: self.limits.max_events(),
            });
        }
        let allocation_failed = |_err| crate::Error::AllocationFailed {
            resource: "lexer tokens",
            requested: observed.saturating_mul(size_of::<Token<'a>>()),
        };
        tokens.try_reserve(open).map_err(allocation_failed)?;
        spans.try_reserve(open).map_err(allocation_failed)?;
        let end = self.input.len();
        for _ in 0..open {
            tokens.push(Token::CloseBrace);
            spans.push(end..end);
            self.tolerance
                .record(crate::leniency::SyntaxDefect::UnclosedGroup, end);
        }
        self.binary_destinations.clear();
        Ok(())
    }
}
