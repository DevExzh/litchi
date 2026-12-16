//! Field instructions, bookmarks, paragraph tab stops and section page
//! setup by source splicing.
//!
//! Each staged mark names an entry of the source's native collections
//! (`fields()`, `bookmarks()`, a body paragraph, `sections()`). The commit
//! tokenizes the exact source once, finds the control words or destination
//! groups that spell the entry, and splices only those bytes: a field's
//! `\fldinst` content, a bookmark's `\bkmkstart`/`\bkmkend` groups, a
//! paragraph's `\tx`/`\tb` controls with their alignment and leader
//! controls, a section's `\pgwsxn`-family controls. Every other byte keeps
//! its source spelling.
//!
//! RTF state is positional, so the candidate is reparsed with the source's
//! open policy and must read back exactly as expected: the edited entries
//! changed as staged, and the body text, every paragraph's properties and
//! runs, every table, field, bookmark and section, and the opaque content
//! unchanged otherwise. Anything else is a typed refusal.

mod bookmark;
mod fallback;
mod hyperlink;
mod inline;
mod table;
pub use inline::HyperlinkPatch;
pub use table::RowPatch;

use std::ops::Range;

use bumpalo::Bump;

use super::{Change, Commit, Error, Package};
use crate::lexer::{ControlWord, Lexer, Token};
use crate::{
    PageOrientation, SectionBreakType, SectionProperties, TabAlignment, TabLeader, TabStop,
    VerticalAlignment,
};

/// The most marks one edit stages.
pub(super) const MAX_MARKS: usize = 4_096;

/// One page-setup value of a section ([`super::Edit::set_section_values`]).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum SectionValue {
    /// The section break kind (`\sbknone`, `\sbkcol`, `\sbkpage`,
    /// `\sbkeven`, `\sbkodd`).
    BreakType(SectionBreakType),
    /// Page width in twips (`\pgwsxnN`).
    PageWidth(i32),
    /// Page height in twips (`\pghsxnN`).
    PageHeight(i32),
    /// Orientation (`\lndscpsxn` present for landscape).
    Orientation(PageOrientation),
    /// Left margin in twips (`\marglsxnN`).
    MarginLeft(i32),
    /// Right margin in twips (`\margrsxnN`).
    MarginRight(i32),
    /// Top margin in twips (`\margtsxnN`).
    MarginTop(i32),
    /// Bottom margin in twips (`\margbsxnN`).
    MarginBottom(i32),
    /// Gutter in twips (`\guttersxnN`).
    MarginGutter(i32),
    /// Header distance from the top edge in twips (`\headeryN`).
    HeaderDistance(i32),
    /// Footer distance from the bottom edge in twips (`\footeryN`).
    FooterDistance(i32),
    /// Number of equal-width columns (`\colsN`).
    Columns(u16),
    /// Space between equal-width columns in twips (`\colsxN`).
    ColumnSpacing(i32),
    /// Draw a line between columns (`\linebetcol`).
    ColumnSeparator(bool),
    /// Restart page numbering at this value (1 through 32767).
    PageStart(u16),
    /// Section page numbering style.
    PageNumberFormat(crate::PageNumberFormat),
    /// Section reading direction.
    Direction(crate::TextDirection),
    /// A distinct first page (`\titlepg`).
    TitlePage(bool),
    /// Vertical alignment (`\vertalt`, `\vertalc`, `\vertalj`, `\vertalb`).
    VerticalAlignment(VerticalAlignment),
}

impl SectionValue {
    fn validate(self) -> Result<(), Error> {
        let twips = |value: i32, nonnegative: bool| {
            if (nonnegative && value < 0) || !(-31_680 * 5..=31_680 * 5).contains(&value) {
                Err(Error::unsupported_source(
                    "an RTF section length is outside the page-size range",
                ))
            } else {
                Ok(())
            }
        };
        match self {
            Self::PageWidth(value) | Self::PageHeight(value) => {
                if value <= 0 || value > 31_680 * 5 {
                    return Err(Error::unsupported_source(
                        "an RTF page extent must be positive and within the page-size range",
                    ));
                }
                Ok(())
            },
            Self::MarginTop(value) | Self::MarginBottom(value) => twips(value, false),
            Self::MarginLeft(value)
            | Self::MarginRight(value)
            | Self::MarginGutter(value)
            | Self::HeaderDistance(value)
            | Self::FooterDistance(value)
            | Self::ColumnSpacing(value) => twips(value, true),
            Self::PageStart(0 | 32768..) => Err(Error::invalid_value(
                "an RTF page start must be between 1 and 32767",
            )),
            Self::Columns(count) => {
                if count == 0 || count > crate::MAX_SECTION_COLUMNS {
                    return Err(Error::unsupported_source(
                        "an RTF section has between 1 and 64 columns",
                    ));
                }
                Ok(())
            },
            _ => Ok(()),
        }
    }

    /// Apply the value to `properties`, as the reader would read it back.
    fn apply(self, properties: &mut SectionProperties) {
        match self {
            Self::BreakType(kind) => properties.break_type = kind,
            Self::PageWidth(value) => properties.page_width = value,
            Self::PageHeight(value) => properties.page_height = value,
            Self::Orientation(orientation) => properties.orientation = orientation,
            Self::MarginLeft(value) => properties.margin_left = value,
            Self::MarginRight(value) => properties.margin_right = value,
            Self::MarginTop(value) => properties.margin_top = value,
            Self::MarginBottom(value) => properties.margin_bottom = value,
            Self::MarginGutter(value) => properties.margin_gutter = value,
            Self::HeaderDistance(value) => properties.header_distance = value,
            Self::FooterDistance(value) => properties.footer_distance = value,
            Self::Columns(count) => properties.columns.count = count,
            Self::ColumnSpacing(value) => properties.columns.default_spacing = value,
            Self::ColumnSeparator(on) => properties.columns.separator = on,
            Self::PageStart(start) => {
                properties.page_number_start = i32::from(start);
                properties.page_number_restart = Some(crate::PageNumberRestart::Restart);
            },
            Self::PageNumberFormat(format) => properties.page_number_format = format,
            Self::Direction(direction) => properties.direction = Some(direction),
            Self::TitlePage(on) => properties.title_page = on,
            Self::VerticalAlignment(alignment) => properties.vertical_alignment = alignment,
        }
    }
}

impl super::Edit {
    fn stage_mark(&mut self, mark: Mark) -> Result<&mut Self, Error> {
        if !self.operations.is_empty() {
            return Err(Error::unsupported_operation(
                "body splices and retained-destination edits cannot compose safely",
            ));
        }
        admit(&self.source, &self.marks, &mark)?;
        self.charge_replacement(mark.replacement_bytes())?;
        self.marks.push(mark);
        Ok(self)
    }

    /// Stages replacement of the instruction of field `field` (an index
    /// into [`Package::fields`]): the `\fldinst` group's text becomes
    /// `instruction`, and the field's result and every other byte keep
    /// their source spelling.
    ///
    /// # Errors
    /// Returns an error for an index past the fields, an empty or
    /// control-character instruction, a second edit of the same field,
    /// staged body work, or finite limits.
    pub fn set_field_instruction(
        &mut self,
        field: usize,
        instruction: impl Into<String>,
    ) -> Result<&mut Self, Error> {
        self.stage_mark(Mark::FieldInstruction {
            field,
            instruction: instruction.into(),
        })
    }

    /// Stages renaming bookmark `bookmark` (an index into the document's
    /// bookmark table) in both its `\bkmkstart` and `\bkmkend` groups.
    ///
    /// # Errors
    /// Returns an error for an index past the bookmarks, an invalid or
    /// duplicate name, a second edit of the same bookmark, staged body
    /// work, or finite limits.
    pub fn rename_bookmark(
        &mut self,
        bookmark: usize,
        name: impl Into<String>,
    ) -> Result<&mut Self, Error> {
        self.stage_mark(Mark::BookmarkName {
            bookmark,
            name: name.into(),
        })
    }

    /// Stages removal of bookmark `bookmark`'s `\bkmkstart` and
    /// `\bkmkend` groups; the text it covered stays.
    ///
    /// # Errors
    /// Returns an error for an index past the bookmarks, a second edit of
    /// the same bookmark, staged body work, or finite limits.
    pub fn remove_bookmark(&mut self, bookmark: usize) -> Result<&mut Self, Error> {
        self.stage_mark(Mark::RemoveBookmark { bookmark })
    }

    /// Stages a point bookmark named `name` where body paragraph
    /// `paragraph`'s text starts.
    ///
    /// # Errors
    /// Returns an error for a paragraph past the body, an invalid or
    /// existing name, a second bookmark at the same paragraph, staged body
    /// work, or finite limits.
    pub fn insert_bookmark(
        &mut self,
        paragraph: usize,
        name: impl Into<String>,
    ) -> Result<&mut Self, Error> {
        self.stage_mark(Mark::InsertBookmark {
            paragraph,
            name: name.into(),
        })
    }

    /// Stages replacement of body paragraph `paragraph`'s custom tab stops
    /// with `stops`, in order; an empty list removes them all.
    ///
    /// # Errors
    /// Returns an error for a paragraph past the body, more than
    /// [`crate::MAX_PARAGRAPH_TAB_STOPS`] stops or a position outside 0 to
    /// 31680 twips, a second edit of the same paragraph, staged body work,
    /// or finite limits.
    pub fn set_paragraph_tab_stops(
        &mut self,
        paragraph: usize,
        stops: &[TabStop],
    ) -> Result<&mut Self, Error> {
        self.stage_mark(Mark::ParagraphTabs {
            paragraph,
            stops: stops.to_vec(),
        })
    }

    /// Stages page-setup values of section `section` (an index into
    /// [`Package::sections`]).
    ///
    /// # Errors
    /// Returns an error for an index past the sections, a value outside
    /// its range, a second edit of the same section, staged body work, or
    /// finite limits.
    pub fn set_section_values(
        &mut self,
        section: usize,
        values: &[SectionValue],
    ) -> Result<&mut Self, Error> {
        self.stage_mark(Mark::SectionValues {
            section,
            values: values.to_vec(),
        })
    }

    pub(super) fn commit_marks(self) -> Result<Commit, Error> {
        if !self.operations.is_empty() {
            return Err(Error::unsupported_operation(
                "body splices and retained-destination edits cannot compose safely",
            ));
        }
        let count = self.marks.len();
        commit(self.source, &self.marks, count)
    }
}

/// One staged mark edit.
#[derive(Debug, Clone)]
pub(super) enum Mark {
    FieldLock {
        field: usize,
        locked: bool,
    },
    Hyperlink {
        field: usize,
        edits: Vec<(hyperlink::Operand, String)>,
    },
    Picture {
        picture: usize,
        width: Option<i32>,
        height: Option<i32>,
    },
    Row {
        table: usize,
        row: usize,
        patch: RowPatch,
    },
    Cell {
        table: usize,
        row: usize,
        cell: usize,
        alignment: crate::table::TableCellVerticalAlignment,
    },
    FieldInstruction {
        field: usize,
        instruction: String,
    },
    BookmarkName {
        bookmark: usize,
        name: String,
    },
    RemoveBookmark {
        bookmark: usize,
    },
    InsertBookmark {
        paragraph: usize,
        name: String,
    },
    ParagraphTabs {
        paragraph: usize,
        stops: Vec<TabStop>,
    },
    SectionValues {
        section: usize,
        values: Vec<SectionValue>,
    },
}

impl Mark {
    /// The entry the mark edits, so two marks of one entry conflict.
    fn key(&self) -> (u8, usize, usize, usize) {
        match self {
            Self::FieldLock { field, .. } => (8, *field, 0, 0),
            Self::Hyperlink { field, .. } | Self::FieldInstruction { field, .. } => {
                (0, *field, 0, 0)
            },
            Self::BookmarkName { bookmark, .. } | Self::RemoveBookmark { bookmark } => {
                (1, *bookmark, 0, 0)
            },
            Self::InsertBookmark { paragraph, .. } => (2, *paragraph, 0, 0),
            Self::ParagraphTabs { paragraph, .. } => (3, *paragraph, 0, 0),
            Self::SectionValues { section, .. } => (4, *section, 0, 0),
            Self::Picture { picture, .. } => (7, *picture, 0, 0),
            Self::Row { table, row, .. } => (5, *table, *row, 0),
            Self::Cell {
                table, row, cell, ..
            } => (6, *table, *row, *cell),
        }
    }

    /// The bytes the mark authors, charged against the replacement limit.
    pub(super) fn replacement_bytes(&self) -> usize {
        match self {
            Self::FieldLock { .. } => 9,
            Self::Hyperlink { edits, .. } => edits.iter().fold(0usize, |n, (_, value)| {
                n.saturating_add(value.len()).saturating_add(8)
            }),
            Self::FieldInstruction { instruction, .. } => instruction.len(),
            Self::BookmarkName { name, .. } | Self::InsertBookmark { name, .. } => {
                name.len().saturating_mul(2)
            },
            Self::RemoveBookmark { .. } => 0,
            Self::Picture { .. } | Self::Row { .. } => 32,
            Self::Cell { .. } => 12,
            Self::ParagraphTabs { stops, .. } => stops.len().saturating_mul(24),
            Self::SectionValues { values, .. } => values.len().saturating_mul(16),
        }
    }
}

/// Validate one mark against its source and the marks already staged.
pub(super) fn admit(source: &Package, staged: &[Mark], mark: &Mark) -> Result<(), Error> {
    if staged.len() >= MAX_MARKS {
        return Err(Error::Limit {
            kind: super::SemanticLimitKind::Operations,
            observed: staged.len().saturating_add(1),
            maximum: MAX_MARKS,
        });
    }
    let key = mark.key();
    if let Some(existing) = staged.iter().position(|held| held.key() == key) {
        return Err(Error::Conflict {
            existing,
            incoming: staged.len(),
        });
    }
    let model = source.model();
    match mark {
        Mark::Picture { picture, .. } => {
            source
                .pictures()
                .get(*picture)
                .ok_or(Error::DestinationOutOfRange("picture"))?;
        },
        Mark::Row { table, row, patch } => {
            table::row(source, *table, *row)?;
            if patch
                .height
                .is_some_and(|value| !(1..=31680).contains(&value))
                || *patch == RowPatch::default()
            {
                return Err(Error::invalid_value(
                    "RTF row layout needs a property and heights from 1 to 31680 twips",
                ));
            }
        },
        Mark::Cell {
            table, row, cell, ..
        } => {
            table::row(source, *table, *row)?
                .cells()
                .get(*cell)
                .ok_or(Error::DestinationOutOfRange("table cell"))?;
        },
        Mark::FieldLock { field, .. } | Mark::Hyperlink { field, .. } => {
            source
                .fields()
                .get(*field)
                .ok_or(Error::DestinationOutOfRange("field"))?;
        },
        Mark::FieldInstruction { field, instruction } => {
            if source.fields().get(*field).is_none() {
                return Err(Error::DestinationOutOfRange("field"));
            }
            check_text(instruction, "field instruction")?;
            if instruction.trim().is_empty() {
                return Err(Error::unsupported_source(
                    "an RTF field instruction cannot be empty",
                ));
            }
        },
        Mark::BookmarkName { bookmark, name } => {
            let bookmarks = model.bookmarks().bookmarks();
            if bookmarks.get(*bookmark).is_none() {
                return Err(Error::DestinationOutOfRange("bookmark"));
            }
            check_name(name)?;
            if bookmarks
                .iter()
                .enumerate()
                .any(|(index, held)| index != *bookmark && held.name == name.as_str())
            {
                return Err(Error::unsupported_source(
                    "another RTF bookmark already has this name",
                ));
            }
        },
        Mark::RemoveBookmark { bookmark } => {
            if model.bookmarks().bookmarks().get(*bookmark).is_none() {
                return Err(Error::DestinationOutOfRange("bookmark"));
            }
        },
        Mark::InsertBookmark { paragraph, name } => {
            if *paragraph >= source.paragraph_count() {
                return Err(Error::ParagraphOutOfRange {
                    position: *paragraph,
                    count: source.paragraph_count(),
                });
            }
            check_name(name)?;
            if model.bookmarks().contains(name) {
                return Err(Error::unsupported_source(
                    "another RTF bookmark already has this name",
                ));
            }
        },
        Mark::ParagraphTabs { paragraph, stops } => {
            if *paragraph >= source.paragraph_count() {
                return Err(Error::ParagraphOutOfRange {
                    position: *paragraph,
                    count: source.paragraph_count(),
                });
            }
            if stops.len() > crate::MAX_PARAGRAPH_TAB_STOPS {
                return Err(Error::unsupported_source(
                    "an RTF paragraph holds at most 64 tab stops",
                ));
            }
            for stop in stops {
                if !(0..=31_680).contains(&stop.position) {
                    return Err(Error::unsupported_source(
                        "an RTF tab stop position runs from 0 to 31680 twips",
                    ));
                }
            }
        },
        Mark::SectionValues { section, values } => {
            if source.sections().get(*section).is_none() {
                return Err(Error::DestinationOutOfRange("section"));
            }
            for value in values {
                value.validate()?;
            }
        },
    }
    Ok(())
}

fn check_text(text: &str, _field: &'static str) -> Result<(), Error> {
    if text.chars().any(|character| character.is_control()) {
        return Err(Error::unsupported_source(
            "RTF field instructions cannot hold control characters",
        ));
    }
    Ok(())
}

fn check_name(name: &str) -> Result<(), Error> {
    if name.is_empty()
        || name.len() > 255
        || name
            .chars()
            .any(|character| character.is_control() || matches!(character, '{' | '}' | '\\'))
    {
        return Err(Error::unsupported_source(
            "an RTF bookmark name is 1 to 255 characters without braces, backslashes or controls",
        ));
    }
    Ok(())
}

/// The letters of the control word whose source is `raw` (`\fldinst` →
/// `fldinst`).
fn control_name(raw: &[u8]) -> &[u8] {
    let Some(rest) = raw.strip_prefix(b"\\") else {
        return &[];
    };
    let letters = rest
        .iter()
        .take_while(|byte| byte.is_ascii_alphabetic())
        .count();
    rest.get(..letters).unwrap_or_default()
}

/// One group of the source: its braces and the first control word in it.
#[derive(Clone)]
struct Group {
    range: Range<usize>,
    /// The token index of the opening brace.
    open: usize,
    /// The token index of the closing brace.
    close: usize,
    /// The first control word after `{` (and after `\*`).
    word: Vec<u8>,
    /// The span of that control word.
    word_span: Range<usize>,
    depth: usize,
    starred: bool,
    recognized: bool,
    scope: MarkScope,
}

/// The reader indexes fields in several stories, but bookmarks have
/// body offsets. Word form fields can place a bookmark inside fldinst.
#[derive(Clone, Copy, PartialEq, Eq)]
enum MarkScope {
    Body,
    Story,
    Instruction,
    FieldResult,
    // Writer can consume bookmark ends in these destinations even though
    // the native bookmark model never pairs them with body starts.
    Unprojected,
    Hidden,
}

impl Group {
    /// A star permits skipping unknown destinations. Recognized groups
    /// such as company and author can still contain imported ranges and
    /// breaks. Keep property values, resource data and unused renderings
    /// separate from those stories, including when nested in a result.
    fn skipped_on_import(&self) -> bool {
        (self.starred && (!self.recognized || self.word == b"id"))
            || self.property_payload()
            || matches!(
                self.word.as_slice(),
                b"template"
                    | b"xmlclose"
                    | b"filetbl"
                    | b"themedata"
                    | b"listtext"
                    | b"objdata"
                    | b"nonshppict"
                    | b"shprslt"
            )
    }

    fn property_payload(&self) -> bool {
        matches!(
            self.word.as_slice(),
            b"manager"
                | b"category"
                | b"buptim"
                | b"hlinkbase"
                | b"linkval"
                | b"hlfr"
                | b"fldtype"
                | b"objname"
                | b"objalias"
                | b"objtime"
        )
    }

    fn child_scope(&self, owner: Option<&Group>, previous: Option<&Token<'_>>) -> MarkScope {
        use MarkScope::{Body, FieldResult, Hidden, Instruction, Story, Unprojected};
        if self.scope == Hidden {
            return Hidden;
        }
        if self.scope == Unprojected {
            // Formatting within an embedded result cannot create a new
            // document field owner. Nested ignored destinations stay opaque.
            return if self.starred || self.word == b"shptxt" {
                Hidden
            } else {
                Unprojected
            };
        }
        let in_field = owner.is_some_and(|group| !group.starred && group.word == b"field");
        match self.word.as_slice() {
            b"fldinst" if in_field && self.scope == Body => Instruction,
            b"fldrslt" if in_field && matches!(self.scope, Body | FieldResult) => FieldResult,
            b"fldrslt" if in_field => Story,
            b"info" | b"pict" | b"object" | b"generator" | b"fldinst" | b"fldrslt" | b"shppict"
            | b"shpinst"
                if self.scope == Body =>
            {
                Unprojected
            },
            b"ud" if owner.is_some_and(|group| group.word == b"upr") => self.scope,
            _ if self.starred => Hidden,
            // The first group of upr is only the ANSI fallback.
            b"upr"
                if matches!(
                    previous,
                    Some(Token::Control(ControlWord::UnicodeAlternate))
                ) =>
            {
                Hidden
            },
            // These results belong to the embedded object or shape, not
            // to the document's field list or body bookmark offsets.
            b"object" | b"shprslt" => Hidden,
            b"info" | b"fonttbl" | b"colortbl" | b"stylesheet" | b"pict" | b"listtable"
            | b"listoverridetable" | b"revtbl" => Hidden,
            b"header" | b"headerl" | b"headerr" | b"headerf" | b"footer" | b"footerl"
            | b"footerr" | b"footerf" | b"footnote" | b"annotation" | b"shptxt" => Story,
            _ => self.scope,
        }
    }

    fn visible(&self) -> bool {
        match self.word.as_slice() {
            b"bkmkstart" | b"bkmkend" => {
                self.starred && matches!(self.scope, MarkScope::Body | MarkScope::Instruction)
            },
            b"field" => {
                !self.starred
                    && matches!(
                        self.scope,
                        MarkScope::Body | MarkScope::Story | MarkScope::FieldResult
                    )
            },
            _ => self.scope != MarkScope::Hidden,
        }
    }
}

/// The tokenized source.
struct Source<'s> {
    input: &'s str,
    tokens: Vec<Token<'s>>,
    spans: Vec<Range<usize>>,
    groups: Vec<Group>,
    /// The reader appends each field after processing its nested results.
    fields: Vec<usize>,
    fallbacks: fallback::Fallbacks,
}

impl<'s> Source<'s> {
    fn new(package: &Package, input: &'s str, arena: &'s Bump) -> Result<Self, Error> {
        let mut lexer = Lexer::new_with_limits(input, arena, package.limits())
            .for_document(package.options().leniency_value());
        let (tokens, spans) = lexer.tokenize_with_spans()?;
        let bytes = input.as_bytes();
        let mut stack: Vec<usize> = Vec::new();
        let mut groups: Vec<Group> = Vec::new();
        let mut fields = Vec::new();
        let mut unicode = false;
        for (index, (token, span)) in tokens.iter().zip(&spans).enumerate() {
            match token {
                Token::OpenBrace => {
                    let scope = match stack.split_last() {
                        Some((&parent, ancestors)) => {
                            groups.get(parent).map_or(MarkScope::Hidden, |group| {
                                group.child_scope(
                                    ancestors.last().and_then(|&i| groups.get(i)),
                                    tokens.get(index.wrapping_sub(1)),
                                )
                            })
                        },
                        None => MarkScope::Body,
                    };
                    let starred = bytes
                        .get(span.end..)
                        .is_some_and(|rest| rest.trim_ascii_start().starts_with(br"\*"));
                    groups.push(Group {
                        starred,
                        recognized: false,
                        scope,
                        range: span.start..span.end,
                        open: index,
                        close: index,
                        word: Vec::new(),
                        word_span: span.end..span.end,
                        depth: stack.len(),
                    });
                    stack.push(groups.len() - 1);
                },
                Token::CloseBrace => {
                    if let Some(open) = stack.pop()
                        && let Some(group) = groups.get_mut(open)
                    {
                        group.range.end = span.end;
                        group.close = index;
                        if group.word == b"field" && group.visible() {
                            fields.push(open);
                        }
                    }
                },
                Token::Control(word) => {
                    unicode |= matches!(word, ControlWord::Unicode(_));
                    if let Some(group) = stack.last().and_then(|&open| groups.get_mut(open)) {
                        if group.word.is_empty()
                            && index == group.next_word_index(&tokens, bytes, &spans)
                        {
                            let raw = bytes.get(span.clone()).unwrap_or_default();
                            let name = control_name(raw);
                            if !name.is_empty() {
                                group.recognized = !matches!(word, ControlWord::Unknown(..));
                                group.word = name.to_vec();
                                group.word_span = span.clone();
                            }
                        }
                    }
                },
                _ => {},
            }
        }
        let fallbacks = if unicode {
            fallback::Fallbacks::collect(bytes, &tokens, &spans)
        } else {
            fallback::Fallbacks::default()
        };
        Ok(Self {
            input,
            fields,
            fallbacks,
            tokens,
            spans,
            groups,
        })
    }

    /// Writer cannot recover the following body reliably from an object
    /// payload outside its object or a footnote embedded in shape text.
    /// Do not infer bookmark or section ordinals across such a boundary.
    fn check_story_ownership(&self) -> Result<(), Error> {
        #[derive(Clone, Copy, Default)]
        struct Story {
            opaque: bool,
            object: bool,
            shape_text: bool,
        }
        let mut ancestors: Vec<Story> = Vec::new();
        for group in &self.groups {
            ancestors.truncate(group.depth);
            let mut story = ancestors.last().copied().unwrap_or_default();
            if !story.opaque {
                match group.word.as_slice() {
                    b"object" => story.object = true,
                    b"shptxt" | b"dptxbxtext" => story.shape_text = true,
                    b"objdata" if !story.object => {
                        return Err(Error::unsupported_source("RTF object data has no object"));
                    },
                    b"footnote" if story.shape_text => {
                        return Err(Error::unsupported_source("RTF footnote inside shape text"));
                    },
                    _ => {},
                }
                story.opaque = group.skipped_on_import();
            }
            ancestors.push(story);
        }
        Ok(())
    }

    fn bytes(&self) -> &'s [u8] {
        self.input.as_bytes()
    }

    /// Change one direct control in a bounded group or definition. Child
    /// destinations and binary tokens are opaque, even when they contain
    /// control-like bytes. The anchor lies immediately before another control.
    fn control_splice(
        &self,
        tokens: Range<usize>,
        anchor: usize,
        family: &[&[u8]],
        mut value: String,
        out: &mut Vec<Splice>,
    ) -> Result<(), Error> {
        let mut depth = 0usize;
        let mut found = None;
        let bounds = || Error::unsupported_source("invalid RTF definition bounds");
        let spans = self.spans.get(tokens.clone()).ok_or_else(bounds)?;
        for (token, span) in self
            .tokens
            .get(tokens)
            .ok_or_else(bounds)?
            .iter()
            .zip(spans)
        {
            match token {
                Token::OpenBrace => depth += 1,
                Token::CloseBrace => {
                    depth = depth
                        .checked_sub(1)
                        .ok_or(Error::unsupported_source("unbalanced RTF definition"))?
                },
                Token::Control(_) if depth == 0 && !self.fallbacks.skips(span.start) => {
                    let raw = self.bytes().get(span.clone()).ok_or_else(bounds)?;
                    if family.contains(&control_name(raw)) && found.replace(span.clone()).is_some()
                    {
                        return Err(Error::unsupported_source(
                            "repeated RTF controls make the edit ambiguous",
                        ));
                    }
                },
                _ => {},
            }
        }
        if depth != 0 {
            return Err(Error::unsupported_source(
                "RTF definition crosses a group boundary",
            ));
        }
        let range = found.unwrap_or(anchor..anchor);
        if !value.is_empty()
            && (self
                .bytes()
                .get(range.clone())
                .is_some_and(|raw| raw.ends_with(b" "))
                || self
                    .bytes()
                    .get(range.end)
                    .is_some_and(|byte| byte.is_ascii_alphanumeric() || *byte == b'-'))
        {
            value.push(' ');
        }
        out.push(Splice {
            range,
            bytes: value,
        });
        Ok(())
    }

    fn field_groups(&self) -> impl Iterator<Item = &Group> {
        self.fields.iter().filter_map(|&i| self.groups.get(i))
    }

    /// The groups whose first control word is `word`, in source order.
    fn groups_named<'a>(&'a self, word: &'a [u8]) -> impl Iterator<Item = &'a Group> + 'a {
        self.groups
            .iter()
            .filter(move |group| group.word == word && group.visible())
    }

    /// Match instructions and bookmark names by their Unicode characters,
    /// even when the fallback spells a different character or a question mark.
    fn group_text(&self, group: &Group) -> String {
        let mut out = String::new();
        let mut units = Vec::new();
        let range = group.open.saturating_add(1)..group.close;
        for (token, span) in self
            .tokens
            .get(range.clone())
            .unwrap_or_default()
            .iter()
            .zip(self.spans.get(range).unwrap_or_default())
        {
            match token {
                Token::Control(ControlWord::Unicode(unit)) => units.push(*unit as u16),
                Token::Text(text) => {
                    let text = self.fallbacks.visible_text(span, text);
                    if !text.is_empty() {
                        if !units.is_empty() {
                            out.push_str(&String::from_utf16_lossy(&units));
                            units.clear();
                        }
                        out.push_str(text);
                    }
                },
                _ => {},
            }
        }
        if !units.is_empty() {
            out.push_str(&String::from_utf16_lossy(&units));
        }
        out
    }

    /// A text match alone cannot prove that the destination contains
    /// nothing else. Its own marker is outside the replaced payload.
    fn check_destination_payload(&self, group: &Group) -> Result<(), Error> {
        let head = group.next_word_index(&self.tokens, self.bytes(), &self.spans);
        let payload = self
            .tokens
            .get(head.saturating_add(1)..group.close)
            .ok_or(Error::unsupported_source("invalid RTF destination bounds"))?;
        if payload.iter().any(|token| {
            matches!(
                token,
                Token::Binary(_)
                    | Token::Control(
                        ControlWord::Binary(_)
                            | ControlWord::Unknown(..)
                            | ControlWord::IgnorableDestination
                    )
            )
        }) {
            return Err(Error::unsupported_source(
                "cannot replace opaque RTF destination content",
            ));
        }
        Ok(())
    }

    /// The first child group of `group` named `word`.
    fn child_named(&self, group: &Group, word: &[u8]) -> Option<&Group> {
        let first = self.groups.partition_point(|item| item.open <= group.open);
        self.groups
            .split_at(first)
            .1
            .iter()
            .take_while(|child| child.open < group.close)
            .find(|child| {
                child.visible()
                    && child.depth == group.depth + 1
                    && child.range.start > group.range.start
                    && child.range.end < group.range.end
                    && child.word == word
            })
    }
}

impl Group {
    /// The token index of the first control word of the group, skipping
    /// an ignorable-destination marker `\*`.
    fn next_word_index(&self, tokens: &[Token<'_>], bytes: &[u8], spans: &[Range<usize>]) -> usize {
        let mut index = self.open.saturating_add(1);
        while let Some(token) = tokens.get(index) {
            match token {
                Token::Text(text) if text.trim().is_empty() => index += 1,
                Token::Control(_) => {
                    let raw = spans
                        .get(index)
                        .and_then(|span| bytes.get(span.clone()))
                        .unwrap_or_default();
                    if raw.starts_with(b"\\*") {
                        index += 1;
                        continue;
                    }
                    return index;
                },
                _ => return usize::MAX,
            }
        }
        usize::MAX
    }
}

/// RTF-escape `text` for character data: backslash and braces, non-ASCII
/// as `\uN?`.
fn escape(text: &str) -> String {
    escape_with_skip(text, 1)
}

fn escape_with_skip(text: &str, skip: usize) -> String {
    let mut out = String::with_capacity(text.len() + 8);
    for character in text.chars() {
        match character {
            '\\' => out.push_str("\\\\"),
            '{' => out.push_str("\\{"),
            '}' => out.push_str("\\}"),
            character if character.is_ascii() => out.push(character),
            character => {
                let mut buffer = [0_u16; 2];
                for unit in character.encode_utf16(&mut buffer) {
                    let signed = *unit as i16;
                    out.push_str(&format!("\\u{signed}"));
                    if skip == 0 {
                        out.push(' ');
                    } else {
                        out.extend(std::iter::repeat_n('?', skip));
                    }
                }
            },
        }
    }
    out
}

/// The control words of one tab stop: alignment, leader, position.
fn tab_controls(stop: &TabStop) -> String {
    let mut out = String::new();
    match stop.alignment {
        TabAlignment::Center => out.push_str("\\tqc"),
        TabAlignment::Right => out.push_str("\\tqr"),
        TabAlignment::Decimal => out.push_str("\\tqdec"),
        TabAlignment::Left | TabAlignment::Bar => {},
    }
    match stop.leader {
        TabLeader::Dot => out.push_str("\\tldot"),
        TabLeader::MiddleDot => out.push_str("\\tlmdot"),
        TabLeader::Hyphen => out.push_str("\\tlhyph"),
        TabLeader::Underscore => out.push_str("\\tlul"),
        TabLeader::ThickLine => out.push_str("\\tlth"),
        TabLeader::Equal => out.push_str("\\tleq"),
        TabLeader::None => {},
    }
    if stop.alignment == TabAlignment::Bar {
        out.push_str(&format!("\\tb{}", stop.position));
    } else {
        out.push_str(&format!("\\tx{}", stop.position));
    }
    out
}

/// Whether a control word name is one of a tab stop's controls.
fn is_tab_control(name: &[u8]) -> bool {
    matches!(
        name,
        b"tx"
            | b"tb"
            | b"tqr"
            | b"tqc"
            | b"tqdec"
            | b"tldot"
            | b"tlmdot"
            | b"tlhyph"
            | b"tlul"
            | b"tlth"
            | b"tleq"
    )
}

/// One splice of the source: its range and replacement.
struct Splice {
    range: Range<usize>,
    bytes: String,
}

/// Match the retained field ordinal, including fields nested in results.
/// Spaces inside quoted operands are significant.
fn field_group<'a>(
    source: &'a Source<'_>,
    package: &Package,
    field: usize,
) -> Result<&'a Group, Error> {
    let fields = package.fields();
    let target = fields
        .get(field)
        .ok_or(Error::DestinationOutOfRange("field"))?
        .instruction
        .trim();
    let missing =
        || Error::unsupported_source("no unambiguous RTF field instruction at this position");
    if source.fields.len() == fields.len() {
        let group = source
            .fields
            .get(field)
            .and_then(|&i| source.groups.get(i))
            .ok_or_else(missing)?;
        return source
            .child_named(group, b"fldinst")
            .filter(|inst| source.group_text(inst).trim() == target)
            .ok_or_else(missing);
    }
    // Fields with no instruction have no model entry. In this case
    // require a bijection among the occurrences of this instruction.
    let mut matching = source
        .field_groups()
        .filter_map(|group| source.child_named(group, b"fldinst"))
        .filter(|inst| source.group_text(inst).trim() == target);
    let mut selected = None;
    for (index, held) in fields.iter().enumerate() {
        if held.instruction.trim() == target {
            let inst = matching.next().ok_or_else(missing)?;
            if index == field {
                selected = Some(inst);
            }
        }
    }
    selected
        .filter(|_| matching.next().is_none())
        .ok_or_else(missing)
}

/// The source range of each body paragraph.
fn paragraph_ranges(package: &Package, input: &str) -> Result<Vec<Range<usize>>, Error> {
    let cut = super::producer_paragraphs::paragraph_ranges(package, input)?;
    if cut.len() != package.paragraph_count() {
        return Err(Error::unsupported_source(
            "the body's paragraphs are not delimited by root-level \\par controls",
        ));
    }
    Ok(cut)
}

/// The splices of a paragraph's tab-stop edit: every tab control at the
/// root level of the paragraph's segment is removed, and the new controls
/// take the place of the first one (or follow the segment's last
/// `\pard`, or open the segment).
fn tab_splices(
    source: &Source<'_>,
    range: &Range<usize>,
    stops: &[TabStop],
    out: &mut Vec<Splice>,
) {
    let bytes = source.bytes();
    let mut depth = 0usize;
    let mut first: Option<usize> = None;
    let mut last_pard: Option<usize> = None;
    let mut removed = Vec::new();
    for (token, span) in source.tokens.iter().zip(&source.spans) {
        if span.start < range.start {
            continue;
        }
        if span.start >= range.end {
            break;
        }
        match token {
            Token::OpenBrace => depth += 1,
            Token::CloseBrace => depth = depth.saturating_sub(1),
            Token::Control(_) if depth == 0 && !source.fallbacks.skips(span.start) => {
                let raw = bytes.get(span.clone()).unwrap_or_default();
                let name = control_name(raw);
                if is_tab_control(name) {
                    first.get_or_insert(span.start);
                    // A control's delimiting space belongs to it.
                    let end = if bytes.get(span.end) == Some(&b' ') && !raw.ends_with(b" ") {
                        span.end + 1
                    } else {
                        span.end
                    };
                    removed.push((span.start..end, end > span.end || raw.ends_with(b" ")));
                } else if name == b"pard" {
                    last_pard = Some(span.end);
                }
            },
            _ => {},
        }
    }
    let mut controls: String = stops.iter().map(tab_controls).collect();
    let anchor = first.or(last_pard).unwrap_or(range.start);
    if first.is_some() {
        // The controls take the first removed control's place; the removed
        // run's delimiter space, if any, follows them.
        if removed.iter().any(|(_, space)| *space) && !controls.is_empty() {
            controls.push(' ');
        }
        for (index, (removal, _)) in removed.into_iter().enumerate() {
            out.push(Splice {
                range: removal,
                bytes: if index == 0 {
                    std::mem::take(&mut controls)
                } else {
                    String::new()
                },
            });
        }
    } else if !controls.is_empty() {
        // A control inserted before text needs a delimiter.
        let next = bytes.get(anchor).copied();
        let delimiter = match next {
            Some(byte) if byte.is_ascii_alphanumeric() || byte == b' ' => " ",
            _ => "",
        };
        out.push(Splice {
            range: anchor..anchor,
            bytes: format!("{controls}{delimiter}"),
        });
    }
}

/// A section property can occur in a formatting group even though it
/// affects the whole section. Keep its depth so the writer can refuse
/// grouped definitions without interpreting separate destination stories.
struct SectionControl<'s> {
    name: &'s [u8],
    span: Range<usize>,
    grouped: bool,
}

/// Displayed fields and Unicode alternatives can affect layout without
/// adding a native body section. Track their descendants as displayed
/// until the group ends or a separate destination takes over.
#[derive(Clone, Copy, PartialEq, Eq)]
enum SectionScope {
    Body,
    Field,
    Object,
    Displayed,
    // A bare property group in the body can generate a native break
    // event even though its contents are not laid out as body text.
    Property,
    // Not a source of section properties or body ordinals. Writer can
    // nevertheless honor a bare section break in an ANSI fallback.
    Fallback,
    Separate,
}

impl SectionScope {
    fn child(self, group: &Group) -> Self {
        use SectionScope::{Body, Displayed, Fallback, Field, Object, Separate};
        let word = group.word.as_slice();
        if self == Body && !group.starred && group.property_payload() {
            return Self::Property;
        }
        if self == Separate || group.skipped_on_import() {
            return Separate;
        }
        if matches!(
            word,
            b"header"
                | b"headerl"
                | b"headerr"
                | b"headerf"
                | b"footer"
                | b"footerl"
                | b"footerr"
                | b"footerf"
                | b"footnote"
                | b"annotation"
                | b"shp"
                | b"shpgrp"
                | b"shptxt"
                | b"dptxbxtext"
        ) {
            return Separate;
        }
        if self == Fallback {
            // A ud inside the ANSI representation can reactivate a
            // displayed story. Ordinary embedded objects there are skipped.
            return match word {
                b"ud" if group.starred => Displayed,
                b"upr" | b"field" | b"object" => Separate,
                _ => Fallback,
            };
        }
        match (self, word) {
            (Object, b"result") | (Field, b"fldrslt") => Displayed,
            (_, b"field") => Field,
            (_, b"object") => Object,
            // Writer can also honor breaks in known destinations such
            // as info and its starred children. Never count these as
            // native ordinals or use them as section definitions.
            (Body, _)
                if group.starred
                    || matches!(
                        word,
                        b"info"
                            | b"pict"
                            | b"fonttbl"
                            | b"colortbl"
                            | b"stylesheet"
                            | b"revtbl"
                            | b"listtable"
                            | b"listoverridetable"
                            | b"fldinst"
                            | b"fldrslt"
                            | b"shppict"
                            | b"txe"
                            | b"xe"
                            | b"tc"
                            | b"bkmkstart"
                            | b"bkmkend"
                            | b"do"
                            | b"result"
                    ) =>
            {
                Displayed
            },
            _ => self,
        }
    }
}

#[derive(Default)]
struct SectionSource<'s> {
    breaks: Vec<Range<usize>>,
    unprojected_breaks: Vec<usize>,
    property_breaks: Vec<usize>,
    controls: Vec<SectionControl<'s>>,
}

impl<'s> SectionSource<'s> {
    fn collect(source: &Source<'s>) -> Self {
        let bytes = source.bytes();
        let mut destinations = Vec::new();
        let mut groups = source.groups.iter();
        let mut out = Self::default();
        for (index, (token, span)) in source.tokens.iter().zip(&source.spans).enumerate() {
            let (parent, alternate) = destinations
                .last()
                .copied()
                .unwrap_or((SectionScope::Body, false));
            match token {
                Token::OpenBrace => {
                    // Source records exactly one group per opening brace.
                    let Some(group) = groups.next() else { break };
                    let unicode = group.starred && group.word == b"ud";
                    let fallback = matches!(
                        source.tokens.get(index.wrapping_sub(1)),
                        Some(Token::Control(ControlWord::UnicodeAlternate))
                    );
                    let scope = if alternate && fallback && parent != SectionScope::Separate {
                        SectionScope::Fallback.child(group)
                    } else if alternate && !unicode {
                        SectionScope::Separate
                    } else if alternate && unicode {
                        parent
                    } else {
                        parent.child(group)
                    };
                    destinations.push((scope, group.word == b"upr"));
                },
                Token::CloseBrace => {
                    destinations.pop();
                },
                Token::Control(ControlWord::Section) if parent == SectionScope::Property => {
                    if !source.fallbacks.skips(span.start) {
                        out.property_breaks
                            .push(out.breaks.len() + out.property_breaks.len());
                    }
                },
                Token::Control(ControlWord::Section)
                    if !matches!(parent, SectionScope::Separate | SectionScope::Body) =>
                {
                    out.unprojected_breaks.push(span.start);
                },
                Token::Control(word)
                    if parent == SectionScope::Body && !source.fallbacks.skips(span.start) =>
                {
                    if matches!(word, ControlWord::Section) {
                        out.breaks.push(span.clone());
                        continue;
                    }
                    let raw = bytes.get(span.clone()).unwrap_or_default();
                    let name = match word {
                        ControlWord::PageNumberFormat(_) => b"pgndec".as_slice(),
                        _ => control_name(raw),
                    };
                    out.controls.push(SectionControl {
                        name,
                        span: span.clone(),
                        grouped: destinations.len() != 1,
                    });
                },
                _ => {},
            }
        }
        out
    }
}

/// The control word and parameter that spell one section value, and the
/// control names of its family (replaced by it).
fn section_control(value: SectionValue) -> (String, &'static [&'static [u8]]) {
    match value {
        SectionValue::BreakType(kind) => (
            match kind {
                SectionBreakType::Continuous => "\\sbknone".to_owned(),
                SectionBreakType::Column => "\\sbkcol".to_owned(),
                SectionBreakType::Page => "\\sbkpage".to_owned(),
                SectionBreakType::EvenPage => "\\sbkeven".to_owned(),
                SectionBreakType::OddPage => "\\sbkodd".to_owned(),
            },
            &[b"sbknone", b"sbkcol", b"sbkpage", b"sbkeven", b"sbkodd"],
        ),
        SectionValue::PageWidth(value) => (format!("\\pgwsxn{value}"), &[b"pgwsxn"]),
        SectionValue::PageHeight(value) => (format!("\\pghsxn{value}"), &[b"pghsxn"]),
        SectionValue::Orientation(orientation) => (
            match orientation {
                PageOrientation::Landscape => "\\lndscpsxn".to_owned(),
                _ => String::new(),
            },
            &[b"lndscpsxn"],
        ),
        SectionValue::MarginLeft(value) => (format!("\\marglsxn{value}"), &[b"marglsxn"]),
        SectionValue::MarginRight(value) => (format!("\\margrsxn{value}"), &[b"margrsxn"]),
        SectionValue::MarginTop(value) => (format!("\\margtsxn{value}"), &[b"margtsxn"]),
        SectionValue::MarginBottom(value) => (format!("\\margbsxn{value}"), &[b"margbsxn"]),
        SectionValue::MarginGutter(value) => (format!("\\guttersxn{value}"), &[b"guttersxn"]),
        SectionValue::HeaderDistance(value) => (format!("\\headery{value}"), &[b"headery"]),
        SectionValue::FooterDistance(value) => (format!("\\footery{value}"), &[b"footery"]),
        SectionValue::Columns(count) => (format!("\\cols{count}"), &[b"cols"]),
        SectionValue::ColumnSpacing(value) => (format!("\\colsx{value}"), &[b"colsx"]),
        SectionValue::ColumnSeparator(on) => (
            if on {
                "\\linebetcol".to_owned()
            } else {
                String::new()
            },
            &[b"linebetcol"],
        ),
        SectionValue::PageStart(start) => (
            format!("\\pgnrestart\\pgnstarts{start}"),
            &[b"pgnstarts", b"pgnrestart", b"pgncont"],
        ),
        SectionValue::PageNumberFormat(format) => {
            (format!("\\{}", format.control_word()), &[b"pgndec"])
        },
        SectionValue::Direction(direction) => (
            match direction {
                crate::TextDirection::LeftToRight => "\\ltrsect".to_owned(),
                crate::TextDirection::RightToLeft => "\\rtlsect".to_owned(),
            },
            &[b"ltrsect", b"rtlsect"],
        ),
        SectionValue::TitlePage(on) => (
            if on {
                "\\titlepg".to_owned()
            } else {
                String::new()
            },
            &[b"titlepg"],
        ),
        SectionValue::VerticalAlignment(alignment) => (
            match alignment {
                VerticalAlignment::Top => "\\vertalt".to_owned(),
                VerticalAlignment::Center => "\\vertalc".to_owned(),
                VerticalAlignment::Justify => "\\vertalj".to_owned(),
                VerticalAlignment::Bottom => "\\vertalb".to_owned(),
            },
            &[b"vertalt", b"vertalc", b"vertalj", b"vertalb"],
        ),
    }
}

/// The splices of a section's page-setup edit, inside the section's source
/// region: an existing control of each value's family is replaced (the
/// others of the family removed); a missing one follows the region's
/// `\sectd`, else opens the region's first paragraph.
fn section_splices(
    source: &Source<'_>,
    controls: &[SectionControl<'_>],
    values: &[SectionValue],
    out: &mut Vec<Splice>,
) -> Result<(), Error> {
    // A unique root reset supersedes *all* preceding controls, including
    // those in formatting groups. Keep their source spelling untouched.
    let mut resets = controls
        .iter()
        .enumerate()
        .filter(|(_, item)| !item.grouped && item.name == b"sectd");
    let controls = match (resets.next(), resets.next()) {
        (Some((start, _)), None) => controls.split_at(start).1,
        _ => controls,
    };
    let bytes = source.bytes();
    let mut anchor = None;
    let mut first_pard = None;
    let mut definitions = 0;
    let mut grouped_reset = false;
    for item in controls {
        if item.name == b"sectd" {
            definitions += 1;
            if item.grouped {
                // A grouped reset may precede an ordinary paragraph. In
                // that case edit only the root controls following the group.
                grouped_reset = true;
                first_pard = None;
            } else {
                anchor.get_or_insert(item.span.end);
            }
        } else if !item.grouped && item.name == b"pard" {
            first_pard.get_or_insert(item.span.start);
        }
    }
    if grouped_reset && definitions != 1 {
        return Err(Error::unsupported_source("competing RTF section resets"));
    }
    let anchor = anchor.or(first_pard).ok_or(Error::unsupported_source(
        "the RTF section has no \\sectd or paragraph to place page setup at",
    ))?;
    let mut inserts = String::new();
    for value in values {
        let (control, family) = section_control(*value);
        let explicit = matches!(
            value,
            SectionValue::ColumnSeparator(_)
                | SectionValue::PageStart(_)
                | SectionValue::Direction(_)
                | SectionValue::PageNumberFormat(_)
        );
        if explicit {
            let mut starts = 0;
            let mut others = 0;
            for item in controls {
                if family.contains(&item.name) {
                    if item.name == b"pgnstarts" {
                        starts += 1;
                    } else {
                        others += 1;
                    }
                }
            }
            if definitions != 1 || grouped_reset || starts > 1 || others > 1 {
                return Err(Error::unsupported_source(
                    "RTF page setup requires one unambiguous section definition",
                ));
            }
        }
        // Legacy settings may have an earlier grouped default followed
        // by a single unambiguous root assignment. Replace the latter
        // only when the new value also emits an explicit control.
        let controls = if !explicit
            && !control.is_empty()
            && let Some(last) = controls
                .iter()
                .rposition(|item| family.contains(&item.name))
            && let (before, [effective, ..]) = controls.split_at(last)
            && !effective.grouped
            && before
                .iter()
                .any(|item| item.grouped && family.contains(&item.name))
        {
            controls.split_at(last).1
        } else {
            controls
        };
        let mut placed = false;
        for item in controls {
            if family.contains(&item.name) {
                if item.grouped {
                    return Err(Error::unsupported_source("grouped RTF section property"));
                }
                let range = &item.span;
                let spaced = bytes.get(range.end.wrapping_sub(1)) == Some(&b' ');
                let replacement = if placed || control.is_empty() {
                    String::new()
                } else if spaced {
                    format!("{control} ")
                } else {
                    control.clone()
                };
                placed = true;
                out.push(Splice {
                    range: range.clone(),
                    bytes: replacement,
                });
            }
        }
        if !placed {
            inserts.push_str(&control);
        }
    }
    if !inserts.is_empty() {
        let next = bytes.get(anchor).copied();
        let delimiter = match next {
            Some(byte) if byte.is_ascii_alphanumeric() || byte == b' ' => " ",
            _ => "",
        };
        out.push(Splice {
            range: anchor..anchor,
            bytes: format!("{inserts}{delimiter}"),
        });
    }
    Ok(())
}

/// A root reset replaces all inherited values. Without it, each edited
/// property must be explicitly defined by the following section. The
/// candidate verification also checks the resulting values of every section.
fn independent_section(controls: &[SectionControl<'_>], values: &[SectionValue]) -> bool {
    let root = |names: &[&[u8]]| {
        controls
            .iter()
            .any(|item| !item.grouped && names.contains(&item.name))
    };
    if root(&[b"sectd"]) {
        return true;
    }
    values.iter().all(|value| match value {
        // Setting pageStart authors both a start number and restart mode.
        SectionValue::PageStart(_) => root(&[b"pgnstarts"]) && root(&[b"pgnrestart", b"pgncont"]),
        _ => root(section_control(*value).1),
    })
}

/// Resolve a retained section definition through the parser's actual body
/// boundaries. Inherited sections need not have separate definitions.
fn section_region<'a, 's>(
    package: &Package,
    layout: &'a SectionSource<'s>,
    bytes: &[u8],
    section: usize,
    values: &[SectionValue],
) -> Result<&'a [SectionControl<'s>], Error> {
    let breaks = &layout.breaks;
    let mut boundaries = package.raw().section_breaks().collect::<Vec<_>>();
    // Never discard an event bound to a definition. When all extra
    // events correspond to property text at their precise ordinals, the
    // remaining events must still match the physical body boundaries.
    if boundaries.len() == breaks.len() + layout.property_breaks.len()
        && !layout.property_breaks.is_empty()
    {
        let mut at = 0;
        boundaries.retain(|boundary| {
            let property = layout.property_breaks.binary_search(&at).is_ok();
            at += 1;
            !property || boundary.next_section.is_some()
        });
    }
    if breaks.len() != boundaries.len() {
        return Err(Error::unsupported_source(
            "section source boundaries do not match the main story",
        ));
    }
    let previous = if section == 0 {
        None
    } else {
        Some(
            boundaries
                .iter()
                .position(|b| b.next_section == Some(section))
                .ok_or(Error::unsupported_source(
                    "section definition has no matching body boundary",
                ))?,
        )
    };
    let start = match previous {
        Some(index) => {
            breaks
                .get(index)
                .ok_or(Error::unsupported_source(
                    "section source boundary is missing",
                ))?
                .end
        },
        None => 0,
    };
    let next = previous.map_or(0, |i| i + 1);
    let end = breaks.get(next).map_or(usize::MAX, |span| span.start);
    // Keep the parser's physical break ordinals intact. A result or
    // fallback can split the layout in another reader without adding
    // a native section, so the normal readback check cannot prove isolation.
    let unprojected_break = layout
        .unprojected_breaks
        .iter()
        .copied()
        .find(|&at| at >= start)
        .unwrap_or(usize::MAX);
    if unprojected_break < end {
        return Err(Error::unsupported_source(
            "a displayed RTF destination can split this section",
        ));
    }
    let first = layout
        .controls
        .partition_point(|item| item.span.start < start);
    let last = layout
        .controls
        .partition_point(|item| item.span.start < end);
    // A physical break can be inside a run. Closing braces, formatting
    // controls and skipped destinations do not prevent a later root reset
    // from taking effect. Never look through a second physical break.
    if let Some(boundary) = breaks.get(next) {
        let following_end = breaks
            .get(next + 1)
            .map_or(usize::MAX, |span| span.start)
            .min(unprojected_break);
        let following = layout.controls.get(last..).unwrap_or_default();
        let following = following
            .split_at(following.partition_point(|item| item.span.start < following_end))
            .0;
        let trailing = bytes.get(boundary.end..).is_some_and(|tail| {
            tail.iter()
                .all(|byte| byte.is_ascii_whitespace() || *byte == b'}')
        });
        if !trailing
            && (boundaries
                .get(next)
                .is_none_or(|b| b.next_section.is_none())
                || !independent_section(following, values))
        {
            return Err(Error::unsupported_source(
                "the following RTF section can inherit the edited page setup",
            ));
        }
    }
    layout
        .controls
        .get(first..last)
        .ok_or(Error::unsupported_source("invalid RTF section bounds"))
}

/// Apply `splices` to `input`; they must not overlap.
fn assemble(input: &str, mut splices: Vec<Splice>) -> Result<Vec<u8>, Error> {
    splices.sort_by_key(|splice| (splice.range.start, splice.range.end));
    for pair in splices.windows(2) {
        if let [left, right] = pair
            && right.range.start < left.range.end
        {
            return Err(Error::unsupported_source(
                "two RTF mark edits touch the same source bytes",
            ));
        }
    }
    let bytes = input.as_bytes();
    let outside = || Error::unsupported_source("an RTF mark splice falls outside the source");
    let mut out = Vec::with_capacity(input.len() + 64);
    let mut cursor = 0;
    for splice in splices {
        out.extend_from_slice(bytes.get(cursor..splice.range.start).ok_or_else(outside)?);
        out.extend_from_slice(splice.bytes.as_bytes());
        cursor = splice.range.end;
    }
    out.extend_from_slice(bytes.get(cursor..).ok_or_else(outside)?);
    Ok(out)
}

/// The candidate bytes of `marks` on `package`, before readback.
fn splice(package: &Package, input: &str, marks: &[Mark]) -> Result<Vec<u8>, Error> {
    let arena = Bump::new();
    let source = Source::new(package, input, &arena)?;
    if marks
        .iter()
        .any(|mark| matches!(mark, Mark::BookmarkName { .. } | Mark::SectionValues { .. }))
    {
        source.check_story_ownership()?;
    }
    let mut splices = Vec::new();
    let mut markers = marks
        .iter()
        .any(|m| {
            matches!(
                m,
                Mark::BookmarkName { .. }
                    | Mark::RemoveBookmark { .. }
                    | Mark::InsertBookmark { .. }
            )
        })
        .then(|| bookmark::Markers::collect(&source, package))
        .transpose()?;
    let mut paragraphs: Option<Vec<Range<usize>>> = None;
    let mut rows = None;
    let mut sections = None;
    for mark in marks {
        match mark {
            Mark::Picture {
                picture,
                width,
                height,
            } => {
                inline::picture_splices(&source, package, *picture, *width, *height, &mut splices)?;
            },
            Mark::Row { .. } | Mark::Cell { .. } => {
                let rows = match &rows {
                    Some(rows) => rows,
                    None => rows.insert(table::Rows::locate(&source, package)?),
                };
                rows.splice(&source, package, mark, &mut splices)?;
            },
            Mark::FieldLock { field, .. } | Mark::Hyperlink { field, .. } => {
                inline::field_splices(&source, package, *field, mark, &mut splices)?;
            },
            Mark::FieldInstruction { field, instruction } => {
                if marks
                    .iter()
                    .any(|mark| matches!(mark,Mark::FieldLock {field:i,..} if field==i))
                {
                    inline::field_splices(&source, package, *field, mark, &mut splices)?;
                    continue;
                }
                let group = field_group(&source, package, *field)?;
                source.check_destination_payload(group)?;
                splices.push(Splice {
                    range: group.word_span.end..group.range.end.saturating_sub(1),
                    bytes: format!("{{ {} }}", escape(instruction.trim())),
                });
            },
            Mark::BookmarkName { bookmark, name } => {
                let (start, end) = markers
                    .as_mut()
                    .ok_or(Error::Internal("missing RTF bookmark markers"))?
                    .locate(&source, package, *bookmark, Some(name))?;
                bookmark::rename(&source, start, name, &mut splices)?;
                if let Some(end) = end {
                    bookmark::rename(&source, end, name, &mut splices)?;
                }
            },
            Mark::RemoveBookmark { bookmark } => {
                let (start, end) = markers
                    .as_mut()
                    .ok_or(Error::Internal("missing RTF bookmark markers"))?
                    .locate(&source, package, *bookmark, None)?;
                splices.push(Splice {
                    range: start.range.clone(),
                    bytes: String::new(),
                });
                if let Some(end) = end {
                    splices.push(Splice {
                        range: end.range.clone(),
                        bytes: String::new(),
                    });
                }
            },
            Mark::InsertBookmark { paragraph, name } => {
                let ranges = match &paragraphs {
                    Some(ranges) => ranges,
                    None => paragraphs.insert(paragraph_ranges(package, input)?),
                };
                let range = ranges
                    .get(*paragraph)
                    .ok_or(Error::DestinationOutOfRange("paragraph"))?;
                // A point bookmark where the paragraph's text starts: after
                // its last root-level paragraph reset.
                let at = paragraph_text_start(&source, range);
                let escaped = escape(name);
                splices.push(Splice {
                    range: at..at,
                    bytes: format!("{{\\*\\bkmkstart {escaped}}}{{\\*\\bkmkend {escaped}}}"),
                });
            },
            Mark::ParagraphTabs { paragraph, stops } => {
                let ranges = match &paragraphs {
                    Some(ranges) => ranges,
                    None => paragraphs.insert(paragraph_ranges(package, input)?),
                };
                let range = ranges
                    .get(*paragraph)
                    .ok_or(Error::DestinationOutOfRange("paragraph"))?
                    .clone();
                tab_splices(&source, &range, stops, &mut splices);
            },
            Mark::SectionValues { section, values } => {
                let layout = sections.get_or_insert_with(|| SectionSource::collect(&source));
                let controls = section_region(package, layout, source.bytes(), *section, values)?;
                section_splices(&source, controls, values, &mut splices)?;
            },
        }
    }
    source.fallbacks.guard(&splices)?;
    let bytes = assemble(input, splices)?;
    if let Some(markers) = markers {
        let text = std::str::from_utf8(&bytes)
            .map_err(|_| Error::unsupported_source("invalid RTF bookmark text"))?;
        let arena = Bump::new();
        let edited = Source::new(package, text, &arena)?;
        markers.verify(&edited, package, marks)?;
    }
    Ok(bytes)
}

/// Where a paragraph's text starts in its segment: after its root-level
/// control words.
fn paragraph_text_start(source: &Source<'_>, range: &Range<usize>) -> usize {
    let bytes = source.bytes();
    let mut at = range.start;
    for (token, span) in source.tokens.iter().zip(&source.spans) {
        if span.start < range.start {
            continue;
        }
        if span.start >= range.end {
            break;
        }
        match token {
            Token::Control(_) => {
                let raw = bytes.get(span.clone()).unwrap_or_default();
                at = if bytes.get(span.end) == Some(&b' ') && !raw.ends_with(b" ") {
                    span.end + 1
                } else {
                    span.end
                };
            },
            Token::Text(text) if text.trim().is_empty() => at = span.end,
            _ => break,
        }
    }
    at
}

/// The runs of a paragraph, adjacent runs of equal formatting joined.
fn coalesced<'a>(
    paragraph: crate::text::Paragraph<'a>,
) -> Vec<(String, &'a crate::types::Formatting)> {
    let mut out: Vec<(String, &crate::types::Formatting)> = Vec::new();
    for run in paragraph.runs() {
        let format = run.format().raw();
        match out.last_mut() {
            Some((text, held)) if *held == format => text.push_str(run.text()),
            _ => out.push((run.text().to_owned(), format)),
        }
    }
    out
}

/// The readback expectations: the candidate reads as the source with the
/// marks applied, and nothing else changed.
fn verify(source: &Package, candidate: &Package, marks: &[Mark]) -> Result<(), Error> {
    let refuse = |what: &'static str| Err(Error::unsupported_source(what));
    if source.text() != candidate.text() {
        return refuse("the RTF mark edit changed the body text");
    }
    let before: Vec<_> = source.body().paragraphs().collect();
    let after: Vec<_> = candidate.body().paragraphs().collect();
    if before.len() != after.len() {
        return refuse("the RTF mark edit changed the paragraph count");
    }
    for (index, (left, right)) in before.iter().zip(&after).enumerate() {
        let mut expected = *left.format().raw();
        for mark in marks {
            if let Mark::ParagraphTabs { paragraph, stops } = mark
                && *paragraph == index
            {
                // A fresh table: `TabStops` equality also compares unused slots.
                expected.tab_stops = crate::TabStops::new();
                for stop in stops {
                    expected
                        .tab_stops
                        .push(*stop)
                        .map_err(|_error| Error::unsupported_source("too many RTF tab stops"))?;
                }
            }
        }
        if *right.format().raw() != expected {
            return refuse("an RTF paragraph's properties do not read back as staged");
        }
        // A bookmark boundary may split a run; runs compare coalesced.
        if coalesced(*left) != coalesced(*right) {
            return refuse("an RTF run does not read back unchanged");
        }
    }
    // Fields: the edited instructions, every other field unchanged.
    let fields_before = source.fields();
    let fields_after = candidate.fields();
    if fields_before.len() != fields_after.len() {
        return refuse("the RTF mark edit changed the field count");
    }
    for (index, (left, right)) in fields_before.iter().zip(fields_after).enumerate() {
        let mut expected_status = left.status;
        for mark in marks {
            if let Mark::FieldLock { field, locked } = mark
                && *field == index
            {
                expected_status.locked = *locked;
            }
        }
        if expected_status != right.status {
            return refuse("RTF field status does not match the staged change");
        }
        if left.result != right.result
            || left.position != right.position
            || left.owner != right.owner
            || left.range_end != right.range_end
            || left.result_events != right.result_events
        {
            return refuse("an RTF field changed its result or position");
        }
        let staged = marks.iter().find(|mark| matches!(mark,Mark::Hyperlink {field,..}|Mark::FieldInstruction {field,..} if *field==index));
        let matches = match staged {
            Some(Mark::Hyperlink { edits, .. }) => hyperlink::verify(left, right, edits),
            Some(Mark::FieldInstruction { instruction, .. }) => {
                right.instruction.trim() == instruction.trim()
            },
            _ => left.instruction == right.instruction && left.field_type == right.field_type,
        };
        if !matches {
            return refuse("the RTF field does not read back as staged");
        }
    }
    // Bookmarks: renamed, removed and inserted as staged.
    let mut expected: Vec<_> = source
        .model()
        .bookmarks()
        .bookmarks()
        .iter()
        .map(|bookmark| (bookmark.name.as_ref(), bookmark))
        .collect();
    let mut removed: Vec<usize> = Vec::new();
    let mut inserted: Vec<&str> = Vec::new();
    for mark in marks {
        match mark {
            Mark::BookmarkName { bookmark, name } => {
                if let Some(entry) = expected.get_mut(*bookmark) {
                    entry.0 = name.as_str();
                }
            },
            Mark::RemoveBookmark { bookmark } => removed.push(*bookmark),
            Mark::InsertBookmark { name, .. } => inserted.push(name),
            _ => {},
        }
    }
    let kept = expected
        .into_iter()
        .enumerate()
        .filter(|(index, _)| !removed.contains(index))
        .map(|(_, (name, bookmark))| {
            (
                name,
                bookmark.position,
                bookmark.content.as_ref(),
                bookmark.is_public,
                bookmark.first_column,
                bookmark.last_column,
            )
        });
    let observed = candidate
        .model()
        .bookmarks()
        .bookmarks()
        .iter()
        .filter(|bookmark| !inserted.contains(&bookmark.name.as_ref()))
        .map(|bookmark| {
            (
                bookmark.name.as_ref(),
                bookmark.position,
                bookmark.content.as_ref(),
                bookmark.is_public,
                bookmark.first_column,
                bookmark.last_column,
            )
        });
    if !kept.eq(observed) {
        return refuse("the RTF bookmarks do not read back as staged");
    }
    for name in inserted {
        if !candidate.model().bookmarks().contains(name) {
            return refuse("an inserted RTF bookmark does not read back");
        }
    }
    // Sections: the edited page setup, every other section unchanged.
    let sections_before = source.sections();
    let sections_after = candidate.sections();
    if sections_before.len() != sections_after.len() {
        return refuse("the RTF mark edit changed the section count");
    }
    for (index, (left, right)) in sections_before.iter().zip(sections_after).enumerate() {
        let mut expected = left.properties.clone();
        for mark in marks {
            if let Mark::SectionValues { section, values } = mark
                && *section == index
            {
                for value in values {
                    value.apply(&mut expected);
                }
            }
        }
        if format!("{expected:?}") != format!("{:?}", right.properties)
            || format!("{:?}", left.headers_footers) != format!("{:?}", right.headers_footers)
        {
            return refuse("an RTF section does not read back as staged");
        }
    }
    let same_tables = table::verify(source, candidate, marks);
    let same = same_tables
        && inline::verify_pictures(source, candidate, marks)
        && source.shapes().len() == candidate.shapes().len()
        && source.notes().len() == candidate.notes().len()
        && source.annotations().len() == candidate.annotations().len()
        && source.revisions().len() == candidate.revisions().len()
        && source.objects().len() == candidate.objects().len()
        && source
            .opaque()
            .iter()
            .map(|node| (node.kind(), node.source()))
            .eq(candidate
                .opaque()
                .iter()
                .map(|node| (node.kind(), node.source())))
        && source.model().unknown_syntax_markers() == candidate.model().unknown_syntax_markers();
    if !same {
        return refuse("the RTF mark edit changed tables, drawings, notes or other content");
    }
    Ok(())
}

/// Publish `marks` on `source`.
pub(super) fn commit(
    source: Package,
    marks: &[Mark],
    operation_count: usize,
) -> Result<Commit, Error> {
    let source_bytes = source.source_bytes().ok_or(Error::unsupported_operation(
        "snapshot has no exact RTF source",
    ))?;
    if crate::compressed::is_compressed_rtf(source_bytes) {
        return Err(Error::unsupported_source(
            "RTF mark edits refuse compressed RTF",
        ));
    }
    let input = std::str::from_utf8(source_bytes).map_err(|_error| {
        Error::unsupported_source("RTF mark edits require an ASCII or UTF-8 transport")
    })?;
    let bytes = splice(&source, input, marks)?;
    if bytes == source_bytes {
        // An unchanged spelling is only a no-op if it already expresses
        // every requested value, including implicit and grouped properties.
        verify(&source, &source, marks)?;
        return Ok(Commit::new(
            source.clone(),
            source,
            operation_count,
            Vec::new(),
        ));
    }
    super::ensure_changed_publication_allowed(&source)?;
    let candidate = Package::from_bytes_with_options(&bytes, source.options())
        .map_err(|_error| Error::unsupported_source("the RTF mark edit does not parse as RTF"))?;
    verify(&source, &candidate, marks)?;
    let delta = vec![Change::RootTransfer {
        vocabulary: "mark.transfer",
        effect: "body:marks".to_owned(),
        before: source_bytes.to_vec(),
        after: bytes,
    }];
    Ok(Commit::new(source, candidate, operation_count, delta))
}
