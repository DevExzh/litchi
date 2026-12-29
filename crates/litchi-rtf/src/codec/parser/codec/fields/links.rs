//! Source ranges of the instruction and displayed runs of one hyperlink.

mod cache;
mod loss;

use super::super::{ControlWord, Parser, State, Token, font_size};
use super::SmallVec;
use crate::UnderlineStyle;
use crate::model::provenance::visibility::{Styles, Visibility};
use crate::model::provenance::{LinkFormat, LinkPart, LinkRange, LinkSpan};

#[derive(Default)]
pub(super) struct Capture {
    spans: SmallVec<[LinkSpan; 2]>,
    format: LinkFormat,
    visibility: Visibility,
    stack: SmallVec<[(LinkFormat, Story, Visibility); 3]>,
    ranges: Vec<LinkRange>,
    story: Story,
    rich: bool,
    inherited_hidden: bool,
    loss: loss::Loss,
}

/// The field keyword can itself span several runs. Start tracking offsets
/// at the token that completes it, before the first possible operand.
pub(super) fn keyword(matched: &mut usize, link: &mut Option<Capture>, text: &[u8]) {
    for &b in text {
        if *matched == 0 && b.is_ascii_whitespace() {
            continue;
        }
        if b"HYPERLINK".get(*matched) != Some(&b.to_ascii_uppercase()) {
            *matched = usize::MAX;
            return;
        }
        *matched += 1;
        if *matched == 9 {
            *link = Some(Capture::default());
            break;
        }
    }
}

/// Nested fields and shapes are parsed as result events. Other destinations
/// have independent text stories, even inside a formatting group.
#[rustfmt::skip]
pub(in super::super) fn destination(token: Option<&Token<'_>>) -> bool {
    use ControlWord as C;
    let Some(Token::Control(word)) = token else { return false };
    matches!(word,
        C::IgnorableDestination |
        C::FontTable | C::ColorTable | C::StyleSheet | C::Info | C::DefaultCharacterProperties(_)
        | C::DefaultParagraphProperties(_) | C::LegacySectionNumberingLevel(_) |
        C::LegacyParagraphNumbering(_) | C::LegacyNumberingTextBefore |
        C::LegacyNumberingTextAfter | C::GeneratedListText | C::LegacyGeneratedListText |
        C::ParagraphGroupTable | C::ParagraphGroup | C::Picture | C::PictureProperties(_) |
        C::ShapeBinaryValue(_) | C::ShapeThemeValue(_) | C::ShapeResult(_) | C::Object |
        C::InvalidObjectDestinationParameter | C::Result |
        C::InvalidObjectResultDestinationParameter | C::ObjectClass | C::DocumentVariable |
        C::UserProperties | C::PropertyName | C::StaticValue | C::LinkValue | C::ObjectName |
        C::ObjectData | C::BlipUid | C::FieldInstruction | C::FieldResult | C::FormField |
        C::DataField | C::FormFieldName | C::FormFieldFormat | C::FormFieldDefaultText |
        C::FormFieldHelpText | C::FormFieldStatusText | C::FormFieldEntryMacro |
        C::FormFieldExitMacro | C::FormFieldListEntry | C::Generator | C::RevisionSaveTable |
        C::XmlNamespaceTable | C::XmlNamespace(_) | C::XmlOpen | C::XmlClose |
        C::XmlAttributeGroup | C::XmlAttribute(_) | C::XmlAttributeNamespace(_) |
        C::XmlAttributeName | C::XmlAttributeValue | C::FactoidName | C::MoveFromStart |
        C::MoveFromEnd | C::MoveToStart | C::MoveToEnd | C::MathZoneInline | C::MathZoneDisplay |
        C::ProtectionRangeStart | C::ProtectionRangeEnd | C::ObjectAlias | C::ObjectSection |
        C::ObjectTime | C::KinsokuFollowing | C::KinsokuLeading | C::ShapeHyperlink |
        C::ShapeHyperlinkLocation | C::ShapeHyperlinkSource | C::ShapeHyperlinkFriendlyName |
        C::ThemeData | C::ColorSchemeMapping | C::LatentStyles | C::LatentStyleExceptions |
        C::DataStore | C::MailMerge | C::MailMergeConnectString | C::MailMergeConnectStringData |
        C::MailMergeDataSource | C::MailMergeHeaderSource | C::MailMergeQuery |
        C::MailMergeDataSourceObject | C::MailMergeFilter | C::MailMergeFieldMapData |
        C::MailMergeMappedName | C::MailMergeName | C::MailMergeRecipientData | C::MailMergeSort |
        C::MailMergeTable | C::MailMergeUdl | C::MailMergeUdlData | C::MailMergeUniqueTag |
        C::MathProperties | C::Password | C::PasswordHash | C::ProtectionUserTable | C::NextFile |
        C::DocumentTemplate | C::WindowCaption | C::XslTransform | C::StyleListFilter(_) |
        C::WriteReservation(_) | C::WriteReservationHash(_) | C::HtmlTag(_) | C::IndexEntry |
        C::IndexReplacementText | C::IndexBookmarkRange | C::IndexYomi | C::IndexPronunciation |
        C::TableOfContentsEntry | C::TableOfContentsEntryNoPage | C::FontAlternateName |
        C::FontNonTaggedName | C::FontPanose | C::FontEmbedded | C::FontFile | C::FileTable |
        C::FileEntry | C::UnicodeAlternate | C::UnicodeAlternateDestination |
        C::NestedTableProperties(_) | C::NoNestedTables(_) | C::ListTable | C::List | C::ListName
        | C::ListStyleName | C::ListPicture(_) | C::ListOverrideTable | C::ListOverride |
        C::ListOverrideLevel | C::ListLevel | C::ListNumberText | C::ListLevelNumbers | C::Header
        | C::HeaderFirst | C::HeaderLeft | C::HeaderRight | C::Footer | C::FooterFirst |
        C::FooterLeft | C::FooterRight | C::Footnote | C::Endnote | C::FootnoteSeparator |
        C::FootnoteContinuationSeparator | C::FootnoteContinuationNotice | C::EndnoteSeparator |
        C::EndnoteContinuationSeparator | C::EndnoteContinuationNotice | C::BookmarkStart |
        C::BookmarkEnd | C::Annotation | C::AnnotationDate | C::AnnotationAuthor |
        C::AnnotationInitials | C::AnnotationReference | C::AnnotationParent |
        C::AnnotationRangeStart | C::AnnotationRangeEnd | C::AnnotationIcon | C::AnnotationTime |
        C::RevisionTable | C::ShapeInstance | C::ShapeProperty | C::ShapePropertyName |
        C::ShapePropertyValue | C::ShapeText(_) | C::LegacyDrawingObject | C::LegacyTextBox |
        C::LegacyTextBoxText | C::BackgroundDestination(_) | C::Title | C::Subject | C::Author |
        C::Manager | C::Company | C::Operator | C::Category | C::Keywords | C::Comment |
        C::DocComment | C::HyperlinkBase | C::CreationTime | C::RevisionTime | C::PrintTime |
        C::BackupTime | C::ShapePicture(_) | C::NonShapePicture(_)
    ) || Parser::is_math_scoped_control(word)
}

#[derive(Clone, Copy, Default, PartialEq)]
enum Story {
    #[default]
    Label,
    Math,
    Object,
    Alternate,
}

impl Parser<'_> {
    fn link_styles(&self) -> &Styles {
        self.link_styles
            .get_or_init(|| Styles::new(self.stylesheet.styles(), &self.style_declarations))
    }
}

impl Capture {
    /// Only these destinations supply displayed text. In particular, entering
    /// an object does not expose its class, data or any other private groups.
    pub(super) fn skip_group(&mut self, parser: &Parser<'_>) -> bool {
        use ControlWord as C;
        let next = parser.tokens.get(parser.pos + 1);
        let story = match parser.nested_control_word() {
            Some(C::Result) if self.story == Story::Object => Story::Label,
            _ if self.story == Story::Object => return true,
            Some(C::Object) => Story::Object,
            Some(C::MathZoneInline | C::MathZoneDisplay) => Story::Math,
            Some(C::UnicodeAlternate) => Story::Alternate,
            Some(C::UnicodeAlternateDestination) if self.story == Story::Alternate => Story::Label,
            Some(C::ShapePicture(_)) => Story::Label,
            Some(word) if self.story == Story::Math && math_text(word) => Story::Math,
            _ if destination(next) => return true,
            Some(C::Field) => return false, // consumed as one nested event
            _ => {
                self.stack.push((self.format, self.story, self.visibility));
                return false;
            },
        };
        self.loss.destination(parser, parser.pos);
        self.rich |= story != Story::Object;
        self.stack.push((self.format, self.story, self.visibility));
        self.story = story;
        false
    }

    pub(super) fn drawing(&mut self, capture: &mut super::DrawingStoryCapture<'_>) {
        if capture.link_deletion.is_some() || self.format.deleted {
            // A drawing occupies a zero-width position in the cached text.
            let at = capture.story_offset as u32;
            self.ranges.push(LinkRange {
                field: 0,
                bytes: at..at,
                hidden: None,
                deleted: true,
            });
        }
        for token in [capture.link_deletion.take(), capture.link_insertion.take()]
            .into_iter()
            .flatten()
        {
            self.loss.omit(token);
        }
    }

    pub(super) fn object_metadata(&self) -> bool {
        self.story == Story::Object
    }

    pub(super) fn hidden(&self) -> bool {
        self.visibility.hidden() || self.object_metadata()
    }

    pub(super) fn empty_label(&self, len: usize) -> bool {
        len == 0
            || self.ranges.first().is_some_and(|r| {
                r.hidden == Some(true) && r.bytes.start == 0 && r.bytes.end as usize == len
            })
    }

    pub(super) fn start(
        &mut self,
        parser: &Parser<'_>,
        format: crate::Formatting,
    ) -> crate::Result<()> {
        let state = parser.current_state()?;
        self.visibility = Visibility::new(
            parser.link_styles(),
            state.paragraph.paragraph_style,
            format.character_style,
            state.explicit_visibility.then_some(format.hidden),
        );
        self.format = LinkFormat::inherited(format);
        // A visible override needs an explicit reset even if only the
        // enclosing style hides text.
        self.inherited_hidden = format.hidden || self.visibility.style_hidden();
        self.loss.start(crate::Formatting {
            hidden: self.visibility.hidden(),
            ..format
        });
        self.stack.clear();
        self.story = Story::Label;
        Ok(())
    }

    // A result can contain several sibling groups and a nested field.
    // Only tokens that produced the retained text are editable.
    pub(super) fn observe(
        &mut self,
        parser: &Parser<'_>,
        token: usize,
        result: bool,
        before: usize,
        after: usize,
    ) {
        if before == after {
            if result {
                match parser.tokens.get(token) {
                    Some(Token::OpenBrace) if parser.pos != token + 1 => {
                        self.loss.destination(parser, token);
                        if !self.rich
                            && let Some(bytes) = parser.token_bytes(&(token..parser.pos))
                        {
                            self.spans.push(LinkSpan {
                                field: 0,
                                bytes,
                                part: LinkPart::Destination,
                            });
                        }
                    },
                    Some(Token::CloseBrace) => {
                        self.loss.close(self.stack.len());
                        if let Some((f, story, visibility)) = self.stack.pop() {
                            self.visibility = visibility;
                            self.format = f;
                            self.story = story;
                        }
                    },
                    Some(Token::Control(control)) => self.control(parser, control, token),
                    _ => {},
                }
            }
            return;
        }
        if result {
            self.loss.text();
            // Preserve the complete cache for conversion. Record ranges as
            // the decoder appends text, before discarding editable spans.
            let hidden = self.visibility.hidden();
            let hidden = (hidden || self.inherited_hidden).then_some(hidden);
            let deleted = self.format.deleted;
            if !self.object_metadata() && (hidden.is_some() || deleted) {
                if let Some(last) = self.ranges.last_mut()
                    && last.hidden == hidden
                    && last.deleted == deleted
                    && last.bytes.end as usize == before
                {
                    last.bytes.end = after as u32;
                } else {
                    self.ranges.push(LinkRange {
                        field: 0,
                        bytes: before as u32..after as u32,
                        hidden,
                        deleted,
                    });
                }
            }
            if self.rich {
                return;
            }
        }
        let Some(bytes) = parser.token_bytes(&(token..parser.pos)) else {
            return;
        };
        if result && self.hidden() {
            self.spans.push(LinkSpan {
                field: 0,
                bytes,
                part: LinkPart::Destination,
            });
            return;
        }
        if let Some(last) = self.spans.last_mut()
            && last.bytes.end == bytes.start
        {
            match &mut last.part {
                LinkPart::Text(format) if result && *format == self.format => {
                    last.bytes.end = bytes.end;
                    return;
                },
                _ => {},
            }
        }
        let part = if result {
            LinkPart::Text(self.format)
        } else {
            LinkPart::Instruction(before as u16..=(after - 1) as u16)
        };
        self.spans.push(LinkSpan {
            field: 0,
            bytes,
            part,
        });
    }

    pub(super) fn empty(&mut self, at: usize) {
        if !self.hidden()
            && at > 0
            && !self
                .spans
                .iter()
                .any(|s| matches!(s.part, LinkPart::Text(_)))
        {
            self.spans.push(LinkSpan {
                field: 0,
                bytes: at..at,
                part: LinkPart::Text(LinkFormat::default()),
            });
        }
    }

    pub(super) fn cache(
        &mut self,
        bytes: std::ops::Range<usize>,
        data: &[u8],
        code: &crate::HyperlinkCode<'_>,
    ) {
        if let Some(part) = cache::part(data, code) {
            self.spans.push(LinkSpan {
                field: 0,
                bytes,
                part,
            });
        }
    }

    pub(super) fn finish(
        mut self,
        index: usize,
        parser: &mut Parser<'_>,
        owner: crate::FieldOwner,
    ) {
        if owner == crate::FieldOwner::Body {
            self.loss.finish(parser);
        }
        for mut range in self.ranges {
            range.field = index as u16;
            parser.text_provenance.link_ranges.push(range);
        }
        let spans = &mut parser.text_provenance.links;
        if self.rich {
            self.spans
                .retain(|span| !matches!(span.part, LinkPart::Text(_)));
        }
        spans.extend(self.spans.into_iter().map(|mut span| {
            span.field = index as u16;
            span
        }));
    }

    fn control(&mut self, parser: &Parser<'_>, word: &ControlWord<'_>, token: usize) {
        self.visibility.control(word, parser.link_styles());
        let f = &mut self.format;
        match *word {
            ControlWord::Plain => {
                *f = LinkFormat {
                    deleted: f.deleted,
                    ..LinkFormat::default()
                };
                self.loss.control(word, token, self.stack.len());
            },
            ControlWord::Hidden(_) => {
                self.loss.control(word, token, self.stack.len());
            },
            ControlWord::Deleted(value) => {
                f.deleted = value;
                if value {
                    self.loss.omit(token);
                }
            },
            ControlWord::Revised(true) => self.loss.omit(token),
            // These describe the revision or destination, never the run.
            ControlWord::RevisionAuthor(_)
            | ControlWord::DeletedRevisionAuthor(_)
            | ControlWord::RevisionDate(_)
            | ControlWord::DeletedRevisionDate(_)
            | ControlWord::IgnorableDestination
            | ControlWord::MathZoneInline
            | ControlWord::MathZoneDisplay
            | ControlWord::UnicodeAlternate
            | ControlWord::UnicodeAlternateDestination
            | ControlWord::ShapePicture(_)
            | ControlWord::Object
            | ControlWord::Result => {},
            _ if self.story == Story::Math && Parser::is_math_scoped_control(word) => {},
            ControlWord::Bold(b) => f.bold = Some(b),
            ControlWord::Italic(b) => f.italic = Some(b),
            ControlWord::FontSize(n) => {
                f.size = font_size(n).ok();
                if f.size.is_none() {
                    self.loss.omit(token);
                }
            },
            ControlWord::FontNumber(n) => {
                f.font = u16::try_from(n).ok();
                if !f
                    .font
                    .is_some_and(|id| parser.font_table.borrow().is_defined(id))
                {
                    self.loss.omit(token);
                }
            },
            ControlWord::ColorForeground(n) => {
                f.color = u16::try_from(n).ok();
                if n != 0
                    && f.color
                        .is_none_or(|id| parser.color_table.borrow().get(id).is_none())
                {
                    self.loss.omit(token);
                }
            },
            ControlWord::Page(_) | ControlWord::FootnoteNumber(_) | ControlWord::AnnotationMark => {
                self.loss.omit(token)
            },
            ControlWord::Underline(true) => f.underline = Some(UnderlineStyle::Single),
            ControlWord::Underline(false) | ControlWord::UnderlineNone => {
                f.underline = Some(UnderlineStyle::None)
            },
            _ => {
                let line = self.loss.control(word, token, self.stack.len());
                if line != UnderlineStyle::None {
                    f.underline = Some(line);
                }
            },
        }
    }
}

// Walk equation layout and run groups, leaving property groups and the
// fallback picture out of the cached text.
fn math_text(word: ControlWord<'_>) -> bool {
    matches!(word, ControlWord::MathRun | ControlWord::MathMatrixRow)
        || Parser::math_structure_kind(&word).is_some()
        || Parser::math_element_role(&word).is_some()
}
