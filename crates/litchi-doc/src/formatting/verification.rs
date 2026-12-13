//! Compare the original and re-opened CHPX intervals, independently of
//! the runs that the compatibility reader coalesces for addressing.
use super::underline::WriterUnderline;
use super::{FormatChecks as F, RunFormatting, RunValue, resolution::resolve_with_table};
use crate::body_text::CharacterValue;
use crate::package::{Error, Result, UnsupportedStructure};
use crate::parts::chp::{CharacterProperties, HighlightColor, UnderlineStyle};
use crate::parts::styles::{StyleKind, StyleSheet};
use crate::sprm::{Grpprl, SprmRef};
use crate::sprm_operations::{SPRM_C_ISTD, get_sprm_operation, get_sprm_type};
use crate::{CpRange, Document};

/// An intended character property in a staged edit.
#[derive(Debug, Clone, Copy)]
pub enum CharacterSetting<'a> {
    /// Inherit the explicitly selected paragraph style.
    ParagraphStyle(u16),
    /// Direct bold.
    Bold(bool),
    /// Direct italic.
    Italic(bool),
    /// A typed run assignment.
    Run(RunValue),
    /// Size, font, colour or character style.
    Value(CharacterValue<'a>),
}

/// Corresponding logical ranges before and after a formatting edit.
/// Ranges may differ in length if the edit also replaces text.
#[derive(Debug, Clone)]
pub struct FormattingRange<'a> {
    /// The complete original selection.
    pub before: CpRange,
    /// The same selection in the staged document.
    pub after: CpRange,
    /// Only these properties may change in the selection.
    pub settings: Vec<CharacterSetting<'a>>,
}

pub(crate) fn unsupported(property: &'static str) -> Error {
    Error::UnsupportedStructure(UnsupportedStructure::CharacterFormatting { property })
}

#[derive(Default, Clone, PartialEq, Eq)]
struct Display {
    props: CharacterProperties,
    other_underline: Option<u8>,
    word_mode: Option<bool>,
    unverified_languages: F,
    relative_size: bool,
}

impl Display {
    fn native(span: &RunFormatting) -> Self {
        Self {
            props: span.properties.clone(),
            other_underline: span.unmodeled_underline,
            word_mode: None,
            unverified_languages: F::empty(),
            relative_size: span.unresolved_size,
        }
    }

    // Use the shared operand decoder, but keep Writer's ordering. Direct
    // operands survive CPlain and omitted properties in a character style.
    // The toggle and language machines supply their own ordered results.
    fn apply(&mut self, sp: &SprmRef<'_>) -> Result<()> {
        if get_sprm_type(sp.opcode) != 2 {
            return Ok(());
        }
        match get_sprm_operation(sp.opcode) {
            0x30
            | 0x32
            | 0x33
            | 0x35..=0x37
            | 0x3a..=0x3c
            | 0x41
            | 0x53
            | 0x5c
            | 0x5d
            | 0x5f
            | 0x6d
            | 0x6e
            | 0x73
            | 0x74 => return Ok(()),
            0x31 | 0x47 | 0x4c => return Err(unsupported("rStyle")),
            0x3e | 0x77 => return Ok(()),
            0x43 => self.relative_size = false,
            0x44 | 0x4d => {
                self.relative_size |= sp.operand_bytes().iter().any(|b| *b != 0);
                return Ok(());
            },
            0x3f | 0x46 | 0x49 | 0x4a => return Err(unsupported("size")),
            0x70 if sp.operand_dword() == Some(u32::MAX) => {
                self.props.color = None;
                return Ok(());
            },
            _ => {},
        }
        CharacterProperties::apply_sprm(&mut self.props, sp, &mut Default::default())
    }

    fn office(
        styles: Option<&StyleSheet>,
        paragraph: Option<u16>,
        group: &[u8],
        span: &RunFormatting,
        table: &[u8],
    ) -> Result<Self> {
        let mut direct = Self::default();
        if !table.is_empty() {
            for sp in Grpprl::parse(table)?.iter() {
                direct.apply(&sp)?;
            }
        }
        direct.apply_style(styles, paragraph, StyleKind::Paragraph)?;
        let mut displayed = direct.clone();
        for sp in Grpprl::parse(group)?.iter() {
            if sp.opcode == SPRM_C_ISTD {
                displayed = direct.clone();
                displayed.props.style_index = sp.operand_word();
                displayed.apply_style(styles, sp.operand_word(), StyleKind::Character)?;
            } else {
                direct.apply(&sp)?;
                displayed.apply(&sp)?;
            }
        }
        let line = WriterUnderline::resolve(styles, paragraph, group, table)?;
        let code = line.code.unwrap_or(0);
        let p = &mut displayed.props;
        let pattern = UnderlineStyle::from_wire(code);
        p.underline = pattern.unwrap_or_default();
        displayed.other_underline = pattern.is_none().then_some(code);
        displayed.word_mode = Some(line.words);
        p.underline_color = line.color;
        let flags = span.toggles.office;
        p.is_bold = Some(flags.contains(F::BOLD));
        p.is_italic = Some(flags.contains(F::ITALIC));
        p.is_bold_bidi = Some(flags.contains(F::BOLD_CS));
        p.is_italic_bidi = Some(flags.contains(F::ITALIC_CS));
        p.is_strikethrough = Some(flags.contains(F::STRIKE));
        p.is_double_strikethrough = Some(flags.contains(F::DOUBLE_STRIKE));
        p.is_vanish = Some(flags.contains(F::HIDDEN));
        p.is_small_caps = Some(flags.contains(F::SMALL_CAPS));
        p.is_all_caps = Some(flags.contains(F::CAPS));
        // Do not accept a style projection as evidence of a direct
        // language assignment. Re-evaluate the stored script operands.
        let proofing = super::proofing::Proofing::resolve(styles, paragraph, group, table)?;
        [p.language_id, p.language_id_fe, p.language_id_bidi] = proofing.displayed;
        displayed.unverified_languages = proofing.needs_literal;
        Ok(displayed)
    }

    fn apply_style(
        &mut self,
        styles: Option<&StyleSheet>,
        index: Option<u16>,
        kind: StyleKind,
    ) -> Result<()> {
        if let Some((sheet, index)) = styles.zip(index)
            && let Some(style) = sheet.get(index).filter(|s| s.kind == kind)
        {
            for layer in sheet.style_chain(style) {
                if let Some(group) = layer.character_properties() {
                    for sp in Grpprl::parse(group)?.iter() {
                        self.apply(&sp)?;
                    }
                }
            }
        }
        Ok(())
    }

    fn check(
        mut self,
        after: &Self,
        doc: &Document,
        settings: &[CharacterSetting<'_>],
    ) -> Result<()> {
        let a = &after.props;
        let b = &mut self.props;
        // Erase only the differences we have proved intentional. Equality
        // below then covers the complete remaining character state, including
        // character decoration, kerning, position, all script fonts and sizes.
        macro_rules! check {
            ($key:literal,$matches:expr,$field:ident) => {{
                if !$matches {
                    return Err(unsupported($key));
                }
                b.$field = a.$field;
            }};
        }
        for setting in settings {
            match *setting {
                CharacterSetting::ParagraphStyle(_) => {},
                CharacterSetting::Bold(v) => {
                    check!("bold", a.is_bold.unwrap_or(false) == v, is_bold)
                },
                CharacterSetting::Italic(v) => {
                    check!("italic", a.is_italic.unwrap_or(false) == v, is_italic)
                },
                CharacterSetting::Value(CharacterValue::Size(v)) => {
                    check!(
                        "size",
                        !after.relative_size && a.font_size == Some(v),
                        font_size
                    );
                    self.relative_size = false;
                },
                CharacterSetting::Value(CharacterValue::Color(v)) => {
                    check!("color", a.color.map(|(r, g, b)| [r, g, b]) == v, color)
                },
                CharacterSetting::Value(CharacterValue::Font(v)) => {
                    let font = a.font_index.ok_or_else(|| unsupported("font"))?;
                    check!("font", doc.font_name(font)? == Some(v), font_index);
                },
                CharacterSetting::Value(CharacterValue::Style(v)) => {
                    check!("rStyle", a.style_index.unwrap_or(10) == v, style_index)
                },
                CharacterSetting::Run(value) => match value {
                    RunValue::DoubleStrike(v) => check!(
                        "dstrike",
                        a.is_double_strikethrough.unwrap_or(false) == v,
                        is_double_strikethrough
                    ),
                    RunValue::Hidden(v) => check!(
                        "hidden",
                        a.is_vanish.or(a.is_hidden).unwrap_or(false) == v,
                        is_vanish
                    ),
                    RunValue::Highlight(v) => check!(
                        "highlight",
                        a.highlight.unwrap_or(HighlightColor::None) == v,
                        highlight
                    ),
                    RunValue::Spacing(v) => check!(
                        "charSpacing",
                        a.char_spacing.unwrap_or(0) == v,
                        char_spacing
                    ),
                    RunValue::LatinLanguage(v) => {
                        check!(
                            "lang.latin",
                            !after.unverified_languages.contains(F::LATIN_LANGUAGE)
                                && a.language_id == Some(v),
                            language_id
                        );
                        self.unverified_languages.remove(F::LATIN_LANGUAGE);
                    },
                    RunValue::EastAsianLanguage(v) => {
                        check!(
                            "lang.ea",
                            !after.unverified_languages.contains(F::EAST_ASIAN_LANGUAGE)
                                && a.language_id_fe == Some(v),
                            language_id_fe
                        );
                        self.unverified_languages.remove(F::EAST_ASIAN_LANGUAGE);
                    },
                    RunValue::ComplexScriptLanguage(v) => {
                        check!(
                            "lang.cs",
                            !after
                                .unverified_languages
                                .contains(F::COMPLEX_SCRIPT_LANGUAGE)
                                && a.language_id_bidi == Some(v),
                            language_id_bidi
                        );
                        self.unverified_languages.remove(F::COMPLEX_SCRIPT_LANGUAGE);
                    },
                    RunValue::Underline(v) => {
                        check!(
                            "underline",
                            after.other_underline.is_none() && a.underline == v,
                            underline
                        );
                        if after
                            .word_mode
                            .is_some_and(|words| words != (v == UnderlineStyle::WordsOnly))
                        {
                            return Err(unsupported("wordMode"));
                        }
                        self.word_mode = after.word_mode;
                        self.other_underline = None;
                    },
                },
            }
        }
        if self != *after {
            return Err(unsupported(self.difference(after)));
        }
        Ok(())
    }

    fn difference(&self, after: &Self) -> &'static str {
        let a = &self.props;
        let b = &after.props;
        macro_rules! different {
            ($($field:ident => $key:literal),*) => {$(
                if a.$field!=b.$field {return $key}
            )*};
        }
        different!(is_strikethrough=>"strike",is_double_strikethrough=>"dstrike",is_bold=>"bold",is_italic=>"italic",
            is_all_caps=>"caps",is_small_caps=>"smallCaps",is_vanish=>"hidden",is_hidden=>"hidden",
            color=>"color",underline=>"underline",underline_color=>"underlineColor",highlight=>"highlight",
            font_size=>"size",font_size_bidi=>"size.cs",font_index=>"font",font_index_fe=>"font.ea",
            font_index_other=>"font.other",font_index_bidi=>"font.cs",is_bold_bidi=>"bold.cs",is_italic_bidi=>"italic.cs",
            position=>"position",vertical_position=>"vertAlign",char_spacing=>"charSpacing",kerning=>"kerning",
            language_id=>"lang.latin",language_id_fe=>"lang.ea",language_id_bidi=>"lang.cs",style_index=>"rStyle");
        if self.word_mode != after.word_mode {
            return "wordMode";
        }
        if self.relative_size != after.relative_size {
            return "size";
        }
        if self.other_underline != after.other_underline {
            return "underline";
        }
        "character formatting"
    }
}

struct State {
    native: Display,
    office: Display,
}

impl State {
    fn at(
        doc: &Document,
        cp: u32,
        group: &[u8],
        settings: &[CharacterSetting<'_>],
    ) -> Result<Self> {
        let owner = doc.formatting_paragraph_at(cp)?;
        let table = match owner {
            Some(p) if p.in_table => doc.formatting_table_at(cp, p)?,
            _ => Vec::new(),
        };
        let mut paragraph = owner.and_then(|p| p.style_index);
        let mut styled = None;
        for setting in settings {
            match setting {
                CharacterSetting::ParagraphStyle(index) => paragraph = Some(*index),
                CharacterSetting::Value(CharacterValue::Style(index)) => {
                    styled = Some(crate::tracked_revision::RevisionEditor::group_with_style(
                        group, *index,
                    )?);
                },
                _ => {},
            }
        }
        let group = styled.as_deref().unwrap_or(group);
        let styles = doc.stylesheet();
        let span = resolve_with_table(styles, paragraph, group, true, &table)?;
        // An invalid toggle on the assigned key can be overwritten, but
        // every unassigned key must be understood on both sides.
        let mut unknown = span.toggles.unknown;
        for setting in settings {
            match setting {
                CharacterSetting::Bold(_) => unknown.remove(F::BOLD),
                CharacterSetting::Italic(_) => unknown.remove(F::ITALIC),
                CharacterSetting::Run(RunValue::DoubleStrike(_)) => {
                    unknown.remove(F::DOUBLE_STRIKE)
                },
                CharacterSetting::Run(RunValue::Hidden(_)) => unknown.remove(F::HIDDEN),
                _ => {},
            }
        }
        if !unknown.is_empty() {
            let property = if span.properties.style_index.is_some() {
                "rStyle"
            } else {
                [
                    (F::BOLD, "bold"),
                    (F::ITALIC, "italic"),
                    (F::STRIKE, "strike"),
                    (F::DOUBLE_STRIKE, "dstrike"),
                    (F::HIDDEN, "hidden"),
                    (F::SMALL_CAPS, "smallCaps"),
                    (F::CAPS, "caps"),
                    (F::BOLD_CS, "bold.cs"),
                    (F::ITALIC_CS, "italic.cs"),
                ]
                .into_iter()
                .find(|(flag, _)| unknown.contains(*flag))
                .map_or("rStyle", |(_, key)| key)
            };
            return Err(unsupported(property));
        }
        // Writer can suppress direct character formatting that ends at
        // a TOC start and includes the preceding paragraph mark. Splitting
        // that CHPX can expose previously hidden colour and vanish operands.
        let office = if !group.is_empty() && doc.ends_at_contents_field(cp) {
            let inherited = resolve_with_table(styles, paragraph, &[], true, &table)?;
            Display::office(styles, paragraph, &[], &inherited, &table)?
        } else {
            Display::office(styles, paragraph, group, &span, &table)?
        };
        Ok(Self {
            office,
            native: Display::native(&span),
        })
    }
}

impl Document {
    fn ends_at_contents_field(&self, cp: u32) -> bool {
        use crate::parts::fields::{FieldStory, FieldType};

        let Some(table) = self.fields_table() else {
            return false;
        };
        let Some((range, _)) = self.formatting_group_at(cp) else {
            return false;
        };
        self.formatting_mark(range.end() - 1).is_some()
            && table.fields(FieldStory::Main).iter().any(|field| {
                field.start_cp == range.end() && field.field_type == FieldType::TableOfContents
            })
    }

    /// Verify the effective properties of a staged character edit. Both
    /// documents must use the same stylesheet and font table. Supply the
    /// corresponding ranges in ascending order, without overlaps.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for an unverified assignment, unintended
    /// formatting change, ambiguous range or unsupported modifier.
    pub fn verify_character_formatting(
        &self,
        after: &Document,
        ranges: &[FormattingRange<'_>],
    ) -> Result<()> {
        let mut previous = (0, 0);
        for r in ranges {
            let first = r.before.start();
            let next = r.after.start();
            if first < previous.0
                || next < previous.1
                || first - previous.0 != next - previous.1
                || r.before.is_empty()
                || r.after.is_empty()
            {
                return Err(unsupported("range"));
            }
            self.check_gap(after, previous, (first, next))?;
            self.check_selected(after, r)?;
            previous = (r.before.end(), r.after.end());
            // Paragraph styles also own the terminating mark. Direct
            // character properties stop at the end of the text.
            if let Some(style) = r
                .settings
                .iter()
                .find(|s| matches!(s, CharacterSetting::ParagraphStyle(_)))
            {
                match (
                    self.formatting_mark(previous.0),
                    after.formatting_mark(previous.1),
                ) {
                    (Some(before), Some(mark)) => {
                        self.check_selected(
                            after,
                            &FormattingRange {
                                before,
                                after: mark,
                                settings: vec![*style],
                            },
                        )?;
                        previous = (before.end(), mark.end());
                    },
                    (None, None) => {},
                    _ => return Err(unsupported("style")),
                }
            }
        }
        self.check_gap(after, previous, (u32::MAX, u32::MAX))
    }

    // A visual neighbour may itself contain many different character
    // groups. Walk every unselected interval in order, allowing for text
    // replacements that shift the following CPs and for FKP resegmentation.
    fn check_gap(&self, after: &Document, start: (u32, u32), end: (u32, u32)) -> Result<()> {
        if start == end {
            return Ok(());
        }
        let mut old = self.formatting_intervals(start.0, end.0).peekable();
        let mut new = after.formatting_intervals(start.1, end.1).peekable();
        while let (Some((a, left)), Some((b, right))) = (old.peek_mut(), new.peek_mut()) {
            if a.start - start.0 != b.start - start.1 {
                return Err(unsupported("range"));
            }
            if left != right || a.start == start.0 || a.end == end.0 || b.end == end.1 {
                self.check_neighbour(after, a.start, b.start)?;
            }
            let count = a.len().min(b.len());
            a.start += count;
            b.start += count;
            if a.is_empty() {
                old.next();
            }
            if b.is_empty() {
                new.next();
            }
        }
        if old.next().is_some() || new.next().is_some() {
            return Err(unsupported("range"));
        }
        Ok(())
    }

    fn check_neighbour(&self, after: &Document, left: u32, right: u32) -> Result<()> {
        let source = self.formatting_group_at(left);
        let staged = after.formatting_group_at(right);
        match (source, staged) {
            (None, None) => Ok(()),
            (Some((_, old)), Some((_, new))) => {
                // Identical inputs are a stronger guarantee than a visual
                // match and also protect retained, opaque neighbour data.
                if old == new
                    && self
                        .formatting_paragraph_at(left)?
                        .map(|p| (p.style_index, p.in_table))
                        == after
                            .formatting_paragraph_at(right)?
                            .map(|p| (p.style_index, p.in_table))
                {
                    return Ok(());
                }
                let before = State::at(self, left, old, &[])?;
                let candidate = State::at(after, right, new, &[])?;
                before.native.check(&candidate.native, after, &[])?;
                before.office.check(&candidate.office, after, &[])
            },
            _ => Err(unsupported("range")),
        }
    }

    fn check_selected(&self, after: &Document, range: &FormattingRange<'_>) -> Result<()> {
        let mut left = range.before.start();
        let mut right = range.after.start();
        // A replacement of different length must have uniform formatting.
        // Compare all old and new intervals against their opposite endpoint.
        let resized = range.before.len() != range.after.len();
        loop {
            let (old, group) = self
                .formatting_group_at(left)
                .ok_or_else(|| unsupported("range"))?;
            let (new, edited) = after
                .formatting_group_at(right)
                .ok_or_else(|| unsupported("range"))?;
            let before = State::at(self, left, group, &range.settings)?;
            let candidate = State::at(after, right, edited, &[])?;
            before
                .native
                .check(&candidate.native, after, &range.settings)?;
            before
                .office
                .check(&candidate.office, after, &range.settings)?;
            for setting in &range.settings {
                if let CharacterSetting::ParagraphStyle(index) = setting
                    && after
                        .formatting_paragraph_at(right)?
                        .and_then(|p| p.style_index)
                        != Some(*index)
                {
                    return Err(unsupported("style"));
                }
            }
            if resized {
                if old.end() < range.before.end() {
                    left = old.end();
                } else if new.end() < range.after.end() {
                    right = new.end();
                } else {
                    break;
                }
            } else {
                let step = (old.end() - left).min(new.end() - right);
                if step >= range.before.end() - left {
                    break;
                }
                left += step;
                right += step;
            }
        }
        Ok(())
    }
}
