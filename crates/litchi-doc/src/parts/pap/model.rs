/// Paragraph Properties (PAP) parser for DOC files.
///
/// PAP structures define paragraph-level formatting such as:
/// - Alignment (left, right, center, justified)
/// - Indentation (left, right, first line)
/// - Spacing (before, after, line spacing)
/// - Borders and shading
/// - Tab stops
/// - Table nesting information
///
/// Based on Apache POI's `ParagraphSprmUncompressor` and `ParagraphProperties`.
use crate::parts::numbering::NumberFormat;
pub use crate::parts::tap::{CellShading as Shading, ShadingPattern};
use crate::parts::tap::{TableProperties, TableStyleCondition};

// Keep the operand, presence bit and decoded field paired in both directions.
macro_rules! paragraph_flags {
    ($($flag:ident => $opcode:ident, $field:ident;)+) => {
        /// Boolean paragraph modifiers from [MS-DOC] 2.6.2.
        #[derive(Debug, Clone, Copy, PartialEq, Eq)]
        #[non_exhaustive]
        pub enum ParagraphFlag { $($flag,)+ }

        impl ParagraphFlag {
            pub(crate) fn opcodes(self) -> &'static [u16] {
                match self { $(Self::$flag => &[crate::sprm_operations::$opcode],)+ }
            }

            fn from_opcode(opcode: u16) -> Option<Self> {
                match opcode {
                    $(crate::sprm_operations::$opcode => Some(Self::$flag),)+
                    _ => None,
                }
            }

            pub(crate) fn value(self, p: &ParagraphProperties) -> bool {
                match self { $(Self::$flag => p.$field,)+ }
            }
        }
    };
}

paragraph_flags! {
    WidowControl => SPRM_P_F_WIDOW_CONTROL, widow_control;
    ContextualSpacing => SPRM_P_F_CONTEXTUAL_SPACING, contextual_spacing;
    SpaceBeforeAuto => SPRM_P_F_DYA_BEFORE_AUTO, space_before_auto;
    SpaceAfterAuto => SPRM_P_F_DYA_AFTER_AUTO, space_after_auto;
    SuppressLineNumbers => SPRM_P_F_NO_LINE_NUMB, no_line_numbering;
    SuppressAutoHyphens => SPRM_P_F_NO_AUTO_HYPH, no_auto_hyph;
    Kinsoku => SPRM_P_F_KINSOKU, kinsoku;
    WordWrap => SPRM_P_F_WORD_WRAP, word_wrap;
    OverflowPunct => SPRM_P_F_OVERFLOW_PUNCT, overflow_punct;
    TopLinePunct => SPRM_P_F_TOP_LINE_PUNCT, top_line_punct;
    AutoSpaceDE => SPRM_P_F_AUTO_SPACE_DE, auto_space_de;
    AutoSpaceDN => SPRM_P_F_AUTO_SPACE_DN, auto_space_dn;
    MirrorIndents => SPRM_P_F_MIRROR_INDENTS, mirror_indents;
    SuppressOverlap => SPRM_P_F_NO_ALLOW_OVERLAP, no_allow_overlap;
    RightToLeft => SPRM_P_F_BI_DI, bi_directional;
}

/// Boolean properties supplied by the selected paragraph style or PAPX.
/// An omitted flag can have a nonzero default, e.g. sprmPFWidowControl.
#[derive(Debug, Clone, Copy, Default)]
pub struct ParagraphFlags(u16);

impl ParagraphFlags {
    /// Obtain the supplied value, keeping an explicit off distinct from absence.
    #[must_use]
    pub fn get(self, flag: ParagraphFlag, properties: &ParagraphProperties) -> Option<bool> {
        (self.0 & (1 << flag as u8) != 0).then(|| flag.value(properties))
    }

    /// Flags specified in one paragraph property group, excluding the style index.
    #[must_use]
    pub fn from_sprm(group: &[u8]) -> Self {
        use crate::sprm_operations as op;
        let mut flags = Self::default();
        if let Ok(group) = crate::sprm::Grpprl::parse(group) {
            for sprm in group.iter() {
                if sprm.opcode == op::SPRM_P_ISTD {
                    flags = Self::default();
                } else if let Some(flag) = ParagraphFlag::from_opcode(sprm.opcode) {
                    flags.0 |= 1 << flag as u8;
                }
            }
        }
        flags
    }

    pub(crate) fn union(self, other: Self) -> Self {
        Self(self.0 | other.0)
    }

    pub(crate) fn with_style(
        mut self,
        sheet: &crate::parts::styles::StyleSheet,
        mut index: Option<u16>,
    ) -> Self {
        // The stylesheet has already resolved invalid and circular links.
        while let Some(style) = index.and_then(|i| sheet.get(i)) {
            if let Some(group) = style.paragraph_sprms() {
                self.0 |= Self::from_sprm(group).0;
            }
            index = style.base_style;
        }
        self
    }
}

/// Paragraph Properties structure.
///
/// Contains formatting information for a paragraph.
/// Based on Apache POI's `ParagraphProperties` implementation.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct ParagraphProperties {
    /// Justification/alignment
    pub justification: Justification,
    /// Legacy physical justification, when set by `sprmPJc80`
    pub physical_justification: Option<PhysicalJustification>,
    /// Whether the effective alignment comes from sprmPJc.
    pub logical_justification: bool,
    /// Whether the effective left indent comes from sprmPDxaLeft.
    pub logical_left_indent: bool,
    /// Whether the effective right indent comes from sprmPDxaRight.
    pub logical_right_indent: bool,
    /// Whether the effective first-line indent comes from sprmPDxaLeft1.
    pub logical_first_line_indent: bool,
    /// Left indent in twips (1/1440 inch)
    pub indent_left: Option<i32>,
    /// Right indent in twips
    pub indent_right: Option<i32>,
    /// First line indent in twips
    pub indent_first_line: Option<i32>,
    /// Logical left indent in hundredths of a character
    pub indent_left_chars: Option<i16>,
    /// Logical right indent in hundredths of a character
    pub indent_right_chars: Option<i16>,
    /// First-line indent in hundredths of a character
    pub indent_first_line_chars: Option<i16>,
    /// Space before paragraph in twips
    pub space_before: Option<u16>,
    /// Space after paragraph in twips
    pub space_after: Option<u16>,
    /// Space before paragraph in hundredths of a line
    pub space_before_lines: Option<i16>,
    /// Space after paragraph in hundredths of a line
    pub space_after_lines: Option<i16>,
    /// Whether automatic space-before is enabled
    pub space_before_auto: bool,
    /// Whether automatic space-after is enabled
    pub space_after_auto: bool,
    /// Line spacing value
    pub line_spacing: Option<i16>,
    /// Line spacing type
    pub line_spacing_type: LineSpacingType,
    /// Keep paragraph on one page
    pub keep_on_page: bool,
    /// Keep with next paragraph
    pub keep_with_next: bool,
    /// Page break before paragraph
    pub page_break_before: bool,
    /// Widow/orphan control
    pub widow_control: bool,
    /// Side-by-side paragraphs
    pub side_by_side: bool,
    /// No line numbering
    pub no_line_numbering: bool,
    /// No auto hyphenation
    pub no_auto_hyph: bool,
    /// Prevent overlapping floating objects anchored to this paragraph
    pub no_allow_overlap: bool,
    /// Suppress spacing between paragraphs with the same style
    pub contextual_spacing: bool,
    /// Mirror left and right indents on facing pages
    pub mirror_indents: bool,
    /// Tight-wrap mode for text boxes
    pub text_box_tight_wrap: Option<TextBoxTightWrap>,
    /// Tab stops
    pub tab_stops: Vec<TabStop>,
    /// Borders
    pub borders: Borders,
    /// Obsolete line style selected by `sprmPBrcl`
    pub legacy_border_style: Option<LegacyBorderStyle>,
    /// Obsolete border placement selected by `sprmPBrcp`
    pub legacy_border_position: Option<LegacyBorderPosition>,
    /// Background shading
    pub shading: Option<Shading>,
    /// Paragraph is inside a table (`sprmPFInTable`)
    pub in_table: bool,
    /// Paragraph is a table row end marker
    pub is_table_row_end: bool,
    /// Table depth as stored by `sprmPItap` and `sprmPDtap`, 0 when neither
    /// is present.
    ///
    /// This is the stored value, not the paragraph's table depth: Word 97
    /// marks every table paragraph with `sprmPFInTable` alone, so its table
    /// paragraphs store 0 here. Use [`Self::table_depth`] for the depth that
    /// groups paragraphs into tables.
    pub table_nesting_level: i32,
    /// Inner table cell flag
    pub inner_table_cell: bool,
    /// Inner table row end flag
    pub inner_table_row_end: bool,
    /// This paragraph is terminated by a top-level table cell mark.
    pub is_table_cell_end: bool,
    /// The table cell mark remained displayed immediately after a nested table
    pub open_table_cell_mark: bool,
    /// Parsed row-level TAP properties when table SPRMs are present.
    pub table_properties: Option<TableProperties>,
    /// Outline level (0-9, where 0-8 are heading levels)
    pub outline_level: Option<u8>,
    /// Style index (istd)
    pub style_index: Option<u16>,
    /// Conditional paragraph formatting definitions carried by a table style
    pub conditional_formats: Vec<ParagraphConditionalFormatting>,
    /// Stored list level. Levels 0 through 8 select numbering and 12 skips
    /// it. The label resolver reports reserved levels 9 through 11 on list
    /// paragraphs and displays them as unnumbered body text.
    pub list_level: Option<u8>,
    /// Signed list format override encoding (negative values preserve paragraph indents)
    pub list_format_override: Option<i16>,
    /// Legacy Word autonumber descriptor (`sprmPAnld`)
    pub legacy_autonumbering: Option<LegacyAutoNumbering>,
    /// Word 6.0/95 autonumbering levels and the style's descriptor, read
    /// from the SPRMs the Word 6.0/95 reader carries them in (a Word 97
    /// document that stores those opcodes sets it too);
    /// [`Self::legacy_autonumbering`] holds the paragraph's own descriptor.
    /// The flat Word 2 format carries its one-byte sequence properties here as well.
    pub legacy_numbering: LegacyNumbering,
    /// Bi-directional paragraph
    pub bi_directional: bool,
    /// Whether the paragraph follows vertical document-grid settings
    pub use_page_setup_settings: Option<bool>,
    /// Whether the right indent adjusts automatically to the document grid
    pub adjust_right_indent: Option<bool>,
    /// Locked paragraph
    pub locked: bool,
    /// Kinsoku (Asian typography)
    pub kinsoku: bool,
    /// Word wrap
    pub word_wrap: bool,
    /// Overflow punctuation (Asian)
    pub overflow_punct: bool,
    /// Top line punctuation (Asian)
    pub top_line_punct: bool,
    /// Auto space DE (Asian)
    pub auto_space_de: bool,
    /// Auto space DN (Asian)
    pub auto_space_dn: bool,
    /// Vertical font alignment
    pub font_align: Option<FontAlignment>,
    /// Frame text flow
    pub frame_text_flow: Option<FrameTextFlow>,
    /// Horizontal position of the paragraph frame
    pub frame_horizontal_position: Option<FrameHorizontalPosition>,
    /// Vertical position of the paragraph frame
    pub frame_vertical_position: Option<FrameVerticalPosition>,
    /// Frame width in twips, where zero means automatic
    pub frame_width: Option<u16>,
    /// Anchors used to interpret the frame positions
    pub frame_anchor: Option<FrameAnchor>,
    /// Height constraint for the paragraph frame
    pub frame_height: Option<FrameHeight>,
    /// Text wrapping
    pub text_wrap: Option<FrameTextWrap>,
    /// Drop-cap formatting
    pub drop_cap: Option<DropCap>,
    /// Horizontal distance from text
    pub dxa_from_text: Option<i16>,
    /// Vertical distance from text
    pub dya_from_text: Option<i16>,
    /// Whether this paragraph has a tracked property change.
    pub has_formatting_revision: Option<bool>,
    /// Paragraph revision author index in `SttbfRMark`.
    pub formatting_revision_author_index: Option<u16>,
    /// Packed paragraph revision DTTM.
    pub formatting_revision_timestamp: Option<u32>,
    /// Whether a numbered list was applied after the previous revision.
    pub numbering_revision_list_applied: Option<bool>,
    /// Numbering state retained by a numbering revision mark.
    pub numbering_revision: Option<NumberingRevisionProperties>,
    /// Whether the containing table row has a tracked property change.
    pub has_table_formatting_revision: Option<bool>,
    /// Table-row revision author index in `SttbfRMark`.
    pub table_formatting_revision_author_index: Option<u16>,
    /// Packed table-row revision DTTM.
    pub table_formatting_revision_timestamp: Option<u32>,
    /// Whether table properties before the tracked change are preserved.
    pub table_properties_preserved_for_revision: bool,
    /// Whether paragraph properties before a tracked change are preserved.
    pub properties_preserved_for_revision: bool,
    /// Paragraph state immediately before the active `sprmPWall` boundary.
    pub preserved_properties_for_revision: Option<Box<ParagraphProperties>>,
    /// Nonzero `PGPInfo.ipgpSelf` associated with this paragraph.
    pub paragraph_group_id: Option<u32>,
    /// Revision save ID associated with paragraph formatting.
    pub revision_save_id: Option<u32>,
}

/// Parsed `NumRM` numbering revision state.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NumberingRevisionProperties {
    /// Whether the paragraph was already numbered when tracking began.
    pub was_numbered: bool,
    /// Revision author index in `SttbfRMark`.
    pub author_index: u16,
    /// Packed revision DTTM.
    pub timestamp: u32,
    /// Placeholder positions for the nine numbering levels.
    pub placeholder_positions: [u8; 9],
    /// MSONFC values for the nine numbering levels.
    pub number_formats: [u8; 9],
    /// Numeric values for the nine numbering levels.
    pub numbers: [u32; 9],
    /// Numbering format string.
    pub format_string: String,
}

/// Conditional paragraph formatting carried by `sprmPCnf` in a table style.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ParagraphConditionalFormatting {
    /// Table location or band for which the nested properties apply.
    pub condition: TableStyleCondition,
    /// Typed paragraph properties decoded from the nested grpprl.
    pub properties: Box<ParagraphProperties>,
    /// Exact nested grpprl retained for lossless preservation.
    pub raw_grpprl: Vec<u8>,
}

/// Paragraph justification/alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum Justification {
    /// Left aligned
    #[default]
    Left,
    /// Center aligned
    Center,
    /// Right aligned
    Right,
    /// Justified (full width)
    Justified,
    /// Distributed (Asian typography)
    Distributed,
    /// Medium Kashida or medium character compression.
    MediumKashida,
    /// Indented justification.
    Indented,
    /// High Kashida or high character compression.
    HighKashida,
    /// Low Kashida or high character compression.
    LowKashida,
    /// Thai distributed or low character compression.
    ThaiDistributed,
}

impl TryFrom<u8> for Justification {
    type Error = u8;

    fn try_from(value: u8) -> Result<Self, Self::Error> {
        match value {
            0 => Ok(Self::Left),
            1 => Ok(Self::Center),
            2 => Ok(Self::Right),
            3 => Ok(Self::Justified),
            4 => Ok(Self::Distributed),
            5 => Ok(Self::MediumKashida),
            6 => Ok(Self::Indented),
            7 => Ok(Self::HighKashida),
            8 => Ok(Self::LowKashida),
            9 => Ok(Self::ThaiDistributed),
            invalid => Err(invalid),
        }
    }
}

/// Physical paragraph justification used by Word 97-compatible `sprmPJc80` records.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PhysicalJustification {
    Left,
    Center,
    Right,
    LowCompression,
    MediumCompression,
    HighCompression,
}

impl TryFrom<u8> for PhysicalJustification {
    type Error = u8;

    fn try_from(value: u8) -> Result<Self, Self::Error> {
        match value {
            0 => Ok(Self::Left),
            1 => Ok(Self::Center),
            2 => Ok(Self::Right),
            3 => Ok(Self::LowCompression),
            4 => Ok(Self::MediumCompression),
            5 => Ok(Self::HighCompression),
            invalid => Err(invalid),
        }
    }
}

impl PhysicalJustification {
    /// Compatible sprmPJc80 operand for a logical sprmPJc value ([MS-DOC] 2.6.2).
    pub(crate) fn compatibility_code(logical: u8) -> Option<u8> {
        match logical {
            0..=3 => Some(logical),
            4 | 5 => Some(4),
            7 | 8 => Some(5),
            9 => Some(3),
            _ => None,
        }
    }

    pub(super) fn normalized(self) -> Justification {
        match self {
            Self::Left => Justification::Left,
            Self::Center => Justification::Center,
            Self::Right => Justification::Right,
            Self::LowCompression => Justification::Justified,
            Self::MediumCompression => Justification::MediumKashida,
            Self::HighCompression => Justification::HighKashida,
        }
    }
}

/// Alignment of a legacy Word autonumber label.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum AutoNumberAlignment {
    Left,
    Center,
    Right,
    Justified,
}

/// Legacy ANLD autonumbering descriptor used by pre-list-table documents.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct LegacyAutoNumbering {
    pub number_format: NumberFormat,
    pub alignment: AutoNumberAlignment,
    pub include_previous_levels: bool,
    pub hanging_indent: bool,
    pub set_bold: bool,
    pub set_italic: bool,
    pub set_small_caps: bool,
    pub set_caps: bool,
    pub set_strike: bool,
    pub set_underline: bool,
    pub prefix_space: bool,
    pub bold: bool,
    pub italic: bool,
    pub small_caps: bool,
    pub caps: bool,
    pub strike: bool,
    pub underline: u8,
    pub color_index: u8,
    pub font_index: u16,
    pub font_size_half_points: u16,
    pub start_at: u16,
    pub indent_twips: i16,
    pub space_twips: u16,
    pub number_once_per_cell: bool,
    pub number_across_cells: bool,
    pub restart_each_section: bool,
    pub prefix: String,
    pub suffix: String,
}

impl Default for LegacyAutoNumbering {
    fn default() -> Self {
        Self {
            number_format: NumberFormat::Arabic,
            alignment: AutoNumberAlignment::Left,
            include_previous_levels: false,
            hanging_indent: false,
            set_bold: false,
            set_italic: false,
            set_small_caps: false,
            set_caps: false,
            set_strike: false,
            set_underline: false,
            prefix_space: false,
            bold: false,
            italic: false,
            small_caps: false,
            caps: false,
            strike: false,
            underline: 0,
            color_index: 0,
            font_index: 0,
            font_size_half_points: 0,
            start_at: 1,
            indent_twips: 0,
            space_twips: 0,
            number_once_per_cell: false,
            number_across_cells: false,
            restart_each_section: false,
            prefix: String::new(),
            suffix: String::new(),
        }
    }
}

/// Word 2 sequence properties and the Word 6.0/95 autonumbering levels
/// of the paragraph and its style, with the style's descriptor.
///
/// A level of 1 through 9 is an outline (heading) numbering level, 10 a
/// numbered paragraph, 11 a bulleted paragraph, 12 a paragraph the
/// numbering skips, and 0 no numbering.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct LegacyNumbering {
    /// Effective WinWord 2 `sprmPNfcSeqNumb` format byte, including style formatting.
    pub word2_sequence_format: Option<u8>,
    /// WinWord 2 `sprmPNoSeqNumb` on the paragraph.
    pub word2_sequence_number: Option<u8>,
    /// The paragraph's own `sprmPNLvlAnm`.
    pub level: Option<u8>,
    /// The `sprmPNLvlAnm` of the paragraph style.
    pub style_level: Option<u8>,
    /// The `sprmPAnld` of the paragraph style.
    pub style_descriptor: Option<LegacyAutoNumbering>,
}

/// Vertical alignment of characters within a line.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[repr(u16)]
pub enum FontAlignment {
    Top = 0,
    Center = 1,
    Baseline = 2,
    Bottom = 3,
    Auto = 4,
}

impl TryFrom<u16> for FontAlignment {
    type Error = u16;

    fn try_from(value: u16) -> Result<Self, Self::Error> {
        match value {
            0 => Ok(Self::Top),
            1 => Ok(Self::Center),
            2 => Ok(Self::Baseline),
            3 => Ok(Self::Bottom),
            4 => Ok(Self::Auto),
            invalid => Err(invalid),
        }
    }
}

/// Direction and glyph rotation used by text in a paragraph frame.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct FrameTextFlow {
    pub vertical: bool,
    pub backwards: bool,
    pub rotate_font: bool,
}

/// Text wrapping around a paragraph frame.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[repr(u8)]
pub enum FrameTextWrap {
    Auto = 0,
    NotBeside = 1,
    Around = 2,
    None = 3,
    Tight = 4,
    Through = 5,
}

impl TryFrom<u8> for FrameTextWrap {
    type Error = u8;

    fn try_from(value: u8) -> Result<Self, Self::Error> {
        match value {
            0 => Ok(Self::Auto),
            1 => Ok(Self::NotBeside),
            2 => Ok(Self::Around),
            3 => Ok(Self::None),
            4 => Ok(Self::Tight),
            5 => Ok(Self::Through),
            invalid => Err(invalid),
        }
    }
}

/// Height constraint for a paragraph frame.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FrameHeight {
    pub height_twips: u16,
    pub minimum: bool,
}

/// Drop-cap placement.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DropCapType {
    Regular,
    Margin,
}

/// Drop-cap placement and number of occupied lines.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DropCap {
    pub kind: DropCapType,
    pub lines: u8,
}

/// Horizontal position of a paragraph frame.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FrameHorizontalPosition {
    Left,
    Center,
    Right,
    Inside,
    Outside,
    Offset(i16),
}

/// Vertical position of a paragraph frame.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FrameVerticalPosition {
    Inline,
    Top,
    Center,
    Bottom,
    Inside,
    Outside,
    Offset(i16),
}

/// Vertical reference for an absolutely positioned frame.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FrameVerticalAnchor {
    Margin,
    Page,
    Paragraph,
    None,
}

/// Horizontal reference for an absolutely positioned frame.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FrameHorizontalAnchor {
    Column,
    Margin,
    Page,
    None,
}

/// Reference points used by paragraph-frame coordinates.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FrameAnchor {
    pub vertical: FrameVerticalAnchor,
    pub horizontal: FrameHorizontalAnchor,
}

/// Line spacing type.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum LineSpacingType {
    /// Single line spacing (lspd.fMultLineSp = 1, lspd.dyaLine = 240)
    #[default]
    Single,
    /// 1.5 line spacing (lspd.fMultLineSp = 1, lspd.dyaLine = 360)
    OnePointFive,
    /// Double line spacing (lspd.fMultLineSp = 1, lspd.dyaLine = 480)
    Double,
    /// At least N twips (lspd.fMultLineSp = 0, lspd.dyaLine > 0)
    AtLeast,
    /// Exactly N twips (lspd.fMultLineSp = 0, lspd.dyaLine < 0)
    Exactly,
    /// Multiple (value in 240ths of a line) (lspd.fMultLineSp = 1)
    Multiple,
}

/// Lines in a text box whose edges permit tight wrapping by surrounding text.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[repr(u8)]
pub enum TextBoxTightWrap {
    /// No lines permit tight wrapping.
    None = 0,
    /// All lines permit tight wrapping.
    AllLines = 1,
    /// Only the first and last lines permit tight wrapping.
    FirstAndLastLine = 2,
    /// Only the first line permits tight wrapping.
    FirstLineOnly = 3,
    /// Only the last line permits tight wrapping.
    LastLineOnly = 4,
}

impl TryFrom<u8> for TextBoxTightWrap {
    type Error = u8;

    fn try_from(value: u8) -> Result<Self, Self::Error> {
        match value {
            0 => Ok(Self::None),
            1 => Ok(Self::AllLines),
            2 => Ok(Self::FirstAndLastLine),
            3 => Ok(Self::FirstLineOnly),
            4 => Ok(Self::LastLineOnly),
            invalid => Err(invalid),
        }
    }
}

/// Tab stop definition.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TabStop {
    /// Position in twips
    pub position: i32,
    /// Tab alignment
    pub alignment: TabAlignment,
    /// Leader character
    pub leader: TabLeader,
}

/// Tab alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TabAlignment {
    /// Left aligned
    Left,
    /// Center aligned
    Center,
    /// Right aligned
    Right,
    /// Decimal aligned
    Decimal,
    /// Bar (vertical line)
    Bar,
    /// List tab
    List,
}

/// Tab leader characters.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TabLeader {
    /// No leader
    None,
    /// Dots
    Dots,
    /// Hyphens
    Hyphens,
    /// Underline
    Underline,
    /// Heavy line
    Heavy,
    /// Middle dot
    MiddleDot,
    /// Default leader behavior (equivalent to no leader)
    DefaultLeader,
}

/// Line style used by the obsolete `sprmPBrcl` paragraph property.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[repr(u8)]
pub enum LegacyBorderStyle {
    Single = 0,
    Thick = 1,
    Double = 2,
    Shadow = 3,
}

impl TryFrom<u8> for LegacyBorderStyle {
    type Error = u8;

    fn try_from(value: u8) -> Result<Self, Self::Error> {
        match value {
            0 => Ok(Self::Single),
            1 => Ok(Self::Thick),
            2 => Ok(Self::Double),
            3 => Ok(Self::Shadow),
            invalid => Err(invalid),
        }
    }
}

/// Placement used by the obsolete `sprmPBrcp` paragraph property.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[repr(u8)]
pub enum LegacyBorderPosition {
    None = 0,
    Above = 1,
    Below = 2,
    Box = 15,
    LeftBar = 16,
}

impl TryFrom<u8> for LegacyBorderPosition {
    type Error = u8;

    fn try_from(value: u8) -> Result<Self, Self::Error> {
        match value {
            0 => Ok(Self::None),
            1 => Ok(Self::Above),
            2 => Ok(Self::Below),
            15 => Ok(Self::Box),
            16 => Ok(Self::LeftBar),
            invalid => Err(invalid),
        }
    }
}

/// Paragraph borders.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Borders {
    /// Top border
    pub top: Option<Border>,
    /// Left border
    pub left: Option<Border>,
    /// Bottom border
    pub bottom: Option<Border>,
    /// Right border
    pub right: Option<Border>,
    /// Between border (for multi-column layouts)
    pub between: Option<Border>,
    /// Bar border
    pub bar: Option<Border>,
}

/// Border definition.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Border {
    /// Border style
    pub style: BorderStyle,
    /// Border width in eighths of a point
    pub width: u8,
    /// Border color (RGB), or `None` for automatic color
    pub color: Option<(u8, u8, u8)>,
    /// Distance from text to the border in points
    pub spacing: u8,
    /// Whether the border has a shadow effect
    pub shadow: bool,
    /// Whether the border has a frame effect
    pub frame: bool,
}

/// Border styles.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum BorderStyle {
    None,
    Single,
    Thick,
    Double,
    Dotted,
    Dashed,
    DotDash,
    DotDotDash,
    Triple,
    ThinThickSmallGap,
    ThickThinSmallGap,
    ThinThickThinSmallGap,
    ThinThickMediumGap,
    ThickThinMediumGap,
    ThinThickThinMediumGap,
    ThinThickLargeGap,
    ThickThinLargeGap,
    ThinThickThinLargeGap,
    Wave,
    DoubleWave,
    DashSmallGap,
    DashDotStroked,
    ThreeDEmboss,
    ThreeDEngrave,
    Outset,
    Inset,
}

impl ParagraphProperties {
    /// Alignment relative to the direction of text, including Word 97 physical alignment.
    #[must_use]
    pub fn alignment_in_text_direction(&self) -> Justification {
        match (self.bi_directional, self.physical_justification) {
            // Without a justification modifier Word 97 positions the text
            // at the physical left, even when the paragraph runs RTL.
            (true, None) if !self.logical_justification => Justification::Right,
            (true, Some(PhysicalJustification::Left)) => Justification::Right,
            (true, Some(PhysicalJustification::Right)) => Justification::Left,
            _ => self.justification,
        }
    }

    /// Leading and trailing indents in twips. A logical operand supersedes
    /// a physical operand for the same side in a right-to-left paragraph.
    #[must_use]
    pub fn indents_in_text_direction(&self) -> [Option<i32>; 2] {
        match (
            self.bi_directional,
            self.logical_left_indent,
            self.logical_right_indent,
        ) {
            (true, false, false) => [self.indent_right, self.indent_left],
            (true, true, false) => [self.indent_left, None],
            (true, false, true) => [None, self.indent_right],
            _ => [self.indent_left, self.indent_right],
        }
    }

    /// The paragraph's table depth: 0 outside every table, 1 in a top-level
    /// table, 2 or more in a nested table.
    ///
    /// [MS-DOC] §2.4.3 derives the depth from `sprmPFInTable`, `sprmPItap`
    /// and `sprmPDtap` applied as direct paragraph properties, and says a
    /// paragraph that is not in a table has depth 0. So a paragraph without
    /// `sprmPFInTable` has depth 0 whatever depth it stores (the flag "MUST
    /// be 1 any time the table depth is greater than zero"), and a paragraph
    /// with it has the stored depth ([`Self::table_nesting_level`]) or 1 when
    /// it stores none. The second case is how Word 97, which predates nested
    /// tables, writes every table: `sprmPFInTable` without `sprmPItap`.
    #[must_use]
    pub fn table_depth(&self) -> u32 {
        if !self.in_table {
            return 0;
        }
        u32::try_from(self.table_nesting_level).unwrap_or(0).max(1)
    }

    /// Check if any formatting is applied.
    #[must_use]
    pub fn has_formatting(&self) -> bool {
        self.justification != Justification::Left
            || self.indent_left.is_some()
            || self.indent_right.is_some()
            || self.indent_first_line.is_some()
            || self.indent_left_chars.is_some()
            || self.indent_right_chars.is_some()
            || self.indent_first_line_chars.is_some()
            || self.space_before.is_some()
            || self.space_after.is_some()
            || self.space_before_lines.is_some()
            || self.space_after_lines.is_some()
            || self.space_before_auto
            || self.space_after_auto
            || self.line_spacing.is_some()
            || self.keep_on_page
            || self.keep_with_next
            || self.page_break_before
            || self.widow_control
            || self.use_page_setup_settings.is_some()
            || self.adjust_right_indent.is_some()
            || self.frame_height.is_some()
            || self.frame_horizontal_position.is_some()
            || self.frame_vertical_position.is_some()
            || self.frame_width.is_some()
            || self.frame_anchor.is_some()
            || self.text_wrap.is_some()
            || self.drop_cap.is_some()
            || self.dxa_from_text.is_some()
            || self.dya_from_text.is_some()
            || self.no_auto_hyph
            || self.no_allow_overlap
            || self.contextual_spacing
            || self.mirror_indents
            || self.text_box_tight_wrap.is_some()
            || self.borders != Borders::default()
            || self.legacy_border_style.is_some()
            || self.legacy_border_position.is_some()
            || self.shading.is_some()
            || !self.tab_stops.is_empty()
            || self.legacy_autonumbering.is_some()
            || self.legacy_numbering != LegacyNumbering::default()
            || !self.conditional_formats.is_empty()
    }

    /// Get indent in inches.
    #[must_use]
    pub fn get_indent_left_inches(&self) -> f32 {
        self.indent_left.map_or(0.0, |v| v as f32 / 1440.0)
    }

    /// Get right indent in inches.
    #[must_use]
    pub fn get_indent_right_inches(&self) -> f32 {
        self.indent_right.map_or(0.0, |v| v as f32 / 1440.0)
    }

    /// Get first line indent in inches.
    #[must_use]
    pub fn get_indent_first_line_inches(&self) -> f32 {
        self.indent_first_line.map_or(0.0, |v| v as f32 / 1440.0)
    }
}
