//! Paragraph layout values, patch application and conflict detection.

use crate::ParagraphFrame;
use litchi_core::Position;

/// The dependency-free local layout facets of one ordinary body paragraph.
///
/// Values are the paragraph's directly stored RTF properties. Style-sheet
/// inheritance is intentionally not resolved here: a style reference makes a
/// layout transaction ineligible, so callers can distinguish direct values
/// from the document's effective style result. Zero spacing or indentation
/// and `false` pagination flags represent the cleared state.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ParagraphLayout {
    space_before: i32,
    space_after: i32,
    left_indent: i32,
    right_indent: i32,
    first_line_indent: i32,
    keep_together: bool,
    keep_with_next: bool,
    page_break_before: bool,
    pub(super) contextual_spacing: bool,
    pub(super) automatic_after: bool,
    pub(super) automatic_before: bool,
    pub(super) outline_level: Option<u8>,
    pub(super) widow_control: bool,
    frame: Option<ParagraphFrame>,
}

impl ParagraphLayout {
    /// Set these layout facets on a raw paragraph format.
    pub(crate) fn apply_to(self, paragraph: &mut crate::types::Paragraph) {
        paragraph.spacing.before = self.space_before;
        paragraph.spacing.after = self.space_after;
        paragraph.indentation.left = self.left_indent;
        paragraph.indentation.right = self.right_indent;
        paragraph.indentation.first_line = self.first_line_indent;
        paragraph.keep_together = self.keep_together;
        paragraph.keep_next = self.keep_with_next;
        paragraph.page_break_before = self.page_break_before;
        paragraph.spacing_policy.contextual_spacing = self.contextual_spacing;
        paragraph.spacing_policy.automatic_after = self.automatic_after;
        paragraph.spacing_policy.automatic_before = self.automatic_before;
        paragraph.outline_level = self.outline_level;
        paragraph.widow_control = self.widow_control;
        paragraph.frame = self.frame;
    }

    pub(crate) fn from_raw(paragraph: &crate::types::Paragraph) -> Self {
        Self {
            space_before: paragraph.spacing.before,
            space_after: paragraph.spacing.after,
            left_indent: paragraph.indentation.left,
            right_indent: paragraph.indentation.right,
            first_line_indent: paragraph.indentation.first_line,
            keep_together: paragraph.keep_together,
            keep_with_next: paragraph.keep_next,
            page_break_before: paragraph.page_break_before,
            contextual_spacing: paragraph.spacing_policy.contextual_spacing,
            automatic_after: paragraph.spacing_policy.automatic_after,
            automatic_before: paragraph.spacing_policy.automatic_before,
            outline_level: paragraph.outline_level,
            widow_control: paragraph.widow_control,
            frame: paragraph.frame,
        }
    }

    /// Space before the paragraph in twips.
    #[must_use]
    pub const fn space_before(self) -> i32 {
        self.space_before
    }

    /// Space after the paragraph in twips.
    #[must_use]
    pub const fn space_after(self) -> i32 {
        self.space_after
    }

    /// Physical left indentation in twips.
    #[must_use]
    pub const fn left_indent(self) -> i32 {
        self.left_indent
    }

    /// Physical right indentation in twips.
    #[must_use]
    pub const fn right_indent(self) -> i32 {
        self.right_indent
    }

    /// First-line indentation in twips. Negative values are hanging indents.
    #[must_use]
    pub const fn first_line_indent(self) -> i32 {
        self.first_line_indent
    }

    /// Whether the paragraph requests staying on one page.
    #[must_use]
    pub const fn keep_together(self) -> bool {
        self.keep_together
    }

    /// Whether the paragraph requests staying with its successor.
    #[must_use]
    pub const fn keep_with_next(self) -> bool {
        self.keep_with_next
    }

    /// Whether the paragraph requests a page break before itself.
    #[must_use]
    pub const fn page_break_before(self) -> bool {
        self.page_break_before
    }

    /// Paragraph widow control.
    pub const fn widow_control(self) -> bool {
        self.widow_control
    }

    /// Paragraph outline level.
    pub const fn outline_level(self) -> Option<u8> {
        self.outline_level
    }

    /// Paragraph automatic before.
    pub const fn automatic_before(self) -> bool {
        self.automatic_before
    }

    /// Paragraph automatic after.
    pub const fn automatic_after(self) -> bool {
        self.automatic_after
    }

    /// Paragraph contextual spacing.
    pub const fn contextual_spacing(self) -> bool {
        self.contextual_spacing
    }

    /// Positioned frame attached to the paragraph, when present.
    #[must_use]
    pub const fn frame(self) -> Option<ParagraphFrame> {
        self.frame
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum FirstLine {
    Exact(i32),
    ClearHanging,
}

/// Typed partial update for dependency-free local paragraph layout.
///
/// An omitted field is preserved. Supplying zero for spacing or indentation,
/// or `false` for a pagination flag, clears that explicit semantic value.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct ParagraphLayoutPatch {
    space_before: Option<i32>,
    space_after: Option<i32>,
    left_indent: Option<i32>,
    right_indent: Option<i32>,
    first_line_indent: Option<FirstLine>,
    keep_together: Option<bool>,
    keep_with_next: Option<bool>,
    page_break_before: Option<bool>,
    contextual_spacing: Option<bool>,
    automatic_after: Option<bool>,
    automatic_before: Option<bool>,
    outline_level: Option<u8>,
    widow_control: Option<bool>,
    pub(super) frame: Option<Option<ParagraphFrame>>,
}

impl ParagraphLayoutPatch {
    /// Creates an empty delta. At least one field is required when staging.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            space_before: None,
            space_after: None,
            left_indent: None,
            right_indent: None,
            first_line_indent: None,
            keep_together: None,
            keep_with_next: None,
            page_break_before: None,
            contextual_spacing: None,
            automatic_after: None,
            automatic_before: None,
            outline_level: None,
            widow_control: None,
            frame: None,
        }
    }

    #[must_use]
    pub const fn with_space_before(mut self, twips: i32) -> Self {
        self.space_before = Some(twips);
        self
    }

    /// Clears explicit space before the paragraph.
    #[must_use]
    pub const fn clear_space_before(self) -> Self {
        self.with_space_before(0)
    }

    #[must_use]
    pub const fn with_space_after(mut self, twips: i32) -> Self {
        self.space_after = Some(twips);
        self
    }

    /// Clears explicit space after the paragraph.
    #[must_use]
    pub const fn clear_space_after(self) -> Self {
        self.with_space_after(0)
    }

    #[must_use]
    pub const fn with_left_indent(mut self, twips: i32) -> Self {
        self.left_indent = Some(twips);
        self
    }

    /// Clears explicit physical left indentation.
    #[must_use]
    pub const fn clear_left_indent(self) -> Self {
        self.with_left_indent(0)
    }

    #[must_use]
    pub const fn with_right_indent(mut self, twips: i32) -> Self {
        self.right_indent = Some(twips);
        self
    }

    /// Clears explicit physical right indentation.
    #[must_use]
    pub const fn clear_right_indent(self) -> Self {
        self.with_right_indent(0)
    }

    #[must_use]
    pub const fn with_first_line_indent(mut self, twips: i32) -> Self {
        self.first_line_indent = Some(FirstLine::Exact(twips));
        self
    }

    /// Remove a hanging indent while retaining a positive first-line indent.
    #[must_use]
    pub const fn clear_hanging_indent(mut self) -> Self {
        self.first_line_indent = Some(FirstLine::ClearHanging);
        self
    }

    /// Clears explicit first-line or hanging indentation.
    #[must_use]
    pub const fn clear_first_line_indent(self) -> Self {
        self.with_first_line_indent(0)
    }

    #[must_use]
    pub const fn with_keep_together(mut self, keep: bool) -> Self {
        self.keep_together = Some(keep);
        self
    }

    /// Clears the local keep-together request.
    #[must_use]
    pub const fn clear_keep_together(self) -> Self {
        self.with_keep_together(false)
    }

    #[must_use]
    pub const fn with_keep_with_next(mut self, keep: bool) -> Self {
        self.keep_with_next = Some(keep);
        self
    }

    /// Clears the local keep-with-next request.
    #[must_use]
    pub const fn clear_keep_with_next(self) -> Self {
        self.with_keep_with_next(false)
    }

    #[must_use]
    pub const fn with_page_break_before(mut self, page_break: bool) -> Self {
        self.page_break_before = Some(page_break);
        self
    }

    /// Clears the local page-break-before request.
    #[must_use]
    pub const fn clear_page_break_before(self) -> Self {
        self.with_page_break_before(false)
    }

    /// Set paragraph widow control.
    #[must_use]
    pub const fn with_widow_control(mut self, value: bool) -> Self {
        self.widow_control = Some(value);
        self
    }

    /// Set paragraph outline level.
    #[must_use]
    pub const fn with_outline_level(mut self, value: u8) -> Self {
        self.outline_level = Some(value);
        self
    }

    /// Set paragraph automatic before.
    #[must_use]
    pub const fn with_automatic_before(mut self, value: bool) -> Self {
        self.automatic_before = Some(value);
        self
    }

    /// Set paragraph automatic after.
    #[must_use]
    pub const fn with_automatic_after(mut self, value: bool) -> Self {
        self.automatic_after = Some(value);
        self
    }

    /// Set paragraph contextual spacing.
    #[must_use]
    pub const fn with_contextual_spacing(mut self, value: bool) -> Self {
        self.contextual_spacing = Some(value);
        self
    }

    /// Replaces the positioned frame attached to the paragraph.
    #[must_use]
    pub const fn with_frame(mut self, frame: ParagraphFrame) -> Self {
        self.frame = Some(Some(frame));
        self
    }

    /// Removes the positioned frame attached to the paragraph.
    #[must_use]
    pub const fn clear_frame(mut self) -> Self {
        self.frame = Some(None);
        self
    }

    // A zero in a style overrides an inherited value, even if the local
    // paragraph model already holds zero.
    pub(super) fn style_resets(self, before: ParagraphLayout, out: &mut Vec<u8>) {
        for (reset, word) in [
            (
                self.space_before == Some(0) && before.space_before == 0,
                r"\sb0",
            ),
            (
                self.space_after == Some(0) && before.space_after == 0,
                r"\sa0",
            ),
            (
                self.left_indent == Some(0) && before.left_indent == 0,
                r"\li0",
            ),
            (
                self.right_indent == Some(0) && before.right_indent == 0,
                r"\ri0",
            ),
            (
                self.first_line_indent == Some(FirstLine::Exact(0))
                    && before.first_line_indent == 0,
                r"\fi0",
            ),
            (
                self.keep_together == Some(false) && !before.keep_together,
                r"\keep0",
            ),
            (
                self.keep_with_next == Some(false) && !before.keep_with_next,
                r"\keepn0",
            ),
            (
                self.page_break_before == Some(false) && !before.page_break_before,
                r"\pagebb0",
            ),
            (
                self.widow_control == Some(false) && !before.widow_control,
                r"\nowidctlpar",
            ),
            (
                self.automatic_before == Some(false) && !before.automatic_before,
                r"\sbauto0",
            ),
            (
                self.automatic_after == Some(false) && !before.automatic_after,
                r"\saauto0",
            ),
            (
                self.contextual_spacing == Some(false) && !before.contextual_spacing,
                r"\contextualspace0",
            ),
        ] {
            if reset {
                out.extend_from_slice(word.as_bytes());
            }
        }
    }

    pub(super) const fn fields(self) -> LayoutFields {
        let mut fields = 0u16;
        if self.space_before.is_some() {
            fields |= LayoutFields::SPACE_BEFORE;
        }
        if self.space_after.is_some() {
            fields |= LayoutFields::SPACE_AFTER;
        }
        if self.left_indent.is_some() {
            fields |= LayoutFields::LEFT_INDENT;
        }
        if self.right_indent.is_some() {
            fields |= LayoutFields::RIGHT_INDENT;
        }
        if self.first_line_indent.is_some() {
            fields |= LayoutFields::FIRST_LINE_INDENT;
        }
        if self.keep_together.is_some() {
            fields |= LayoutFields::KEEP_TOGETHER;
        }
        if self.keep_with_next.is_some() {
            fields |= LayoutFields::KEEP_WITH_NEXT;
        }
        if self.page_break_before.is_some() {
            fields |= LayoutFields::PAGE_BREAK_BEFORE;
        }
        if self.frame.is_some() {
            fields |= LayoutFields::FRAME;
        }
        if self.widow_control.is_some() {
            fields |= LayoutFields::WIDOW_CONTROL;
        }
        if self.outline_level.is_some() {
            fields |= LayoutFields::OUTLINE_LEVEL;
        }
        if self.automatic_before.is_some() {
            fields |= LayoutFields::AUTOMATIC_BEFORE;
        }
        if self.automatic_after.is_some() {
            fields |= LayoutFields::AUTOMATIC_AFTER;
        }
        if self.contextual_spacing.is_some() {
            fields |= LayoutFields::CONTEXTUAL_SPACING;
        }
        LayoutFields(fields)
    }

    /// Whether this delta changes the supplied layout.
    pub fn changes(self, current: ParagraphLayout) -> bool {
        let mut next = current;
        self.apply(&mut next);
        current != next
    }

    pub(super) fn apply(self, layout: &mut ParagraphLayout) {
        if let Some(value) = self.space_before {
            layout.space_before = value;
        }
        if let Some(value) = self.space_after {
            layout.space_after = value;
        }
        if let Some(value) = self.left_indent {
            layout.left_indent = value;
        }
        if let Some(value) = self.right_indent {
            layout.right_indent = value;
        }
        if let Some(value) = self.first_line_indent {
            layout.first_line_indent = match value {
                FirstLine::Exact(twips) => twips,
                FirstLine::ClearHanging => layout.first_line_indent.max(0),
            };
        }
        if let Some(value) = self.keep_together {
            layout.keep_together = value;
        }
        if let Some(value) = self.keep_with_next {
            layout.keep_with_next = value;
        }
        if let Some(value) = self.page_break_before {
            layout.page_break_before = value;
        }
        if let Some(value) = self.widow_control {
            layout.widow_control = value;
        }
        if let Some(value) = self.outline_level {
            layout.outline_level = Some(value);
        }
        if let Some(value) = self.automatic_before {
            layout.automatic_before = value;
        }
        if let Some(value) = self.automatic_after {
            layout.automatic_after = value;
        }
        if let Some(value) = self.contextual_spacing {
            layout.contextual_spacing = value;
        }
        if let Some(value) = self.frame {
            layout.frame = value;
        }
    }
}

/// One immutable-source selector and typed local paragraph-layout delta.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ParagraphLayoutUpdate {
    pub(super) position: Position,
    pub(super) patch: ParagraphLayoutPatch,
}

impl ParagraphLayoutUpdate {
    #[must_use]
    pub const fn new(position: Position, patch: ParagraphLayoutPatch) -> Self {
        Self { position, patch }
    }

    #[must_use]
    pub const fn position(self) -> Position {
        self.position
    }

    #[must_use]
    pub const fn patch(self) -> ParagraphLayoutPatch {
        self.patch
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct LayoutFields(u16);

impl LayoutFields {
    const SPACE_BEFORE: u16 = 1 << 0;
    const SPACE_AFTER: u16 = 1 << 1;
    const LEFT_INDENT: u16 = 1 << 2;
    const RIGHT_INDENT: u16 = 1 << 3;
    const FIRST_LINE_INDENT: u16 = 1 << 4;
    const KEEP_TOGETHER: u16 = 1 << 5;
    const KEEP_WITH_NEXT: u16 = 1 << 6;
    const PAGE_BREAK_BEFORE: u16 = 1 << 7;
    const WIDOW_CONTROL: u16 = 1 << 9;
    const OUTLINE_LEVEL: u16 = 1 << 10;
    const AUTOMATIC_BEFORE: u16 = 1 << 11;
    const AUTOMATIC_AFTER: u16 = 1 << 12;
    const CONTEXTUAL_SPACING: u16 = 1 << 13;
    const FRAME: u16 = 1 << 8;

    pub(super) const fn is_empty(self) -> bool {
        self.0 == 0
    }

    const fn overlaps(self, other: Self) -> bool {
        self.0 & other.0 != 0
    }
}

pub(super) fn layout_effect_keys(position: usize, fields: LayoutFields) -> Vec<String> {
    let mut effects = Vec::new();
    for (bit, name) in [
        (LayoutFields::SPACE_BEFORE, "space-before"),
        (LayoutFields::SPACE_AFTER, "space-after"),
        (LayoutFields::LEFT_INDENT, "left-indent"),
        (LayoutFields::RIGHT_INDENT, "right-indent"),
        (LayoutFields::FIRST_LINE_INDENT, "first-line-indent"),
        (LayoutFields::KEEP_TOGETHER, "keep-together"),
        (LayoutFields::KEEP_WITH_NEXT, "keep-with-next"),
        (LayoutFields::PAGE_BREAK_BEFORE, "page-break-before"),
        (LayoutFields::WIDOW_CONTROL, "widow-control"),
        (LayoutFields::OUTLINE_LEVEL, "outline-level"),
        (LayoutFields::AUTOMATIC_BEFORE, "automatic-before"),
        (LayoutFields::AUTOMATIC_AFTER, "automatic-after"),
        (LayoutFields::CONTEXTUAL_SPACING, "contextual-spacing"),
        (LayoutFields::FRAME, "frame"),
    ] {
        if fields.0 & bit != 0 {
            effects.push(format!("body:paragraph:{position}:layout:{name}"));
        }
    }
    effects
}

pub(super) fn first_layout_conflict(
    operations: &[(usize, LayoutFields, usize)],
    position: usize,
    fields: LayoutFields,
) -> Option<usize> {
    let start = operations.partition_point(|entry| entry.0 < position);
    operations
        .iter()
        .skip(start)
        .take_while(|entry| entry.0 == position)
        .find_map(|entry| entry.1.overlaps(fields).then_some(entry.2))
}

pub(super) fn apply_layout_to_raw(
    paragraph: &mut crate::types::Paragraph,
    layout: ParagraphLayout,
    fields: LayoutFields,
) {
    if fields.0 & LayoutFields::SPACE_BEFORE != 0 {
        paragraph.spacing.before = layout.space_before;
    }
    if fields.0 & LayoutFields::SPACE_AFTER != 0 {
        paragraph.spacing.after = layout.space_after;
    }
    if fields.0 & LayoutFields::LEFT_INDENT != 0 {
        paragraph.indentation.left = layout.left_indent;
    }
    if fields.0 & LayoutFields::RIGHT_INDENT != 0 {
        paragraph.indentation.right = layout.right_indent;
    }
    if fields.0 & LayoutFields::FIRST_LINE_INDENT != 0 {
        paragraph.indentation.first_line = layout.first_line_indent;
    }
    if fields.0 & LayoutFields::KEEP_TOGETHER != 0 {
        paragraph.keep_together = layout.keep_together;
    }
    if fields.0 & LayoutFields::KEEP_WITH_NEXT != 0 {
        paragraph.keep_next = layout.keep_with_next;
    }
    if fields.0 & LayoutFields::PAGE_BREAK_BEFORE != 0 {
        paragraph.page_break_before = layout.page_break_before;
    }
    if fields.0 & LayoutFields::WIDOW_CONTROL != 0 {
        paragraph.widow_control = layout.widow_control;
    }
    if fields.0 & LayoutFields::OUTLINE_LEVEL != 0 {
        paragraph.outline_level = layout.outline_level;
    }
    if fields.0 & LayoutFields::AUTOMATIC_BEFORE != 0 {
        paragraph.spacing_policy.automatic_before = layout.automatic_before;
    }
    if fields.0 & LayoutFields::AUTOMATIC_AFTER != 0 {
        paragraph.spacing_policy.automatic_after = layout.automatic_after;
    }
    if fields.0 & LayoutFields::CONTEXTUAL_SPACING != 0 {
        paragraph.spacing_policy.contextual_spacing = layout.contextual_spacing;
    }
    if fields.0 & LayoutFields::FRAME != 0 {
        paragraph.frame = layout.frame;
    }
}
