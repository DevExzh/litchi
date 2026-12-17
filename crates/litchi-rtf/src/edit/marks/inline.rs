//! Control-only edits to retained inline objects.

use super::hyperlink::{self, Operand};
use super::{ControlWord, Error, Group, Mark, Package, Source, Splice, Token};

impl Source<'_> {
    /// A field can have an extra pair of braces between it and the body.
    /// Only whitespace and opening braces may precede it in that wrapper.
    fn plain_body_wrapper(&self, group: &Group) -> bool {
        if group.depth == 1 {
            return true;
        }
        self.groups
            .iter()
            .find(|outer| outer.depth == 1 && outer.open < group.open && group.close < outer.close)
            .and_then(|outer| self.bytes().get(outer.range.start + 1..group.range.start))
            .is_some_and(|prefix| prefix.iter().all(|b| b.is_ascii_whitespace() || *b == b'{'))
    }

    /// Require a bijection with the retained collection. In particular, a
    /// lookalike inside a skipped destination must never shift an ordinal.
    fn body_group(&self, name: &[u8], count: usize, index: usize) -> Result<&Group, Error> {
        let mut selected = None;
        let mut seen = 0;
        for group in self.groups.iter().filter(|group| group.word == name) {
            if seen == index {
                selected = Some(group);
            }
            seen += 1;
        }
        selected
            .filter(|group| {
                seen == count
                    && group.open < group.close
                    && self.plain_body_wrapper(group)
                    && group.word_span.start == group.range.start + 1
            })
            .ok_or(Error::unsupported_source(
                "RTF inline edits require an unambiguous standalone body group",
            ))
    }
}

impl super::super::Edit {
    /// Change the displayed size of an inline picture in twips. A missing
    /// dimension requires an existing positive goal. Grouped, scaled and
    /// cropped pictures are unsupported.
    ///
    /// # Errors
    /// Returns an error for missing pictures, empty changes, dimensions outside
    /// 1 through 31680 twips, unsupported layout, conflicts or finite limits.
    pub fn set_picture_extent(
        &mut self,
        picture: usize,
        width: Option<i32>,
        height: Option<i32>,
    ) -> Result<&mut Self, Error> {
        let current = self
            .source
            .pictures()
            .get(picture)
            .ok_or(Error::DestinationOutOfRange("picture"))?;
        if self.source.picture_body_offset(picture).is_none()
            || (width.is_none() && height.is_none())
        {
            return Err(Error::unsupported_source(
                "an RTF body picture needs at least one dimension",
            ));
        }
        if width
            .into_iter()
            .chain(height)
            .any(|n| !(1..=31680).contains(&n))
        {
            return Err(Error::invalid_value(
                "RTF picture dimensions must be between 1 and 31680 twips",
            ));
        }
        if width.or(current.goal_width).is_none_or(|n| n <= 0)
            || height.or(current.goal_height).is_none_or(|n| n <= 0)
        {
            return Err(Error::unsupported_source(
                "RTF picture edits require two positive display dimensions",
            ));
        }
        self.stage_mark(Mark::Picture {
            picture,
            width,
            height,
        })
    }
}

/// The direct goals only describe the displayed extent for a flat,
/// unscaled, uncropped picture. Inspect the source before touching either
/// axis: the picture reader can ignore controls inside child groups.
fn check_picture_layout(source: &Source<'_>, group: &Group) -> Result<(), Error> {
    let unsupported = || {
        Error::unsupported_source(
            "RTF picture edits require a flat picture with unique dimensions, 100% scale and no cropping",
        )
    };
    let mut dimensions = [false; 4];
    let range = group.open + 2..group.close;
    for token in source.tokens.get(range).ok_or_else(unsupported)? {
        let seen = match token {
            Token::OpenBrace | Token::CloseBrace => return Err(unsupported()),
            Token::Control(ControlWord::PictureWidth(_)) => &mut dimensions[0],
            Token::Control(ControlWord::PictureHeight(_)) => &mut dimensions[1],
            Token::Control(ControlWord::PictureGoalWidth(_)) => &mut dimensions[2],
            Token::Control(ControlWord::PictureGoalHeight(_)) => &mut dimensions[3],
            Token::Control(
                ControlWord::PictureScaleX(100)
                | ControlWord::PictureScaleY(100)
                | ControlWord::PictureCropLeft(Some(0))
                | ControlWord::PictureCropRight(Some(0))
                | ControlWord::PictureCropTop(Some(0))
                | ControlWord::PictureCropBottom(Some(0)),
            ) => continue,
            Token::Control(
                ControlWord::PictureScaleX(_)
                | ControlWord::PictureScaleY(_)
                | ControlWord::PictureScaled(_)
                | ControlWord::PictureCropLeft(_)
                | ControlWord::PictureCropRight(_)
                | ControlWord::PictureCropTop(_)
                | ControlWord::PictureCropBottom(_)
                | ControlWord::Unknown(..)
                | ControlWord::Unicode(_),
            ) => return Err(unsupported()),
            _ => continue,
        };
        if std::mem::replace(seen, true) {
            return Err(unsupported());
        }
    }
    Ok(())
}

pub(super) fn picture_splices(
    source: &Source<'_>,
    package: &Package,
    index: usize,
    width: Option<i32>,
    height: Option<i32>,
    out: &mut Vec<Splice>,
) -> Result<(), Error> {
    let group = source.body_group(b"pict", package.pictures().len(), index)?;
    check_picture_layout(source, group)?;
    for (name, extent) in [("picwgoal", width), ("pichgoal", height)] {
        if let Some(value) = extent {
            source.control_splice(
                group.open + 2..group.close,
                group.word_span.end,
                &[name.as_bytes()],
                format!("\\{name}{value}"),
                out,
            )?;
        }
    }
    Ok(())
}

pub(super) fn verify_pictures(source: &Package, candidate: &Package, marks: &[Mark]) -> bool {
    source.pictures().len() == candidate.pictures().len()
        && source
            .pictures()
            .iter()
            .zip(candidate.pictures())
            .enumerate()
            .all(|(index, (before, after))| {
                if let Some(Mark::Picture { width, height, .. }) = marks
                    .iter()
                    .find(|mark| matches!(mark, Mark::Picture {picture,..} if *picture == index))
                {
                    let mut expected = before.clone();
                    expected.goal_width = width.or(before.goal_width);
                    expected.goal_height = height.or(before.goal_height);
                    expected == *after
                        && source.picture_body_offset(index) == candidate.picture_body_offset(index)
                } else {
                    before == after
                }
            })
}

/// Changes to a HYPERLINK instruction. Omitted arguments are retained.
/// An empty argument removes that operand. At least one target must remain.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct HyperlinkPatch<'a> {
    /// External address.
    pub url: Option<&'a str>,
    /// Bookmark in the target document.
    pub anchor: Option<&'a str>,
    /// Screen tip.
    pub tooltip: Option<&'a str>,
    /// Target frame.
    pub target_frame: Option<&'a str>,
}

impl super::super::Edit {
    /// Lock or unlock a field by zero-based index, retaining its cached result.
    ///
    /// # Errors
    /// Returns an error for a missing field, conflicting edits or finite limits.
    pub fn set_field_lock(&mut self, field: usize, locked: bool) -> Result<&mut Self, Error> {
        self.stage_mark(Mark::FieldLock { field, locked })
    }

    /// Edit the operands of a body hyperlink by zero-based field index.
    /// Does not open the target or refresh the displayed result.
    ///
    /// # Errors
    /// Returns an error for missing or unsupported fields, invalid operands,
    /// conflicting edits or finite limits.
    pub fn set_hyperlink(
        &mut self,
        field: usize,
        patch: HyperlinkPatch<'_>,
    ) -> Result<&mut Self, Error> {
        let link = self
            .source
            .fields()
            .get(field)
            .ok_or(Error::DestinationOutOfRange("field"))?
            .hyperlink()
            .ok_or(Error::unsupported_source("expected a parsed RTF hyperlink"))?;
        if link.owner() != crate::field::FieldOwner::Body
            || link.coordinates().is_some()
            || !link.unknown_switches().is_empty()
            || patch == HyperlinkPatch::default()
        {
            return Err(Error::unsupported_source(
                "RTF hyperlink edits require a body link without coordinates or unknown switches",
            ));
        }
        let url = patch
            .url
            .or(link.external_target())
            .filter(|s| !s.is_empty());
        let anchor = patch.anchor.or(link.bookmark()).filter(|s| !s.is_empty());
        if url.is_none() && anchor.is_none() {
            return Err(Error::invalid_value(
                "an RTF hyperlink needs an address or bookmark",
            ));
        }
        // Writer suppresses a tip on a framed link and when exporting
        // an external address with a bookmark as a field instruction.
        // Changing that layout must not change an untouched screen tip.
        if patch.tooltip.is_none() && link.screen_tip().is_some_and(|tip| !tip.is_empty()) {
            let visible = |url: Option<&str>, anchor: Option<&str>, frame: Option<&str>| {
                frame.is_none_or(str::is_empty)
                    && (url.is_none_or(str::is_empty) || anchor.is_none_or(str::is_empty))
            };
            if visible(link.external_target(), link.bookmark(), link.target_frame())
                != visible(url, anchor, patch.target_frame.or(link.target_frame()))
            {
                return Err(Error::unsupported_source(
                    "the RTF target change would alter screen tip visibility",
                ));
            }
        }
        let mut edits = Vec::new();
        for (operand, value) in [
            (Operand::Url, patch.url),
            (Operand::Anchor, patch.anchor),
            (Operand::Frame, patch.target_frame),
            (Operand::Tip, patch.tooltip),
        ] {
            if let Some(value) = value {
                if value.contains(['"', '\\']) || value.chars().any(char::is_control) {
                    return Err(Error::invalid_value(
                        "unsupported quoting in RTF hyperlink operand",
                    ));
                }
                edits.push((operand, value.to_owned()));
            }
        }
        self.stage_mark(Mark::Hyperlink { field, edits })
    }
}

pub(super) fn field_splices(
    source: &Source<'_>,
    package: &Package,
    field: usize,
    change: &Mark,
    out: &mut Vec<Splice>,
) -> Result<(), Error> {
    let group = source.body_group(b"field", package.fields().len(), field)?;
    if source
        .groups_named(b"field")
        .any(|inner| group.open < inner.open && inner.open < group.close)
    {
        return Err(Error::unsupported_source(
            "nested RTF field edits are ambiguous",
        ));
    }
    let mut instructions = source.groups_named(b"fldinst").filter(|child| {
        child.depth == group.depth + 1 && child.open > group.open && child.close < group.close
    });
    let inst = instructions
        .next()
        .filter(|_| instructions.next().is_none())
        .ok_or(Error::unsupported_source(
            "RTF field needs exactly one instruction destination",
        ))?;
    match change {
        Mark::FieldLock { locked, .. } => {
            source.control_splice(
                group.open + 2..group.close,
                group.word_span.end,
                &[b"fldlock"],
                if *locked {
                    "\\fldlock".to_owned()
                } else {
                    String::new()
                },
                out,
            )?;
        },
        Mark::Hyperlink { edits, .. } => hyperlink::splices(source, inst, edits, out)?,
        Mark::FieldInstruction { instruction, .. } => {
            simple_instruction(source, inst)?;
            let skip = if instruction.is_ascii() { "" } else { "\\uc1 " };
            out.push(Splice {
                range: inst.word_span.end..inst.range.end - 1,
                bytes: format!("{{{skip}{}}}", super::escape(instruction)),
            });
        },
        _ => return Err(Error::Internal("expected an RTF field edit")),
    }
    Ok(())
}

pub(super) fn simple_instruction(
    source: &Source<'_>,
    inst: &Group,
) -> Result<std::ops::Range<usize>, Error> {
    // A plain character stream, optionally surrounded by a single pair
    // of braces as emitted by Word. No group or control may disappear
    // just because the native field-code projection ignores it.
    let start = inst
        .next_word_index(&source.tokens, source.bytes(), &source.spans)
        .saturating_add(1);
    let mut tokens = source
        .tokens
        .get(start..inst.close)
        .ok_or(Error::unsupported_source("invalid RTF instruction bounds"))?;
    let mut content = inst.word_span.end..inst.range.end.saturating_sub(1);
    if let [Token::OpenBrace, inner @ .., Token::CloseBrace] = tokens {
        content.start = content.start.saturating_add(1);
        content.end = content.end.saturating_sub(1);
        tokens = inner;
    }
    if !tokens.iter().all(|token| match token {
        Token::Text(_) | Token::Control(ControlWord::Unicode(_)) => true,
        // A skip count in an untouched operand is part of that operand's
        // source spelling. The replacement uses the count at its own offset.
        Token::Control(ControlWord::UnicodeSkip(count)) => *count >= 0,
        _ => false,
    }) {
        return Err(Error::unsupported_source(
            "cannot replace an RTF field instruction containing groups, binary data or other controls",
        ));
    }
    Ok(content)
}
