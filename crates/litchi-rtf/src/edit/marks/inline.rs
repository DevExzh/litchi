//! Control-only edits to retained inline objects.

use super::{Error, Group, Mark, Package, Source, Splice};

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
    /// dimension retains its original control. Scaling and data are preserved.
    ///
    /// # Errors
    /// Returns an error for missing pictures, empty changes, dimensions outside
    /// 1 through 31680 twips, inexact scaling, conflicts or finite limits.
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
        let goal = |extent: i32, scale: Option<i32>| {
            let scale = scale.unwrap_or(100);
            if !(1..=31680).contains(&extent) {
                return Err(Error::invalid_value(
                    "RTF picture dimensions must be between 1 and 31680 twips",
                ));
            }
            if scale <= 0 || (extent * 100) % scale != 0 {
                return Err(Error::unsupported_source(
                    "RTF picture extent must be exactly representable at its existing scale",
                ));
            }
            Ok(extent * 100 / scale)
        };
        let width = width
            .map(|value| goal(value, current.scale_x))
            .transpose()?;
        let height = height
            .map(|value| goal(value, current.scale_y))
            .transpose()?;
        self.stage_mark(Mark::Picture {
            picture,
            width,
            height,
        })
    }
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
            || !link.unknown_switches().is_empty()
            || patch == HyperlinkPatch::default()
        {
            return Err(Error::unsupported_source(
                "RTF hyperlink edits require a body link with known switches",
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
        let mut instruction = String::from("HYPERLINK");
        if link.opens_in_new_window() {
            instruction.push_str(" \\n");
        }
        for (switch, value) in [
            ("", url),
            ("\\l ", anchor),
            ("\\t ", patch.target_frame.or(link.target_frame())),
            ("\\m ", link.coordinates()),
            // Some importers consume the remainder of the instruction
            // as part of the screen tip, including trailing whitespace.
            ("\\o ", patch.tooltip.or(link.screen_tip())),
        ] {
            if let Some(value) = value.filter(|s| !s.is_empty()) {
                if value.contains(['"', '\\']) || value.chars().any(char::is_control) {
                    return Err(Error::unsupported_source(
                        "unsupported quoting in RTF hyperlink operand",
                    ));
                }
                instruction.push(' ');
                instruction.push_str(switch);
                instruction.push('"');
                instruction.push_str(value);
                instruction.push('"');
            }
        }
        self.stage_mark(Mark::Hyperlink { field, instruction })
    }
}

pub(super) fn field_splices(
    source: &Source<'_>,
    package: &Package,
    field: usize,
    locked: Option<bool>,
    instruction: Option<&str>,
    out: &mut Vec<Splice>,
) -> Result<(), Error> {
    use super::{ControlWord, Token};

    let group = source.body_group(b"field", package.fields().len(), field)?;
    let mut instructions = source.groups_named(b"fldinst").filter(|child| {
        child.depth == group.depth + 1 && child.open > group.open && child.close < group.close
    });
    let inst = instructions
        .next()
        .filter(|_| instructions.next().is_none())
        .ok_or(Error::unsupported_source(
            "RTF field needs exactly one instruction destination",
        ))?;
    if let Some(on) = locked {
        source.control_splice(
            group.open + 2..group.close,
            group.word_span.end,
            &[b"fldlock"],
            if on {
                "\\fldlock".to_owned()
            } else {
                String::new()
            },
            out,
        )?;
    }
    if let Some(instruction) = instruction {
        // A plain character stream, optionally surrounded by a single pair
        // of braces as emitted by Word. No group or control may disappear
        // just because the native field-code projection ignores it.
        let start = inst.next_word_index(&source.tokens, source.bytes(), &source.spans) + 1;
        let mut tokens = source
            .tokens
            .get(start..inst.close)
            .ok_or(Error::unsupported_source("invalid RTF instruction bounds"))?;
        if let [Token::OpenBrace, inner @ .., Token::CloseBrace] = tokens {
            tokens = inner;
        }
        if !tokens.iter().all(|token| {
            matches!(
                token,
                Token::Text(_)
                    | Token::Control(ControlWord::Unicode(_) | ControlWord::UnicodeSkip(1))
            )
        }) {
            return Err(Error::unsupported_source(
                "cannot replace an RTF field instruction containing groups, binary data or other controls",
            ));
        }
        let skip = if instruction.is_ascii() { "" } else { "\\uc1 " };
        out.push(Splice {
            range: inst.word_span.end..inst.range.end - 1,
            bytes: format!("{{{skip}{}}}", super::escape(instruction)),
        });
    }
    Ok(())
}
