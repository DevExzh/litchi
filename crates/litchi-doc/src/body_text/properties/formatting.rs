//! Source-preserving direct-format edits for character ranges and paragraph marks.
use super::{PARAGRAPH_REVISIONS, invalid, papx_body_sprms, papx_body_without, papx_style};
use crate::body_text::{self, Edit, Error, Refusal, Result, TextTarget, text_revision_intersects};
use crate::parts::pap::ParagraphProperties;
use litchi_core::Position;
impl Edit {
    // This entry point deliberately retains the original direct-override
    // semantics. Verified assignments use the separate ordered edit path.
    pub(crate) fn set_legacy_character_property(
        &mut self,
        target: TextTarget,
        property: body_text::CharacterProperty,
        enabled: bool,
    ) -> Result<()> {
        use crate::sprm_operations as op;
        let opcode = match property {
            body_text::CharacterProperty::Bold => op::SPRM_C_F_BOLD,
            body_text::CharacterProperty::Italic => op::SPRM_C_F_ITALIC,
            body_text::CharacterProperty::Underline => op::SPRM_C_KUL,
        };
        let value = Some(enabled);
        let span = body_text::resolve_target(&self.editor, target)?;
        if span.start_cp == span.end_cp {
            return Err(Error::Refused(Refusal::EmptyParagraph));
        }
        if let Some(dependency) = body_text::drawing_dependency(&span.text) {
            return Err(Error::Refused(Refusal::DrawingDependency { dependency }));
        }
        if body_text::has_structural_content(&span.text) {
            return Err(Error::Refused(Refusal::StructuralContent));
        }
        if text_revision_intersects(&self.editor, span.start_cp, span.end_cp)? {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        let before = self
            .editor
            .legacy_character_override(span.start_cp, span.end_cp, opcode)
            .map_err(Error::Invalid)?
            .ok_or(Error::Refused(Refusal::FormattingDependency))?;
        if before == value {
            return Ok(());
        }
        self.ensure_operation_capacity()?;
        self.editor
            .set_legacy_character_override(span.start_cp, span.end_cp, opcode, value)
            .map_err(Error::Invalid)?;
        self.changes.push(body_text::Change::Format {
            target,
            property,
            before,
            after: value,
        });
        Ok(())
    }

    pub(crate) fn check_character_fields(
        &self,
        document: &crate::Document,
        target: TextTarget,
    ) -> Result<()> {
        if document.fields_table().is_some() {
            let span = body_text::resolve_target(&self.editor, target)?;
            document
                .check_character_field_boundaries(crate::CpRange {
                    start: span.start_cp,
                    end: span.end_cp,
                })
                .map_err(Error::Invalid)?;
        }
        Ok(())
    }

    /// Stage a property-table edit with exact byte-patch undo. The primary
    /// editor applies its signature and protection policy at publication.
    pub(crate) fn set_formatting(
        &mut self,
        package: &crate::Package,
        assignment: crate::formatting::Assignment,
    ) -> Result<()> {
        use crate::formatting::Assignment;
        use crate::parts::chp::UnderlineStyle;
        use body_text::CharacterProperty;
        match assignment {
            Assignment::Run(t, _)
            | Assignment::Toggle(t, _, _)
            | Assignment::CharacterStyle(t, _)
            | Assignment::AutomaticColor(t) => {
                self.check_character_fields(&package.document(), t)?
            },
            Assignment::ParagraphStyle(pos, _) => {
                self.check_character_fields(&package.document(), TextTarget::body_paragraph(pos))?
            },
            Assignment::OutlineLevel(..) | Assignment::TableBorders(..) => {},
        }
        let changed = match assignment {
            Assignment::Toggle(target, property, enabled) => {
                use crate::sprm_operations as op;
                let opcode = match property {
                    CharacterProperty::Bold => op::SPRM_C_F_BOLD,
                    CharacterProperty::Italic => op::SPRM_C_F_ITALIC,
                    CharacterProperty::Underline => {
                        let pattern = if enabled {
                            UnderlineStyle::Single
                        } else {
                            UnderlineStyle::None
                        };
                        return self.set_underline(package, target, pattern);
                    },
                };
                self.set_direct_run_value(target, &[opcode], &[u8::from(enabled)])?
            },
            Assignment::AutomaticColor(target) => {
                // A palette reset alone leaves a preceding RGB operand
                // active in Writer. Set cvAuto and its palette fallback.
                use crate::sprm_operations::{SPRM_C_CV, SPRM_C_ICO};
                let [lo, hi] = SPRM_C_ICO.to_le_bytes();
                self.set_direct_run_value(
                    target,
                    &[SPRM_C_CV, SPRM_C_ICO],
                    &[0xff, 0xff, 0xff, 0xff, lo, hi, 0],
                )?
            },
            Assignment::CharacterStyle(target, style) => {
                return self.set_character_value(target, body_text::CharacterValue::Style(style));
            },
            Assignment::ParagraphStyle(position, style) => {
                return self.set_paragraph_style(position, style);
            },
            Assignment::TableBorders(position, changes) => {
                let table = package
                    .document()
                    .body_table(position)
                    .map_err(Error::Invalid)?
                    .ok_or(Error::Refused(Refusal::TargetNotFound))?;
                self.set_row_borders(&table, changes)?
            },
            Assignment::Run(target, value) => self.set_run_formatting(package, target, value)?,
            Assignment::OutlineLevel(position, level) => self.set_outline_level(position, level)?,
        };
        if changed {
            self.auxiliary_operations += 1;
            self.auxiliary_changed = true;
        }
        Ok(())
    }

    fn set_underline(
        &mut self,
        package: &crate::Package,
        target: TextTarget,
        pattern: crate::parts::chp::UnderlineStyle,
    ) -> Result<()> {
        use crate::formatting::underline::UnderlineEdit;
        let (start, end) = self.direct_character_range(target)?;
        // Only an earlier paragraph-style assignment can change the
        // baseline of the admitted document in this formatting batch.
        let mut styles = self
            .changes
            .iter()
            .rev()
            .filter_map(|change| match change {
                body_text::Change::Mark(super::MarkChange::ParagraphStyle {
                    position,
                    after,
                    ..
                }) => Some((*position, *after)),
                _ => None,
            })
            .peekable();
        let staged_style = if styles.peek().is_some() {
            let paragraphs = body_text::source_paragraphs(&self.editor)?;
            styles.find_map(|(position, index)| {
                let p = paragraphs.get(position.get())?;
                (p.start_cp <= start && end <= p.end_cp).then_some(index)
            })
        } else {
            None
        };
        match self
            .editor
            .stage_underline(&package.document(), start, end, pattern, staged_style)
            .map_err(Error::Invalid)?
        {
            UnderlineEdit::Unchanged => Ok(()),
            UnderlineEdit::Semantic => self.set_character_property(
                target,
                body_text::CharacterProperty::Underline,
                pattern == crate::parts::chp::UnderlineStyle::Single,
            ),
            UnderlineEdit::Patched => {
                self.ensure_operation_capacity()?;
                self.auxiliary_operations += 1;
                self.auxiliary_changed = true;
                Ok(())
            },
        }
    }

    fn set_run_formatting(
        &mut self,
        package: &crate::Package,
        target: TextTarget,
        value: crate::formatting::RunValue,
    ) -> Result<bool> {
        use crate::formatting::RunValue;
        use crate::sprm_operations as op;

        if matches!(value, RunValue::Spacing(v) if !(-31_680..=31_680).contains(&v)) {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        let (opcodes, operand): (&[u16], Vec<u8>) = match value {
            RunValue::Underline(v) => {
                self.set_underline(package, target, v)?;
                // The underline path records either a Boolean change or
                // an exact byte patch including its colour.
                return Ok(false);
            },
            RunValue::Highlight(v) => (&[op::SPRM_C_ICO_HIGHLIGHT], vec![v.wire_code()]),
            RunValue::Spacing(v) => (&[op::SPRM_C_DXA_SPACE], v.to_le_bytes().to_vec()),
            RunValue::LatinLanguage(v) => (
                &[op::SPRM_C_RG_LID0, op::SPRM_C_RG_LID0_80, op::SPRM_C_LID],
                v.to_le_bytes().to_vec(),
            ),
            RunValue::EastAsianLanguage(v) => (
                &[op::SPRM_C_RG_LID1, op::SPRM_C_RG_LID1_80],
                v.to_le_bytes().to_vec(),
            ),
            // Older litchi writers used the same operation with an incorrect
            // special bit. Remove that spelling when writing the standard LID.
            RunValue::ComplexScriptLanguage(v) => {
                (&[op::SPRM_C_LID_BI, 0x4A5F], v.to_le_bytes().to_vec())
            },
            RunValue::Hidden(v) => (&[op::SPRM_C_F_VANISH], vec![u8::from(v)]),
            RunValue::DoubleStrike(v) => (&[op::SPRM_C_F_D_STRIKE], vec![u8::from(v)]),
        };
        if let RunValue::LatinLanguage(id)
        | RunValue::EastAsianLanguage(id)
        | RunValue::ComplexScriptLanguage(id) = value
            && crate::formatting::language_tag(id).is_none()
        {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        self.set_direct_run_value(target, opcodes, &operand)
    }

    fn set_direct_run_value(
        &mut self,
        target: TextTarget,
        opcodes: &[u16],
        operand: &[u8],
    ) -> Result<bool> {
        let (start, end) = self.direct_character_range(target)?;
        // Replace historical synonyms too. The first opcode is the one
        // emitted by the writer for a fresh Word 97 document.
        let mut direct = opcodes[0].to_le_bytes().to_vec();
        direct.extend_from_slice(operand);
        if self
            .editor
            .has_direct_character_value(start, end, opcodes, &direct)
            .map_err(Error::Invalid)?
        {
            return Ok(false);
        }
        use crate::sprm_operations::{SPRM_C_F_D_STRIKE, SPRM_C_F_STRIKE};
        let opcodes = if opcodes == [SPRM_C_F_D_STRIKE]
            && operand == [0]
            && self
                .editor
                .preserve_single_strike(start, end)
                .map_err(Error::Invalid)?
        {
            direct.extend_from_slice(&SPRM_C_F_STRIKE.to_le_bytes());
            direct.push(1);
            &[SPRM_C_F_D_STRIKE, SPRM_C_F_STRIKE][..]
        } else {
            opcodes
        };
        self.ensure_operation_capacity()?;
        self.editor
            .set_character_sprms(start, end, opcodes, &direct)
            .map_err(Error::Invalid)?;
        Ok(true)
    }

    fn direct_character_range(&self, target: TextTarget) -> Result<(u32, u32)> {
        let span = body_text::resolve_character_target(&self.editor, target)?;
        if span.start_cp == span.end_cp {
            return Err(Error::Refused(Refusal::EmptyParagraph));
        }
        // A leading section break can belong to the following paragraph.
        // Formatting that run leaves its text and section table untouched.
        let content = if matches!(target, TextTarget::BodySpan { start: 0, .. }) {
            span.text.strip_prefix('\x0c').unwrap_or(&span.text)
        } else {
            &span.text
        };
        if let Some(dependency) = body_text::drawing_dependency(content) {
            return Err(Error::Refused(Refusal::DrawingDependency { dependency }));
        }
        if content.is_empty() || body_text::has_structural_content(content) {
            return Err(Error::Refused(Refusal::StructuralContent));
        }
        if text_revision_intersects(&self.editor, span.start_cp, span.end_cp)? {
            return Err(Error::Refused(Refusal::TrackedText));
        }

        Ok((span.start_cp, span.end_cp))
    }

    fn set_outline_level(&mut self, position: Position, level: u8) -> Result<bool> {
        if level > 9 {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        let paragraphs = body_text::source_paragraphs(&self.editor)?;
        let p = paragraphs
            .get(position.get())
            .ok_or(Error::Refused(Refusal::ParagraphNotFound))?;
        let mut start = p.start_cp;
        let mut cp = start;
        let mut changed = false;
        if p.text.contains('\x0c') {
            // A main-story facade paragraph may join two native paragraphs
            // across a section mark. Each keeps its own style and PAPX.
            for ch in p.text.chars() {
                let next = cp
                    .checked_add(if ch.len_utf16() == 2 { 2 } else { 1 })
                    .ok_or_else(body_text::cp_overflow)?;
                if ch == '\x0c' && self.editor.papx_ends_at_cp(cp).map_err(Error::Invalid)? {
                    if start < cp {
                        changed |= self.set_outline_span(start, cp, level)?;
                    }
                    start = next;
                }
                cp = next;
            }
        }
        Ok(self.set_outline_span(start, p.end_cp, level)? || changed)
    }

    fn set_outline_span(&mut self, start: u32, mark: u32, level: u8) -> Result<bool> {
        use crate::sprm_operations::SPRM_P_OUT_LVL;
        let grpprl = self.untracked_papx(mark)?;
        let istd = papx_style(&grpprl)?;
        if table_property_pointer(&papx_body_sprms(&grpprl[2..])?)?.is_some() {
            return Err(Error::Refused(Refusal::FormattingDependency));
        }
        let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
        let mut direct = papx_body_without(&grpprl[2..], &[])?;
        let effective = ParagraphProperties::cascade_styles(
            Some(istd),
            &direct,
            &sheet,
            &mut crate::ToleranceReport::default(),
        )
        .map_err(Error::Invalid)?;
        // Heading 1 through Heading 9 ignore sprmPOutLvl ([MS-DOC] 2.6.2).
        if let Some(heading @ 1..=9) = effective.style_index {
            if u16::from(level) + 1 == heading {
                return Ok(false);
            }
            return Err(Error::Refused(Refusal::FormattingDependency));
        }
        if effective.outline_level.unwrap_or(9) == level {
            return Ok(false);
        }
        direct = papx_body_without(&direct, &[SPRM_P_OUT_LVL])?;
        let mut after = istd.to_le_bytes().to_vec();
        after.extend_from_slice(&direct);
        after.extend_from_slice(&SPRM_P_OUT_LVL.to_le_bytes());
        after.push(level);
        self.ensure_operation_capacity()?;
        self.editor
            .set_paragraph_grpprl(start, mark, after)
            .map_err(Error::Invalid)?;
        Ok(true)
    }

    fn set_row_borders(
        &mut self,
        table: &crate::Table,
        changes: crate::writer::tap::TableBorders,
    ) -> Result<bool> {
        use crate::formatting::RowEdit;
        use crate::writer::tap::TableBorders;
        let mut edits = Vec::new();
        // Row marks are ordered in CP space. Walk the text revisions once
        // for the table instead of rebuilding the revision list per row.
        let mut revisions = self
            .editor
            .revisions()
            .map_err(Error::Invalid)?
            .into_iter()
            .filter(|rev| {
                matches!(
                    rev.kind,
                    body_text::RevisionKind::Insertion
                        | body_text::RevisionKind::Deletion
                        | body_text::RevisionKind::MoveFrom
                        | body_text::RevisionKind::MoveTo
                )
            })
            .peekable();
        for row in table.rows_ref() {
            let range = row
                .cp_range()
                .ok_or(Error::Refused(Refusal::StructuralContent))?;
            let end = range.end();
            let mark = end
                .checked_sub(1)
                .filter(|cp| *cp >= range.start())
                .ok_or(Error::Refused(Refusal::StructuralContent))?;
            while revisions.peek().is_some_and(|r| r.end_cp <= mark) {
                drop(revisions.next());
            }
            if row.formatting_revision().is_some()
                || row.properties_preserved_for_revision()
                || revisions.peek().is_some_and(|r| r.start_cp < end)
            {
                return Err(Error::Refused(Refusal::TrackedText));
            }
            let before = self
                .editor
                .row_end_papx(mark)
                .map_err(Error::Invalid)?
                .ok_or(Error::Refused(Refusal::StructuralContent))?;
            let style = before
                .get(..2)
                .ok_or_else(|| invalid("row PAPX has no style index"))?;
            let body = &before[2..];
            let sprms = papx_body_sprms(body)?;
            let initial = TableBorders::of(
                row.properties()
                    .ok_or(Error::Refused(Refusal::StructuralContent))?,
            );
            let pointer = table_property_pointer(&sprms)?;
            let indirect = if let Some((offset, fc)) = pointer {
                // Prls following sprmPTableProps are an inline fallback.
                // Change the referenced properties as well, without mutating
                // the source block (it can be shared with another table).
                let data = self.editor.row_data_group(fc).map_err(Error::Invalid)?;
                let records = crate::sprm::parse_sprms(data)
                    .map_err(|_bad| invalid("malformed DOC row property data"))?;
                if table_property_pointer(&records)?.is_some() {
                    return Err(Error::Refused(Refusal::FormattingDependency));
                }
                let Some(edited) = edited_border_group(data, &records, initial, changes)? else {
                    continue;
                };
                if edited.len() > 0x3fa2 {
                    return Err(Error::Refused(Refusal::FormattingDependency));
                }
                Some((2 + offset + 2, edited))
            } else {
                None
            };
            let inline = edited_border_group(body, &sprms, initial, changes)?;
            if inline.is_none() && indirect.is_none() {
                continue;
            }
            let mut papx = style.to_vec();
            papx.extend_from_slice(inline.as_deref().unwrap_or(body));
            // An oversized fallback would require another indirection.
            if papx.len() > 487 {
                return Err(Error::Refused(Refusal::FormattingDependency));
            }
            edits.push(RowEdit {
                mark,
                papx,
                indirect,
            });
        }
        if edits.is_empty() {
            return Ok(false);
        }
        self.ensure_operation_capacity()?;
        self.editor
            .set_row_end_grpprls(edits, self.source.source_limits().max_entry_bytes())
            .map_err(Error::Invalid)?;
        Ok(true)
    }
}

/// An active row-property pointer, or a typed refusal when edits could
/// cross a revision wall or a huge paragraph-property block.
fn table_property_pointer(sprms: &[crate::sprm::Sprm]) -> Result<Option<(usize, u32)>> {
    use crate::sprm_operations::{
        SPRM_P_HUGE_PAPX, SPRM_P_TABLE_PROPS, SPRM_T_PROP_RMARK, SPRM_T_WALL,
    };
    let mut pointer = None;
    for s in sprms {
        if PARAGRAPH_REVISIONS.contains(&s.opcode)
            || (s.opcode == crate::sprm_operations::SPRM_P_WALL && s.operand_byte() != Some(0))
            || matches!(s.opcode, SPRM_P_HUGE_PAPX | SPRM_T_PROP_RMARK | SPRM_T_WALL)
        {
            return Err(Error::Refused(Refusal::FormattingDependency));
        }
        if matches!(s.opcode, SPRM_P_TABLE_PROPS | 0x6462) {
            if pointer.is_some() {
                return Err(Error::Refused(Refusal::FormattingDependency));
            }
            pointer = Some((
                s.offset,
                s.operand_dword()
                    .ok_or_else(|| invalid("row property pointer has no offset"))?,
            ));
        }
    }
    Ok(pointer)
}

/// Replace selected BRC80/BRC sides without re-encoding unrelated records or
/// other sides of a producer's existing border arrays.
fn edited_border_group(
    body: &[u8],
    sprms: &[crate::sprm::Sprm],
    inherited: crate::writer::tap::TableBorders,
    changes: crate::writer::tap::TableBorders,
) -> Result<Option<Vec<u8>>> {
    use crate::sprm_operations::SPRM_T_TABLE_BORDERS;
    use crate::writer::tap::{TableBorders, row_border_operands};
    const BORDERS80: u16 = 0xd605;
    let mut sides = inherited.sides();
    if let Some(last) = sprms
        .iter()
        .rev()
        .find(|s| matches!(s.opcode, BORDERS80 | SPRM_T_TABLE_BORDERS))
    {
        let arena = bumpalo::Bump::new();
        let mut tolerance = crate::ToleranceReport::default();
        let direct = crate::parts::tap_parser::TapParser::new(&arena)
            .parse_tap_with_report(&body[last.offset..last.offset + last.size], &mut tolerance)
            .map_err(Error::Invalid)?;
        if !tolerance.is_clean() {
            return Err(Error::Refused(Refusal::FormattingDependency));
        }
        sides = TableBorders::of(&direct).sides();
    }
    let previous = sides;
    let mask = changes.sides();
    for (slot, request) in sides.iter_mut().zip(mask) {
        if let Some(border) = request {
            if border.spacing > 31
                || (border.border_type != crate::parts::tap::BorderType::None
                    && !(2..=96).contains(&border.width))
            {
                return Err(Error::Refused(Refusal::InvalidProperty));
            }
            *slot = (border.border_type != crate::parts::tap::BorderType::None).then_some(border);
        }
    }
    if previous == sides {
        return Ok(None);
    }
    let (old, full) =
        row_border_operands(sides).map_err(|_invalid| Error::Refused(Refusal::InvalidProperty))?;
    let mut last_border = None;
    let mut after = Vec::with_capacity(body.len());
    for s in sprms {
        let bytes = &body[s.offset..s.offset + s.size];
        let (width, encoded): (usize, &[u8]) = match s.opcode {
            BORDERS80 => (4, &old),
            SPRM_T_TABLE_BORDERS => (8, &full),
            _ => {
                after.extend_from_slice(bytes);
                continue;
            },
        };
        if bytes.len() != 3 + 6 * width {
            return Err(invalid("incorrect DOC row border operand length"));
        }
        after.extend_from_slice(&bytes[..3]);
        for ((request, existing), next) in mask
            .iter()
            .zip(bytes[3..].chunks_exact(width))
            .zip(encoded.chunks_exact(width))
        {
            after.extend_from_slice(if request.is_some() { next } else { existing });
        }
        last_border = Some(s.opcode);
    }
    if last_border.is_none() {
        after.extend_from_slice(&BORDERS80.to_le_bytes());
        after.push(24);
        after.extend_from_slice(&old);
    }
    if last_border != Some(SPRM_T_TABLE_BORDERS) {
        after.extend_from_slice(&SPRM_T_TABLE_BORDERS.to_le_bytes());
        after.push(48);
        after.extend_from_slice(&full);
    }
    Ok(Some(after))
}

impl Edit {
    /// Validate the actual serialized FKPs, including assignments made
    /// directly through Package without a unified operations facade.
    pub(crate) fn verify_formatting(
        &self,
        package: &crate::Package,
        assignments: &[crate::formatting::Assignment],
    ) -> crate::package::edit::Result<()> {
        use crate::body_text::{CharacterProperty, CharacterValue};
        use crate::formatting::{
            Assignment, CharacterSetting as Setting, FormattingRange, RunValue,
        };
        use crate::parts::chp::UnderlineStyle;
        use std::collections::BTreeMap;

        let mut targets = BTreeMap::new();
        for &a in assignments {
            let (target, setting) = match a {
                Assignment::Toggle(target, property, on) => (
                    target,
                    match property {
                        CharacterProperty::Bold => Setting::Bold(on),
                        CharacterProperty::Italic => Setting::Italic(on),
                        CharacterProperty::Underline => Setting::Run(RunValue::Underline(if on {
                            UnderlineStyle::Single
                        } else {
                            UnderlineStyle::None
                        })),
                    },
                ),
                Assignment::Run(target, value) => (target, Setting::Run(value)),
                Assignment::AutomaticColor(target) => {
                    (target, Setting::Value(CharacterValue::Color(None)))
                },
                Assignment::CharacterStyle(target, style) => {
                    (target, Setting::Value(CharacterValue::Style(style)))
                },
                Assignment::ParagraphStyle(pos, style) => {
                    let (start, end, _) = self.untracked_paragraph(pos)?;
                    if start < end {
                        targets
                            .entry(crate::CpRange { start, end })
                            .or_insert_with(Vec::new)
                            .push(Setting::ParagraphStyle(style));
                    }
                    continue;
                },
                Assignment::OutlineLevel(..) | Assignment::TableBorders(..) => continue,
            };
            let span = body_text::resolve_target(&self.editor, target)?;
            let range = crate::CpRange {
                start: span.start_cp,
                end: span.end_cp,
            };
            if !range.is_empty() {
                targets.entry(range).or_insert_with(Vec::new).push(setting);
            }
        }
        if targets.is_empty() {
            return Ok(());
        }
        let ranges = targets
            .into_iter()
            .map(|(range, settings)| FormattingRange {
                before: range,
                after: range,
                settings,
            })
            .collect::<Vec<_>>();
        let source = package.document();
        let staged = self.clone().commit_with_package()?.validated;
        let after = staged.as_ref().map_or(&source, |p| &p.document);
        source.verify_character_formatting(after, &ranges)?;
        Ok(())
    }
}
