#![allow(
    clippy::cast_possible_truncation,
    clippy::expect_used,
    clippy::map_err_ignore,
    clippy::wildcard_enum_match_arm,
    reason = "legacy module confines validated BIFF12 field narrowing or exact signed-bit reinterpretation, extraction after an immediately preceding structural invariant check, normalization into the module's stable typed public error, an intentional opaque or future-variant fallback to this codec boundary"
)]

//! Structural and feature-level validation for XLSB worksheet records.

use super::model::{CellsReader, Dimensions};
use crate::conditional_formatting::{
    AxisPosition14, Bar, Bar14, Color, Formatting, Icon, IconSet, IconSet14, RecordKind, Rule,
    RuleType, Scale, Value, icon_count14, parse_rule_extension_guid,
};
use crate::data_validation::prelude::{Prelude, Step};
use crate::leniency::{ReservedFieldDefect, Tolerance};
use crate::package::cell::CellHeader;
use crate::package::data_validation::Validation;
use crate::package::error::{Error, Result};
use crate::raw::{Kind, kind};
use crate::sheet::{AutoFilter, ColumnInfo, RowInfo, SheetProtection, StrongProtection};
use litchi_core::binary;
use std::collections::{HashMap, HashSet};
use std::io::Read;

/// `BrtColInfo` flag bits MS-XLSB 2.4.323 defines: fHidden, fUserSet,
/// fBestFit, fPhonetic, iOutLevel, and fCollapsed.
const COLUMN_INFO_DEFINED_FLAGS: u16 = 0x170F;

impl<'a, RS> CellsReader<'a, RS>
where
    RS: Read,
{
    pub(super) fn parse_column_info(
        data: &[u8],
        cell_xf_count: usize,
        mut tolerance: Tolerance<'_>,
    ) -> Result<ColumnInfo> {
        if data.len() != 18 {
            return Err(Error::InvalidLength {
                expected: 18,
                found: data.len(),
            });
        }
        let first_column = binary::read_u32_le_at(data, 0)?;
        let last_column = binary::read_u32_le_at(data, 4)?;
        let width_raw = binary::read_u32_le_at(data, 8)?;
        let style_id = binary::read_u32_le_at(data, 12)?;
        let mut flags = binary::read_u16_le_at(data, 16)?;
        if first_column > last_column || last_column >= 0x4000 {
            return Err(Error::Unrecognized {
                typ: "BrtColInfo range",
                val: "..=",
            });
        }
        if width_raw > 0xFFFF {
            return Err(Error::Unrecognized {
                typ: "BrtColInfo coldx",
                val: "unexpected value",
            });
        }
        if style_id as usize >= cell_xf_count {
            return Err(Error::Unrecognized {
                typ: "BrtColInfo ixfe",
                val: "(cell XF count )",
            });
        }
        // MS-XLSB 2.4.323: reserved1, unused1, and reserved2 MUST be ignored.
        let reserved = flags & !COLUMN_INFO_DEFINED_FLAGS;
        if reserved != 0 {
            tolerance.tolerate(
                ReservedFieldDefect::ColumnInfoFlags,
                kind::COL_INFO,
                first_column,
                u32::from(reserved),
                || Error::Unrecognized {
                    typ: "BrtColInfo flags",
                    val: "0x",
                },
            )?;
            flags &= COLUMN_INFO_DEFINED_FLAGS;
        }
        Ok(ColumnInfo {
            first_column,
            last_column,
            width: f64::from(width_raw) / 256.0,
            style_id,
            hidden: flags & 0x0001 != 0,
            user_set_width: flags & 0x0002 != 0,
            best_fit: flags & 0x0004 != 0,
            show_phonetic: flags & 0x0008 != 0,
            outline_level: ((flags >> 8) & 7) as u8,
            collapsed: flags & 0x1000 != 0,
        })
    }

    #[cfg(test)]
    pub(super) fn decode_cell_header(data: &[u8], cell_xf_count: usize) -> Result<CellHeader> {
        decode_cell_header_with(
            data,
            cell_xf_count,
            kind::CELL_BLANK,
            0,
            Tolerance::refusing(),
        )
    }

    pub(super) fn resolve_conditional_formatting_links(&mut self) -> Result<()> {
        let mut classic = HashMap::new();
        for formatting in &self.conditional_formattings {
            if formatting.record_kind != RecordKind::Classic {
                continue;
            }
            for rule in &formatting.rules {
                let Some(guid) = rule.classic_extension_guid else {
                    continue;
                };
                let bar = rule.data_bar.as_ref().ok_or(Error::Unrecognized {
                    typ: "BrtCFRuleExt",
                    val: "is attached to a non-data-bar rule",
                })?;
                if classic
                    .insert(guid, (rule.priority, bar.min_length, bar.max_length))
                    .is_some()
                {
                    return Err(Error::Unrecognized {
                        typ: "BrtCFRuleExt",
                        val: "duplicate GUID",
                    });
                }
            }
        }

        let mut matched = HashSet::new();
        for formatting in &mut self.conditional_formattings {
            if formatting.record_kind != RecordKind::Extension14 {
                continue;
            }
            for rule in &mut formatting.rules {
                let Some(metadata) = rule.extension14.as_mut() else {
                    continue;
                };
                if metadata.priority != -1 {
                    continue;
                }
                metadata.linked_classic_priority = None;
                if !metadata.guid_present {
                    continue;
                }
                let Some(&(priority, classic_min, classic_max)) = classic.get(&metadata.guid)
                else {
                    continue;
                };
                if !matched.insert(metadata.guid) {
                    return Err(Error::Unrecognized {
                        typ: "BrtBeginCFRule14",
                        val: "multiple data-bar extensions use the same GUID",
                    });
                }
                let bar = rule
                    .data_bar14
                    .as_ref()
                    .expect("validated CFRule14 visualization");
                let expected_lengths = if bar.min_length == 0 && bar.max_length == 100 {
                    (10, 90)
                } else {
                    (bar.min_length, bar.max_length)
                };
                if (classic_min, classic_max) != expected_lengths {
                    return Err(Error::Unrecognized {
                        typ: "BrtBeginDatabar14",
                        val: "widths do not agree with the linked classic data bar",
                    });
                }
                metadata.linked_classic_priority = Some(priority);
            }
        }
        if let Some(_orphan) = classic.keys().find(|guid| !matched.contains(*guid)) {
            return Err(Error::Unrecognized {
                typ: "BrtCFRuleExt",
                val: "GUID has no matching data-bar extension",
            });
        }
        Ok(())
    }

    pub(super) fn consume_classic_data_validations(&mut self, expected_count: u32) -> Result<()> {
        let start = self.data_validations.len();
        let mut prelude = Prelude::default();
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;
            if prelude.feed(typ, &self.buf, self.raw_limits)? != Step::Other {
                continue;
            }
            match typ {
                kind::D_VAL => {
                    let location = u32::try_from(self.data_validations.len()).unwrap_or(u32::MAX);
                    let rule = Validation::parse_classic_with(
                        &self.buf,
                        prelude.take_list()?,
                        self.formula_context,
                        self.raw_limits,
                        &mut Tolerance::recording(&mut self.tolerance),
                        location,
                    )?;
                    self.data_validations.push(rule);
                },
                kind::END_D_VALS => {
                    if !self.buf.is_empty() {
                        return Err(Error::InvalidLength {
                            expected: 0,
                            found: self.buf.len(),
                        });
                    }
                    prelude.finish()?;
                    break;
                },
                _ => {
                    return Err(Error::Unrecognized {
                        typ: "BrtBeginDVals collection",
                        val: "unexpected record",
                    });
                },
            }
        }
        let found = self.data_validations.len() - start;
        if found != expected_count as usize {
            return Err(Error::Unrecognized {
                typ: "BrtBeginDVals count",
                val: "declared",
            });
        }
        Ok(())
    }

    pub(super) fn consume_extension_data_validations(&mut self, expected_count: u32) -> Result<()> {
        let start = self.data_validations.len();
        let mut prelude = Prelude::default();
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;
            // An extended rule can have the same ACUID prefix as a classic
            // rule. Its formula list belongs to the FRT header itself.
            match prelude.feed(typ, &self.buf, self.raw_limits)? {
                Step::Other => {},
                Step::Begin | Step::End { list: false } => continue,
                Step::Content if typ == kind::REVISION_PTR && self.buf.len() == 16 => continue,
                _ => {
                    return Err(Error::Unrecognized {
                        typ: "BrtDVal14 identifier",
                        val: "expected a worksheet validation identifier",
                    });
                },
            }
            match typ {
                kind::D_VAL14 => {
                    prelude.take_list()?;
                    let location = u32::try_from(self.data_validations.len()).unwrap_or(u32::MAX);
                    self.data_validations
                        .push(Validation::parse_extension14_with(
                            &self.buf,
                            self.formula_context,
                            self.raw_limits,
                            &mut Tolerance::recording(&mut self.tolerance),
                            location,
                        )?);
                },
                kind::END_D_VALS14 => {
                    prelude.finish()?;
                    if !self.buf.is_empty() {
                        return Err(Error::InvalidLength {
                            expected: 0,
                            found: self.buf.len(),
                        });
                    }
                    break;
                },
                _ => {
                    return Err(Error::Unrecognized {
                        typ: "BrtBeginDVals14 collection",
                        val: "unexpected record",
                    });
                },
            }
        }
        let found = self.data_validations.len() - start;
        if found != expected_count as usize {
            return Err(Error::Unrecognized {
                typ: "BrtBeginDVals14 count",
                val: "declared",
            });
        }
        Ok(())
    }

    pub(super) fn consume_conditional_formatting(
        &mut self,
        formatting: &mut Formatting,
        expected_count: u32,
        base: (u32, u32),
    ) -> Result<()> {
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;
            match typ {
                kind::BEGIN_CF_RULE => {
                    let mut rule = Rule::parse_with_tolerance(
                        &self.buf,
                        base,
                        self.formula_context,
                        self.raw_limits,
                        &mut Tolerance::recording(&mut self.tolerance),
                    )?;
                    if formatting
                        .rules
                        .iter()
                        .chain(self.conditional_formattings.iter().flat_map(|cf| &cf.rules))
                        .any(|existing| existing.priority == rule.priority)
                    {
                        return Err(Error::Unrecognized {
                            typ: "BrtBeginCFRule priority",
                            val: "duplicate",
                        });
                    }
                    self.consume_conditional_rule(&mut rule, base)?;
                    formatting.rules.push(rule);
                },
                kind::END_COND_FORMATTING => {
                    if !self.buf.is_empty() {
                        return Err(Error::InvalidLength {
                            expected: 0,
                            found: self.buf.len(),
                        });
                    }
                    break;
                },
                _ => {
                    return Err(Error::Unrecognized {
                        typ: "BrtBeginConditionalFormatting collection",
                        val: "unexpected record",
                    });
                },
            }
        }
        if formatting.rules.len() != expected_count as usize {
            return Err(Error::Unrecognized {
                typ: "BrtBeginConditionalFormatting count",
                val: "declared",
            });
        }
        Ok(())
    }

    pub(super) fn consume_extension_conditional_formatting(
        &mut self,
        formatting: &mut Formatting,
        expected_count: u32,
        base: (u32, u32),
    ) -> Result<()> {
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;
            match typ {
                kind::BEGIN_CF_RULE14 => {
                    let mut rule = Rule::parse_extension14_with_tolerance(
                        &self.buf,
                        base,
                        self.formula_context,
                        self.raw_limits,
                        &mut Tolerance::recording(&mut self.tolerance),
                    )?;
                    let signed_priority = rule
                        .extension14
                        .as_ref()
                        .expect("extension parser supplies metadata")
                        .priority;
                    if signed_priority > 0
                        && formatting
                            .rules
                            .iter()
                            .chain(self.conditional_formattings.iter().flat_map(|cf| &cf.rules))
                            .any(|existing| existing.priority == rule.priority)
                    {
                        return Err(Error::Unrecognized {
                            typ: "BrtBeginCFRule14 priority",
                            val: "duplicate",
                        });
                    }
                    self.consume_extension_conditional_rule(&mut rule, base)?;
                    formatting.rules.push(rule);
                },
                kind::END_COND_FORMATTING14 => {
                    if !self.buf.is_empty() {
                        return Err(Error::InvalidLength {
                            expected: 0,
                            found: self.buf.len(),
                        });
                    }
                    break;
                },
                _ => {
                    return Err(Error::Unrecognized {
                        typ: "BrtBeginConditionalFormatting14 collection",
                        val: "unexpected record",
                    });
                },
            }
        }
        if formatting.rules.len() != expected_count as usize {
            return Err(Error::Unrecognized {
                typ: "BrtBeginConditionalFormatting14 count",
                val: "declared",
            });
        }
        Ok(())
    }

    pub(super) fn consume_extension_conditional_rule(
        &mut self,
        rule: &mut Rule,
        base: (u32, u32),
    ) -> Result<()> {
        let mut inline_style = false;
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;
            match typ {
                kind::BEGIN_DXFS if !inline_style && rule.dxf_id.is_some() => {
                    self.read_inline_style()?;
                    inline_style = true;
                },
                kind::BEGIN_COLOR_SCALE14 => {
                    if rule.color_scale14.is_some() || !self.buf.is_empty() {
                        return Err(Error::Unrecognized {
                            typ: "BrtBeginColorScale14",
                            val: "duplicate record or nonempty payload",
                        });
                    }
                    rule.color_scale14 = Some(self.consume_color_scale14(base)?);
                },
                kind::BEGIN_DATABAR14 => {
                    if rule.data_bar14.is_some() {
                        return Err(Error::Unrecognized {
                            typ: "BrtBeginDatabar14",
                            val: "duplicate record",
                        });
                    }
                    let begin = self.buf.clone();
                    let priority = rule
                        .extension14
                        .as_ref()
                        .expect("extension parser supplies metadata")
                        .priority;
                    rule.data_bar14 = Some(self.consume_data_bar14(&begin, base, priority)?);
                },
                kind::BEGIN_ICON_SET14 => {
                    if rule.icon_set14.is_some() {
                        return Err(Error::Unrecognized {
                            typ: "BrtBeginIconSet14",
                            val: "duplicate record",
                        });
                    }
                    let begin = self.buf.clone();
                    rule.icon_set14 = Some(self.consume_icon_set14(&begin, base)?);
                },
                kind::END_CF_RULE14 => {
                    if !self.buf.is_empty() {
                        return Err(Error::InvalidLength {
                            expected: 0,
                            found: self.buf.len(),
                        });
                    }
                    break;
                },
                _ => {
                    return Err(Error::Unrecognized {
                        typ: "BrtBeginCFRule14 collection",
                        val: "unexpected record",
                    });
                },
            }
        }
        let valid_visual = match rule.rule_type {
            RuleType::ColorScale => {
                rule.color_scale14.is_some()
                    && rule.data_bar14.is_none()
                    && rule.icon_set14.is_none()
            },
            RuleType::DataBar => {
                rule.color_scale14.is_none()
                    && rule.data_bar14.is_some()
                    && rule.icon_set14.is_none()
            },
            RuleType::IconSet => {
                rule.color_scale14.is_none()
                    && rule.data_bar14.is_none()
                    && rule.icon_set14.is_some()
            },
            _ => {
                rule.color_scale14.is_none()
                    && rule.data_bar14.is_none()
                    && rule.icon_set14.is_none()
            },
        };
        if !valid_visual {
            return Err(Error::Unrecognized {
                typ: "BrtBeginCFRule14 collection",
                val: "visualization records do not match rule type",
            });
        }
        Ok(())
    }

    pub(super) fn consume_conditional_rule(
        &mut self,
        rule: &mut Rule,
        base: (u32, u32),
    ) -> Result<()> {
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;
            match typ {
                kind::FRT_BEGIN => self.consume_conditional_rule_future(rule)?,
                kind::BEGIN_COLOR_SCALE => {
                    if rule.color_scale.is_some() || !self.buf.is_empty() {
                        return Err(Error::Unrecognized {
                            typ: "BrtBeginColorScale",
                            val: "duplicate record or nonempty payload",
                        });
                    }
                    rule.color_scale = Some(self.consume_color_scale(base, rule.priority)?);
                },
                kind::BEGIN_DATABAR => {
                    if rule.data_bar.is_some() {
                        return Err(Error::Unrecognized {
                            typ: "BrtBeginDatabar",
                            val: "duplicate record",
                        });
                    }
                    let begin = self.buf.clone();
                    rule.data_bar = Some(self.consume_data_bar(&begin, base, rule.priority)?);
                },
                kind::BEGIN_ICON_SET => {
                    if rule.icon_set.is_some() {
                        return Err(Error::Unrecognized {
                            typ: "BrtBeginIconSet",
                            val: "duplicate record",
                        });
                    }
                    let begin = self.buf.clone();
                    rule.icon_set = Some(self.consume_icon_set(&begin, base, rule.priority)?);
                },
                kind::CF_RULE_EXT => {
                    if rule.classic_extension_guid.is_some() {
                        return Err(Error::Unrecognized {
                            typ: "BrtCFRuleExt",
                            val: "duplicate record",
                        });
                    }
                    rule.classic_extension_guid =
                        Some(parse_rule_extension_guid(&self.buf, self.raw_limits)?);
                },
                kind::END_CF_RULE => {
                    if !self.buf.is_empty() {
                        return Err(Error::InvalidLength {
                            expected: 0,
                            found: self.buf.len(),
                        });
                    }
                    break;
                },
                _ => {
                    return Err(Error::Unrecognized {
                        typ: "BrtBeginCFRule collection",
                        val: "unexpected record",
                    });
                },
            }
        }
        let valid_visual = match rule.rule_type {
            RuleType::ColorScale => {
                rule.color_scale.is_some() && rule.data_bar.is_none() && rule.icon_set.is_none()
            },
            RuleType::DataBar => {
                rule.color_scale.is_none() && rule.data_bar.is_some() && rule.icon_set.is_none()
            },
            RuleType::IconSet => {
                rule.color_scale.is_none() && rule.data_bar.is_none() && rule.icon_set.is_some()
            },
            _ => rule.color_scale.is_none() && rule.data_bar.is_none() && rule.icon_set.is_none(),
        };
        if !valid_visual {
            return Err(Error::Unrecognized {
                typ: "BrtBeginCFRule collection",
                val: "visualization records do not match rule type",
            });
        }
        Ok(())
    }

    fn consume_conditional_rule_future(&mut self, rule: &mut Rule) -> Result<()> {
        if self.buf.len() != 4 {
            return Err(Error::InvalidLength {
                expected: 4,
                found: self.buf.len(),
            });
        }
        let mut ends = vec![kind::FRT_END];
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;
            match typ {
                kind::FRT_BEGIN | kind::AC_BEGIN => {
                    if ends.len() >= 64 {
                        return Err(Error::Unrecognized {
                            typ: "conditional-rule future block",
                            val: "nesting exceeds 64",
                        });
                    }
                    if typ == kind::FRT_BEGIN && self.buf.len() != 4 {
                        return Err(Error::InvalidLength {
                            expected: 4,
                            found: self.buf.len(),
                        });
                    }
                    ends.push(if typ == kind::FRT_BEGIN {
                        kind::FRT_END
                    } else {
                        kind::AC_END
                    });
                },
                kind::FRT_END | kind::AC_END => {
                    if ends.pop() != Some(typ) || !self.buf.is_empty() {
                        return Err(Error::Unrecognized {
                            typ: "conditional-rule future block",
                            val: "mismatched or nonempty end",
                        });
                    }
                    if ends.is_empty() {
                        return Ok(());
                    }
                },
                kind::CF_RULE_EXT if ends.len() == 1 => {
                    if rule.classic_extension_guid.is_some() {
                        return Err(Error::Unrecognized {
                            typ: "BrtCFRuleExt",
                            val: "duplicate record",
                        });
                    }
                    rule.classic_extension_guid =
                        Some(parse_rule_extension_guid(&self.buf, self.raw_limits)?);
                },
                kind::END_CF_RULE
                | kind::BEGIN_CF_RULE
                | kind::BEGIN_COND_FORMATTING
                | kind::END_COND_FORMATTING
                | kind::END_SHEET => {
                    return Err(Error::Unrecognized {
                        typ: "conditional-rule future block",
                        val: "unterminated before outer record",
                    });
                },
                _ => {},
            }
        }
    }

    fn threshold(&mut self, base: (u32, u32), priority: u32) -> Result<Value> {
        Ok(Value::parse_with_tolerance(
            &self.buf,
            base,
            self.formula_context,
            self.raw_limits,
            priority,
            &mut Tolerance::recording(&mut self.tolerance),
        )?)
    }

    pub(super) fn consume_color_scale(&mut self, base: (u32, u32), priority: u32) -> Result<Scale> {
        let mut cfvos = Vec::new();
        let mut colors = Vec::new();
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;
            match typ {
                kind::CFVO if colors.is_empty() => cfvos.push(self.threshold(base, priority)?),
                kind::COLOR => colors.push(Color::parse(&self.buf, self.raw_limits)?),
                kind::END_COLOR_SCALE if self.buf.is_empty() => break,
                _ => {
                    return Err(Error::Unrecognized {
                        typ: "BrtBeginColorScale collection",
                        val: "unexpected record",
                    });
                },
            }
        }
        if !(cfvos.len() == 2 || cfvos.len() == 3) || colors.len() != cfvos.len() {
            return Err(Error::Unrecognized {
                typ: "BrtBeginColorScale collection",
                val: "thresholds and colors",
            });
        }
        if cfvos.first().is_some_and(|cfvo| cfvo.cfvo_type == 3)
            || cfvos.last().is_some_and(|cfvo| cfvo.cfvo_type == 2)
            || (cfvos.len() == 3 && matches!(cfvos[1].cfvo_type, 2 | 3))
        {
            return Err(Error::Unrecognized {
                typ: "BrtBeginColorScale collection",
                val: "invalid min/mid/max threshold type",
            });
        }
        let has_middle = colors.len() == 3;
        let mut cfvos = cfvos.into_iter();
        let min_cfvo = cfvos.next().ok_or(Error::Unrecognized {
            typ: "BrtBeginColorScale collection",
            val: "missing minimum threshold",
        })?;
        let middle_cfvo = if has_middle { cfvos.next() } else { None };
        let max_cfvo = cfvos.next().ok_or(Error::Unrecognized {
            typ: "BrtBeginColorScale collection",
            val: "missing maximum threshold",
        })?;
        let mut colors = colors.into_iter();
        let min_color_record = colors.next().ok_or(Error::Unrecognized {
            typ: "BrtBeginColorScale collection",
            val: "missing minimum color",
        })?;
        let mid_color_record = if has_middle { colors.next() } else { None };
        let max_color_record = colors.next().ok_or(Error::Unrecognized {
            typ: "BrtBeginColorScale collection",
            val: "missing maximum color",
        })?;
        Ok(Scale {
            min_cfvo,
            mid_cfvo: middle_cfvo,
            max_cfvo,
            min_color: min_color_record.argb.unwrap_or(0),
            mid_color: mid_color_record.and_then(|color| color.argb),
            max_color: max_color_record.argb.unwrap_or(0),
            min_color_record,
            mid_color_record,
            max_color_record,
        })
    }

    pub(super) fn consume_color_scale14(&mut self, base: (u32, u32)) -> Result<Scale> {
        let mut cfvos = Vec::new();
        let mut colors = Vec::new();
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;
            match typ {
                kind::CFVO14 if colors.is_empty() => {
                    cfvos.push(Value::parse_extension14_with_context(
                        &self.buf,
                        base,
                        self.formula_context,
                        self.raw_limits,
                    )?)
                },
                kind::COLOR14 => colors.push(Color::parse_extension14(&self.buf, self.raw_limits)?),
                kind::END_COLOR_SCALE14 if self.buf.is_empty() => break,
                _ => {
                    return Err(Error::Unrecognized {
                        typ: "BrtBeginColorScale14 collection",
                        val: "unexpected record",
                    });
                },
            }
        }
        super::semantic::build_color_scale(cfvos, colors, "BrtBeginColorScale14 collection", true)
    }

    pub(super) fn consume_data_bar(
        &mut self,
        begin: &[u8],
        base: (u32, u32),
        priority: u32,
    ) -> Result<Bar> {
        if begin.len() != 3 || begin[0] > begin[1] || begin[1] > 100 || begin[2] > 1 {
            return Err(Error::Unrecognized {
                typ: "BrtBeginDatabar",
                val: "invalid width or show-value field",
            });
        }
        let mut cfvos = Vec::new();
        let mut color = None;
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;
            match typ {
                kind::CFVO if color.is_none() => cfvos.push(self.threshold(base, priority)?),
                kind::COLOR if color.is_none() => {
                    color = Some(Color::parse(&self.buf, self.raw_limits)?)
                },
                kind::END_DATABAR if self.buf.is_empty() => break,
                _ => {
                    return Err(Error::Unrecognized {
                        typ: "BrtBeginDatabar collection",
                        val: "unexpected record",
                    });
                },
            }
        }
        if cfvos.len() != 2 || color.is_none() {
            return Err(Error::Unrecognized {
                typ: "BrtBeginDatabar collection",
                val: "thresholds",
            });
        }
        if cfvos[0].cfvo_type == 3 || cfvos[1].cfvo_type == 2 {
            return Err(Error::Unrecognized {
                typ: "BrtBeginDatabar collection",
                val: "invalid minimum/maximum threshold type",
            });
        }
        let [min_cfvo, max_cfvo]: [Value; 2] =
            cfvos.try_into().map_err(|_| Error::Unrecognized {
                typ: "BrtBeginDatabar collection",
                val: "invalid threshold count",
            })?;
        let color_record = color.ok_or(Error::Unrecognized {
            typ: "BrtBeginDatabar collection",
            val: "missing color",
        })?;
        Ok(Bar {
            min_cfvo,
            max_cfvo,
            color: color_record.argb.unwrap_or(0),
            show_value: begin[2] != 0,
            min_length: begin[0],
            max_length: begin[1],
            color_record,
        })
    }

    pub(super) fn consume_data_bar14(
        &mut self,
        begin: &[u8],
        base: (u32, u32),
        priority: i32,
    ) -> Result<Bar14> {
        let header = Bar14::parse_header(begin, self.raw_limits)?;
        let mut cfvos = Vec::new();
        let mut colors = Vec::new();
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;
            match typ {
                kind::CFVO14 if colors.is_empty() => {
                    cfvos.push(Value::parse_extension14_with_context(
                        &self.buf,
                        base,
                        self.formula_context,
                        self.raw_limits,
                    )?)
                },
                kind::COLOR14 => colors.push(Color::parse_extension14(&self.buf, self.raw_limits)?),
                kind::END_DATABAR14 if self.buf.is_empty() => break,
                _ => {
                    return Err(Error::Unrecognized {
                        typ: "BrtBeginDatabar14 collection",
                        val: "unexpected record",
                    });
                },
            }
        }
        if cfvos.len() != 2
            || matches!(cfvos[0].cfvo_type, 3 | 9)
            || matches!(cfvos[1].cfvo_type, 2 | 8)
        {
            return Err(Error::Unrecognized {
                typ: "BrtBeginDatabar14 collection",
                val: "invalid minimum/maximum thresholds",
            });
        }
        let expected_colors = usize::from(priority != -1)
            + usize::from(header.border)
            + usize::from(header.custom_negative_fill)
            + usize::from(header.custom_negative_border && header.border)
            + usize::from(header.axis_position != AxisPosition14::None);
        if colors.len() != expected_colors {
            return Err(Error::Unrecognized {
                typ: "BrtBeginDatabar14 collection",
                val: "expected colors",
            });
        }
        let [min_cfvo, max_cfvo]: [Value; 2] = cfvos.try_into().expect("validated two thresholds");
        let mut colors = colors.into_iter();
        let positive_color = (priority != -1).then(|| colors.next()).flatten();
        let border_color = header.border.then(|| colors.next()).flatten();
        let negative_color = header.custom_negative_fill.then(|| colors.next()).flatten();
        let negative_border_color = (header.custom_negative_border && header.border)
            .then(|| colors.next())
            .flatten();
        let axis_color = (header.axis_position != AxisPosition14::None)
            .then(|| colors.next())
            .flatten();
        Ok(Bar14 {
            min_cfvo,
            max_cfvo,
            positive_color,
            border_color,
            negative_color,
            negative_border_color,
            axis_color,
            min_length: header.min_length,
            max_length: header.max_length,
            show_value: header.show_value,
            direction: header.direction,
            axis_position: header.axis_position,
            border: header.border,
            gradient: header.gradient,
            custom_negative_fill: header.custom_negative_fill,
            custom_negative_border: header.custom_negative_border,
            unused_flags: header.unused_flags,
        })
    }

    pub(super) fn consume_icon_set(
        &mut self,
        begin: &[u8],
        base: (u32, u32),
        priority: u32,
    ) -> Result<IconSet> {
        if begin.len() != 6 {
            return Err(Error::InvalidLength {
                expected: 6,
                found: begin.len(),
            });
        }
        let icon_set = binary::read_u32_le_at(begin, 0)?;
        let flags = binary::read_u16_le_at(begin, 4)?;
        if icon_set > 16 || flags & !0x7e != 0 {
            return Err(Error::Unrecognized {
                typ: "BrtBeginIconSet",
                val: "set, flags",
            });
        }
        let expected = if icon_set <= 7 {
            3
        } else if icon_set <= 12 {
            4
        } else {
            5
        };
        let mut cfvos = Vec::new();
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;
            match typ {
                kind::CFVO => cfvos.push(self.threshold(base, priority)?),
                kind::END_ICON_SET if self.buf.is_empty() => break,
                _ => {
                    return Err(Error::Unrecognized {
                        typ: "BrtBeginIconSet collection",
                        val: "unexpected record",
                    });
                },
            }
        }
        if cfvos.len() != expected {
            return Err(Error::Unrecognized {
                typ: "BrtBeginIconSet collection",
                val: "expected thresholds",
            });
        }
        if cfvos
            .iter()
            .any(|cfvo| matches!(cfvo.cfvo_type, 2 | 3 | 8 | 9) || !cfvo.save_greater_than_or_equal)
        {
            return Err(Error::Unrecognized {
                typ: "BrtBeginIconSet collection",
                val: "invalid threshold type or fSaveGTE flag",
            });
        }
        Ok(IconSet {
            icon_set_type: icon_set as u8,
            cfvos,
            show_value: flags & 0x02 == 0,
            reverse: flags & 0x04 != 0,
        })
    }

    pub(super) fn consume_icon_set14(
        &mut self,
        begin: &[u8],
        base: (u32, u32),
    ) -> Result<IconSet14> {
        let header = IconSet14::parse_header(begin, self.raw_limits)?;
        let expected = icon_count14(header.icon_set_type);
        let mut cfvos = Vec::new();
        let mut icons = Vec::new();
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;
            match typ {
                kind::CFVO14 if icons.is_empty() => {
                    cfvos.push(Value::parse_extension14_with_context(
                        &self.buf,
                        base,
                        self.formula_context,
                        self.raw_limits,
                    )?)
                },
                kind::CF_ICON => icons.push(Icon::parse(&self.buf, self.raw_limits)?),
                kind::END_ICON_SET14 if self.buf.is_empty() => break,
                _ => {
                    return Err(Error::Unrecognized {
                        typ: "BrtBeginIconSet14 collection",
                        val: "unexpected record",
                    });
                },
            }
        }
        if cfvos.len() != expected
            || cfvos.iter().any(|cfvo| {
                matches!(cfvo.cfvo_type, 2 | 3 | 8 | 9) || !cfvo.save_greater_than_or_equal
            })
        {
            return Err(Error::Unrecognized {
                typ: "BrtBeginIconSet14 collection",
                val: "invalid set of thresholds",
            });
        }
        if (header.custom && icons.len() != expected) || (!header.custom && !icons.is_empty()) {
            return Err(Error::Unrecognized {
                typ: "BrtBeginIconSet14 collection",
                val: "invalid set of custom icons",
            });
        }
        Ok(IconSet14 {
            icon_set_type: header.icon_set_type,
            cfvos,
            custom_icons: header.custom.then_some(icons),
            show_value: header.show_value,
            reverse: header.reverse,
            unused_flags: header.unused_flags,
        })
    }

    pub(super) fn parse_auto_filter(data: &[u8]) -> Result<AutoFilter> {
        if data.len() != 16 {
            return Err(Error::InvalidLength {
                expected: 16,
                found: data.len(),
            });
        }
        let first_row = binary::read_u32_le_at(data, 0)?;
        let last_row = binary::read_u32_le_at(data, 4)?;
        let first_column = binary::read_u32_le_at(data, 8)?;
        let last_column = binary::read_u32_le_at(data, 12)?;
        if first_row > last_row
            || last_row >= 0x10_0000
            || first_column > last_column
            || last_column >= 0x4000
        {
            return Err(Error::Unrecognized {
                typ: "BrtBeginAFilter rfx",
                val: "rows, columns",
            });
        }
        Ok(AutoFilter {
            first_row,
            last_row,
            first_column,
            last_column,
        })
    }

    pub(super) fn consume_auto_filter_records(&mut self) -> Result<()> {
        loop {
            self.buf.clear();
            let typ = self.iter.read_type()?;
            let _ = self.iter.fill_buffer(&mut self.buf)?;
            if typ == kind::END_A_FILTER {
                if !self.buf.is_empty() {
                    return Err(Error::InvalidLength {
                        expected: 0,
                        found: self.buf.len(),
                    });
                }
                return Ok(());
            }
            if typ == kind::BEGIN_A_FILTER {
                return Err(Error::Unrecognized {
                    typ: "BrtBeginAFilter",
                    val: "nested AutoFilter",
                });
            }
        }
    }

    pub(crate) fn parse_sheet_protection(data: &[u8]) -> Result<SheetProtection> {
        if data.len() != 66 {
            return Err(Error::InvalidLength {
                expected: 66,
                found: data.len(),
            });
        }
        let password = binary::read_u16_le_at(data, 0)?;
        let mut flags = [false; 16];
        for (index, flag) in flags.iter_mut().enumerate() {
            let value = binary::read_u32_le_at(data, 2 + index * 4)?;
            if value > 1 {
                return Err(Error::Unrecognized {
                    typ: "BrtSheetProtection Boolean",
                    val: "field",
                });
            }
            *flag = value != 0;
        }
        Ok(SheetProtection {
            password_hash: (password != 0).then_some(password),
            locked: flags[0],
            allow_edit_objects: flags[1],
            allow_edit_scenarios: flags[2],
            allow_format_cells: flags[3],
            allow_format_columns: flags[4],
            allow_format_rows: flags[5],
            allow_insert_columns: flags[6],
            allow_insert_rows: flags[7],
            allow_insert_hyperlinks: flags[8],
            allow_delete_columns: flags[9],
            allow_delete_rows: flags[10],
            allow_select_locked_cells: flags[11],
            allow_sort: flags[12],
            allow_auto_filter: flags[13],
            allow_pivot_tables: flags[14],
            allow_select_unlocked_cells: flags[15],
        })
    }

    pub(crate) fn sheet_protection_flags(protection: &SheetProtection) -> [bool; 16] {
        [
            protection.locked,
            protection.allow_edit_objects,
            protection.allow_edit_scenarios,
            protection.allow_format_cells,
            protection.allow_format_columns,
            protection.allow_format_rows,
            protection.allow_insert_columns,
            protection.allow_insert_rows,
            protection.allow_insert_hyperlinks,
            protection.allow_delete_columns,
            protection.allow_delete_rows,
            protection.allow_select_locked_cells,
            protection.allow_sort,
            protection.allow_auto_filter,
            protection.allow_pivot_tables,
            protection.allow_select_unlocked_cells,
        ]
    }

    pub(crate) fn parse_strong_sheet_protection(
        data: &[u8],
    ) -> Result<(StrongProtection, [bool; 16])> {
        if data.len() < 83 {
            return Err(Error::InvalidLength {
                expected: 83,
                found: data.len(),
            });
        }
        let spin_count = binary::read_u32_le_at(data, 0)?;
        if spin_count > 10_000_000 {
            return Err(Error::Unrecognized {
                typ: "BrtSheetProtectionIso dwSpinCount",
                val: "unexpected value",
            });
        }
        let mut flags = [false; 16];
        for (index, flag) in flags.iter_mut().enumerate() {
            let value = binary::read_u32_le_at(data, 4 + index * 4)?;
            if value > 1 {
                return Err(Error::Unrecognized {
                    typ: "BrtSheetProtectionIso Boolean",
                    val: "field",
                });
            }
            *flag = value != 0;
        }
        let mut offset = 68;
        let hash = Self::read_length_prefixed_bytes(data, &mut offset, "rgbHash")?;
        if hash.is_empty() {
            return Err(Error::Unrecognized {
                typ: "BrtSheetProtectionIso rgbHash",
                val: "empty",
            });
        }
        let salt = Self::read_length_prefixed_bytes(data, &mut offset, "rgbSalt")?;
        let algorithm = Self::read_nullable_wide_string(data, &mut offset)?
            .filter(|value| !value.is_empty())
            .ok_or(Error::Unrecognized {
                typ: "BrtSheetProtectionIso szAlgName",
                val: "null or empty",
            })?;
        if offset != data.len() {
            return Err(Error::Unrecognized {
                typ: "BrtSheetProtectionIso",
                val: "trailing bytes",
            });
        }
        Ok((
            StrongProtection {
                spin_count,
                hash,
                salt,
                algorithm,
            },
            flags,
        ))
    }

    pub(super) fn read_length_prefixed_bytes(
        data: &[u8],
        offset: &mut usize,
        _field: &str,
    ) -> Result<Vec<u8>> {
        let data_offset = offset
            .checked_add(4)
            .ok_or(Error::Encoding("BrtSheetProtectionIso offset overflow"))?;
        if data_offset > data.len() {
            return Err(Error::InvalidLength {
                expected: data_offset,
                found: data.len(),
            });
        }
        let count = binary::read_u32_le_at(data, *offset)? as usize;
        let end = data_offset
            .checked_add(count)
            .ok_or(Error::Encoding("BrtSheetProtectionIso size overflow"))?;
        if end > data.len() {
            return Err(Error::InvalidLength {
                expected: end,
                found: data.len(),
            });
        }
        *offset = end;
        Ok(data[data_offset..end].to_vec())
    }

    pub(super) fn read_nullable_wide_string(
        data: &[u8],
        offset: &mut usize,
    ) -> Result<Option<String>> {
        let text_offset = offset
            .checked_add(4)
            .ok_or(Error::Encoding("ISO algorithm offset overflow"))?;
        if text_offset > data.len() {
            return Err(Error::InvalidLength {
                expected: text_offset,
                found: data.len(),
            });
        }
        let count = binary::read_u32_le_at(data, *offset)?;
        if count == u32::MAX {
            *offset = text_offset;
            return Ok(None);
        }
        let byte_count = (count as usize)
            .checked_mul(2)
            .ok_or(Error::Encoding("ISO algorithm size overflow"))?;
        let end = text_offset
            .checked_add(byte_count)
            .ok_or(Error::Encoding("ISO algorithm end overflow"))?;
        if end > data.len() {
            return Err(Error::InvalidLength {
                expected: end,
                found: data.len(),
            });
        }
        let units = data[text_offset..end]
            .as_chunks::<2>()
            .0
            .iter()
            .map(|chunk| u16::from_le_bytes([chunk[0], chunk[1]]))
            .collect::<Vec<_>>();
        let value = String::from_utf16(&units)
            .map_err(|_error| Error::Encoding("invalid ISO algorithm"))?;
        *offset = end;
        Ok(Some(value))
    }
}

/// Check the row and every declared span. Scalar reads need the row index
/// but can discard the spans once checked.
pub(crate) fn parse_row_info(
    data: &[u8],
    cell_xf_count: usize,
    previous_row: Option<u32>,
    mut tolerance: Tolerance<'_>,
    retain_spans: bool,
) -> Result<RowInfo> {
    if data.len() < 17 {
        return Err(Error::InvalidLength {
            expected: 17,
            found: data.len(),
        });
    }
    let row = binary::read_u32_le_at(data, 0)?;
    let raw_style_id = binary::read_u32_le_at(data, 4)?;
    let height_twips = binary::read_u16_le_at(data, 8)?;
    let mut flags1 = data[10];
    let mut flags2 = data[11];
    let mut phonetic_flags = data[12];
    let span_count = binary::read_u32_le_at(data, 13)? as usize;
    if span_count > 16 {
        return Err(Error::Unrecognized {
            typ: "BrtRowHdr ccolspan",
            val: "unexpected value",
        });
    }
    let expected = span_count
        .checked_mul(8)
        .and_then(|size| size.checked_add(17))
        .ok_or(Error::Encoding("BrtRowHdr size overflow"))?;
    if data.len() != expected {
        return Err(Error::InvalidLength {
            expected,
            found: data.len(),
        });
    }
    if row >= 0x10_0000 || previous_row.is_some_and(|previous| row <= previous) {
        return Err(Error::Unrecognized {
            typ: "BrtRowHdr rw",
            val: "unexpected value",
        });
    }
    if height_twips > 0x2000 {
        return Err(Error::Unrecognized {
            typ: "BrtRowHdr miyRw",
            val: "unexpected value",
        });
    }
    // MS-XLSB 2.4.726: reserved1, fReserved, and unused2 MUST be ignored.
    let reserved = [flags1 & 0xFC, flags2 & 0x80, phonetic_flags & 0xFE];
    if reserved != [0; 3] {
        tolerance.tolerate(
            ReservedFieldDefect::RowHeaderFlags,
            kind::ROW_HDR,
            row,
            u32::from_le_bytes([reserved[0], reserved[1], reserved[2], 0]),
            || Error::Unrecognized {
                typ: "BrtRowHdr flags",
                val: "0x/0x/0x",
            },
        )?;
        flags1 &= 0x03;
        flags2 &= 0x7F;
        phonetic_flags &= 0x01;
    }
    let style_applied = flags2 & 0x40 != 0;
    if style_applied && raw_style_id as usize >= cell_xf_count {
        return Err(Error::Unrecognized {
            typ: "BrtRowHdr ixfe",
            val: "(cell XF count )",
        });
    }

    let mut column_spans = Vec::new();
    if retain_spans {
        column_spans.reserve_exact(span_count);
    }
    let mut previous_segment = None;
    for span in data[17..].as_chunks::<8>().0.iter() {
        let first = binary::read_u32_le_at(span, 0)?;
        let last = binary::read_u32_le_at(span, 4)?;
        let segment = first / 1024;
        if first > last
            || last >= 0x4000
            || last / 1024 != segment
            || previous_segment.is_some_and(|previous| segment <= previous)
        {
            return Err(Error::Unrecognized {
                typ: "BrtRowHdr BrtColSpan",
                val: "..=",
            });
        }
        previous_segment = Some(segment);
        if retain_spans {
            column_spans.push((first, last));
        }
    }

    Ok(RowInfo {
        row,
        style_id: style_applied.then_some(raw_style_id),
        height: (flags2 & 0x20 != 0).then_some(f64::from(height_twips) / 20.0),
        extra_ascender: flags1 & 1 != 0,
        extra_descender: flags1 & 2 != 0,
        outline_level: flags2 & 7,
        collapsed: flags2 & 0x08 != 0,
        hidden: flags2 & 0x10 != 0,
        show_phonetic: phonetic_flags & 1 != 0,
        column_spans,
    })
}

#[inline(always)]
pub(super) fn decode_cell_header_with(
    data: &[u8],
    cell_xf_count: usize,
    record_type: Kind,
    row: u32,
    mut tolerance: Tolerance<'_>,
) -> Result<CellHeader> {
    if data.len() < 8 {
        return Err(Error::InvalidLength {
            expected: 8,
            found: data.len(),
        });
    }
    let flags = data[7];
    // MS-XLSB 2.5.10 Cell: the 7 reserved bits MUST be 0 and MUST be ignored.
    if flags & 0xFE != 0 {
        tolerance.tolerate(
            ReservedFieldDefect::CellFlags,
            record_type,
            row,
            u32::from(flags & 0xFE),
            || Error::Unrecognized {
                typ: "Cell flags",
                val: "0x",
            },
        )?;
    }
    let col = binary::read_u32_le_at(data, 0)?;
    let style_id = u32::from(data[4]) | (u32::from(data[5]) << 8) | (u32::from(data[6]) << 16);
    if style_id as usize >= cell_xf_count {
        return Err(Error::Unrecognized {
            typ: "Cell iStyleRef",
            val: "(cell XF count )",
        });
    }
    Ok(CellHeader {
        col,
        style_id,
        show_phonetic: flags & 1 != 0,
    })
}

pub(crate) fn parse_dimensions(buf: &[u8]) -> Result<Dimensions> {
    if buf.len() != 16 {
        return Err(Error::InvalidLength {
            expected: 16,
            found: buf.len(),
        });
    }
    Ok(Dimensions {
        start: (
            binary::read_u32_le_at(buf, 0)?,
            binary::read_u32_le_at(buf, 8)?,
        ),
        end: (
            binary::read_u32_le_at(buf, 4)?,
            binary::read_u32_le_at(buf, 12)?,
        ),
    })
}
