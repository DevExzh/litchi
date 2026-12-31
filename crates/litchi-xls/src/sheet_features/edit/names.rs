//! User-defined Lbl records. PtgName refers to their ordinal, so a new name
//! follows every existing name and all optional records owned by the last one.

use super::{Edit, Error, Globals, RefusalKind, Result, refused, stream};
use crate::NameScope;
use crate::defined_names::{
    NAME_CMT_RECORD_TYPE, NAME_FN_GRP12_RECORD_TYPE, NAME_PUBLISH_RECORD_TYPE,
};
use crate::formula_expr::{self, EncodeContext, NameToken, Root};
use litchi_sheet::formula::{Expr, Function, NameRef, SheetScope};
use std::collections::{BTreeMap, BTreeSet};

mod locations;
pub(crate) use locations::sheet_links;

fn field_refusal(key: &'static str, message: &'static str) -> Error {
    Error::Refused(litchi_core::edit::Refusal::new(
        RefusalKind::UnsupportedOperation,
        key,
        message,
    ))
}

fn invalid(message: &'static str) -> Error {
    refused(RefusalKind::InvalidValue, message)
}

/// Excel reserves grid addresses in both A1 and R1C1 notation. Its current
/// grid is wider than the BIFF8 grid that the formula encoder can write.
fn cell_name(name: &str) -> bool {
    if litchi_core::selector::CellRef::parse(name).is_some()
        || crate::writer::Ref::parse(name).is_ok()
    {
        return true;
    }
    let (row, column) = if let Some(rest) = name.strip_prefix(['R', 'r'])
        && let Some(parts) = rest.split_once(['C', 'c'])
    {
        parts
    } else if let Some(rest) = name.strip_prefix(['C', 'c'])
        && let Some((col, row)) = rest.split_once(['R', 'r'])
    {
        (row, col)
    } else {
        return false;
    };
    let component = |s: &str, limit| {
        s.is_empty()
            || (s.bytes().all(|b| b.is_ascii_digit())
                && s.parse::<u32>().is_ok_and(|i| (1..=limit).contains(&i)))
    };
    component(row, litchi_sheet::ROWS) && component(column, litchi_sheet::COLUMNS)
}

pub(super) fn name_bytes(name: &str) -> Result<(u8, Vec<u8>)> {
    let mut chars = name.chars();
    if !chars
        .next()
        .is_some_and(|c| c.is_alphabetic() || matches!(c, '_' | '\\'))
        || !chars.all(|c| c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '?' | '\u{061f}'))
        || name.eq_ignore_ascii_case("r")
        || name.eq_ignore_ascii_case("c")
        || name.eq_ignore_ascii_case("TRUE")
        || name.eq_ignore_ascii_case("FALSE")
        || cell_name(name)
    {
        return Err(invalid("invalid Excel defined name"));
    }
    let count = u8::try_from(name.encode_utf16().count())
        .map_err(|_| invalid("an Excel defined name exceeds 255 UTF-16 units"))?;
    let wide = name.chars().any(|c| u32::from(c) > 255);
    let mut bytes = vec![u8::from(wide)];
    for unit in name.encode_utf16() {
        if wide {
            bytes.extend(unit.to_le_bytes());
        } else {
            bytes.push(unit as u8);
        }
    }
    Ok((count, bytes))
}

fn name_end(payload: &[u8], count: usize, start: usize) -> Result<usize> {
    let flags = *payload
        .get(start)
        .ok_or_else(|| invalid("truncated defined name"))?;
    let end = start + 1 + count * (1 + usize::from(flags & 1));
    if flags > 1 || end > payload.len() {
        return Err(invalid("malformed defined name text"));
    }
    Ok(end)
}

/// The text of an `Lbl` record, if it can be read.
pub(crate) fn defined_name(payload: &[u8]) -> Option<String> {
    user_name(payload).ok()
}

fn user_name(payload: &[u8]) -> Result<String> {
    let count = *payload
        .get(3)
        .ok_or_else(|| invalid("truncated Lbl header"))?;
    let mut text = vec![count, 0];
    text.extend_from_slice(&payload[14..name_end(payload, usize::from(count), 14)?]);
    Ok(crate::utils::parse_string_record_lossy(&text)?)
}

struct NameLinks(BTreeMap<String, u16>);

impl EncodeContext for NameLinks {
    fn ixti(&mut self, scope: &SheetScope) -> Option<u16> {
        match scope {
            SheetScope::Sheet(sheet) => self.0.get(sheet).copied(),
            _ => None,
        }
    }
    fn name(&mut self, _: &NameRef) -> Option<NameToken> {
        None
    }
    fn function(&mut self, _: &Function) -> Option<NameToken> {
        None
    }
}

fn compile(stream: &mut Vec<u8>, scope: Option<usize>, expression: &str) -> Result<Vec<u8>> {
    let globals = Globals::parse(stream)?;
    let tabs: Vec<_> = globals
        .bounds
        .iter()
        .map(|b| super::read::sheet_name(b.record.payload(stream)))
        .collect();
    let local = scope.and_then(|i| tabs.get(i)).and_then(Option::as_deref);
    compile_in(expression, local, &mut |name| {
        let index = tabs
            .iter()
            .position(|t| {
                t.as_deref()
                    .is_some_and(|tab| crate::sheet_name::equivalent(tab, name))
            })
            .ok_or_else(|| invalid("the defined name refers to a missing worksheet"))?;
        globals.worksheet(index)?;
        Ok(Edit::internal_xti(stream, index)?.0)
    })
}

pub(super) fn can_be_unresolved(name: &str) -> bool {
    !name
        .get(..6)
        .is_some_and(|p| p.eq_ignore_ascii_case("_xlfn."))
        && name_bytes(name).is_ok()
}

impl crate::DefinedName {
    /// Whether the name and its formula can be added to a workbook with these sheets.
    #[must_use]
    pub fn can_recreate(&self, tabs: &[crate::SheetMetadata]) -> bool {
        let Some(text) = self.formula.as_deref() else {
            return self.scope == NameScope::Workbook
                && !self.is_macro()
                && matches!(self.kind, crate::DefinedNameKind::User)
                && self.formula_tokens.is_empty()
                && self.formula_extra.is_empty()
                && self.continuation_chunks.is_empty()
                && self.comment.is_none()
                && self.future_records == Default::default()
                && self.custom_menu.is_empty()
                && self.description.is_empty()
                && self.help_topic.is_empty()
                && self.status_bar.is_empty()
                && !self.calculated_expression
                && !self.published
                && !self.workbook_parameter
                && can_be_unresolved(&self.name);
        };
        let local = match self.scope {
            NameScope::Workbook => None,
            NameScope::Worksheet(i) => tabs.get(i).map(crate::SheetMetadata::name),
        };
        !self.is_macro()
            && matches!(self.kind, crate::DefinedNameKind::User)
            && name_bytes(&self.name).is_ok()
            && compile_in(text, local, &mut |name| {
                tabs.iter()
                    .position(|tab| crate::sheet_name::equivalent(tab.name(), name))
                    .and_then(|i| u16::try_from(i).ok())
                    .ok_or_else(|| invalid("the defined name refers to a missing worksheet"))
            })
            .is_ok()
    }
}

fn compile_in(
    expression: &str,
    local: Option<&str>,
    xti: &mut dyn FnMut(&str) -> Result<u16>,
) -> Result<Vec<u8>> {
    let text = expression.trim();
    if text.strip_prefix('=').unwrap_or(text).chars().count() > formula_expr::MAX_FORMULA_CHARS {
        return Err(invalid(
            "the defined-name formula exceeds the BIFF8 text limit",
        ));
    }
    let mut expr = litchi_sheet::formula::text::parse(text)
        .map_err(|err| crate::Error::InvalidFormula(err.to_string()))?;
    let mut needed = BTreeSet::new();
    let mut admission = Ok(());
    expr.walk_mut(&mut |node| match node {
        Expr::Reference(reference) => {
            if reference.scope == SheetScope::Local {
                if let Some(name) = local {
                    reference.scope = SheetScope::Sheet(name.to_owned());
                } else {
                    admission = Err(invalid(
                        "a workbook-scoped defined name requires a sheet-qualified cell reference",
                    ));
                }
            }
            if let SheetScope::Sheet(name) = &reference.scope {
                needed.insert(name.clone());
            }
        },
        Expr::Call(Function::Named(name), _)
            if matches!(name.as_str(), "CALL" | "REGISTER.ID" | "EXEC") =>
        {
            admission = Err(invalid(
                "the defined-name formula calls an unsupported function",
            ));
        },
        _ => {},
    });
    admission?;
    let mut links = NameLinks(BTreeMap::new());
    for name in needed {
        let index = xti(&name)?;
        links.0.insert(name, index);
    }
    let encoded = formula_expr::encode(&expr, Root::Name, &mut links)
        .map_err(|e| crate::Error::InvalidFormula(e.to_string()))?;
    if !encoded.extra.is_empty() {
        return Err(invalid(
            "the defined-name formula requires array constant data",
        ));
    }
    Ok(encoded.rgce)
}

pub(crate) fn companion(kind: u16) -> bool {
    matches!(
        kind,
        stream::CONTINUE
            | NAME_CMT_RECORD_TYPE
            | NAME_PUBLISH_RECORD_TYPE
            | NAME_FN_GRP12_RECORD_TYPE
    )
}

/// The part of WORKBOOKCONTENT following the tab catalog, metadata,
/// calculation settings and Country ([MS-XLS] 2.1.7.20.3). Lbl also
/// occurs earlier in WORKBOOKCONTENT, before PROTECTION.
fn name_region(globals: &Globals) -> &[stream::Raw] {
    let start = globals
        .records
        .iter()
        .rposition(|record| {
            matches!(
                record.kind,
                stream::BOUND_SHEET
                    | crate::environment::COUNTRY_RECORD_TYPE
                    | crate::mdx_metadata::MDT_INFO_RECORD_TYPE
                    ..=crate::mdx_metadata::MDB_RECORD_TYPE
                        | crate::calculation::MTR_SETTINGS_RECORD_TYPE
                        | crate::calculation::FORCE_FULL_CALCULATION_RECORD_TYPE
            )
        })
        .map_or(0, |i| i + 1);
    let records = &globals.records[start..];
    let continued = records
        .iter()
        .take_while(|r| r.kind == stream::CONTINUE_FRT12)
        .count();
    &records[continued..]
}

/// The position of the first supporting link, when creating the link table.
pub(super) fn first_link_position(globals: &Globals) -> Result<usize> {
    name_region(globals)
        .first()
        .map(|r| r.start)
        .ok_or_else(|| invalid("workbook globals have no EOF"))
}

/// Append after the complete supporting-link and defined-name families.
/// NameCmt, NameFnGrp12 and NamePublish identify their preceding Lbl.
pub(super) fn append_position(globals: &Globals) -> Result<usize> {
    let records = name_region(globals);
    let Some(last) = records.iter().rposition(|r| {
        matches!(
            r.kind,
            stream::LBL | stream::EXTERN_SHEET | stream::SUP_BOOK
        )
    }) else {
        return first_link_position(globals);
    };
    let owner = records[last];
    let end = records[last + 1..]
        .iter()
        .take_while(|r| match owner.kind {
            stream::LBL => companion(r.kind),
            stream::SUP_BOOK => matches!(
                r.kind,
                crate::external_link::EXTERN_NAME_RECORD_TYPE
                    | crate::external_link::XCT_RECORD_TYPE
                    | crate::external_link::CRN_RECORD_TYPE
                    | stream::CONTINUE
            ),
            _ => r.kind == stream::CONTINUE,
        })
        .last()
        .unwrap_or(&owner)
        .end;
    Ok(end)
}

// NameCmt stores both lengths before the two independently compressed strings.
fn comment_record(payload: &[u8], text: &str) -> Result<Vec<u8>> {
    if text.is_empty() {
        return Ok(Vec::new());
    }
    if text.encode_utf16().count() > 255 || text.contains('\0') {
        return Err(invalid("invalid defined-name comment"));
    }
    let mut data = vec![0; 14];
    data[..2].copy_from_slice(&NAME_CMT_RECORD_TYPE.to_le_bytes());
    data[12] = payload[3];
    crate::writer::biff::write_unicode_string_biff8(&mut data, text)?;
    let end = name_end(payload, usize::from(payload[3]), 14)?;
    data.splice(16..16, payload[14..end].iter().copied());
    Ok(stream::record(NAME_CMT_RECORD_TYPE, &data)?)
}

fn check_protection(globals: &Globals, stream: &[u8]) -> Result<()> {
    if globals.first(0x0012).is_some_and(|index| {
        globals.records[index]
            .payload(stream)
            .starts_with(&1u16.to_le_bytes())
    }) {
        return Err(refused(
            RefusalKind::Protected,
            "the workbook structure is protected",
        ));
    }
    Ok(())
}

impl Edit {
    /// Append a user-defined name. The scope is a zero-based workbook tab or
    /// `None` for the workbook. A definition can be a sheet-qualified range or
    /// an expression supported by the BIFF8 formula encoder.
    ///
    /// # Errors
    ///
    /// Returns a typed error for an invalid name, scope or formula, a duplicate
    /// in the same scope, a protected workbook, or an exhausted resource bound.
    pub fn add_defined_name(
        &mut self,
        name: &str,
        formula: &str,
        scope: Option<usize>,
    ) -> Result<()> {
        self.add_commented_name(name, formula, scope, None)
    }

    /// Rename or redefine an existing user name at its one-based `Lbl`
    /// record index, preserving its scope and all other name indices.
    ///
    /// # Errors
    ///
    /// Returns a typed error for a missing, built-in or macro name, an invalid
    /// replacement, a protected workbook, or an unsupported formula continuation.
    pub fn set_defined_name(
        &mut self,
        record_index: u32,
        name: Option<&str>,
        formula: Option<&str>,
    ) -> Result<()> {
        self.update_defined_name(record_index, name, formula, None, None)
    }

    /// Append a user-defined name and its optional comment.
    ///
    /// # Errors
    ///
    /// As for [`Self::add_defined_name`]. Comments hold at most 255 UTF-16 units.
    pub fn add_commented_name(
        &mut self,
        name: &str,
        formula: &str,
        scope: Option<usize>,
        comment: Option<&str>,
    ) -> Result<()> {
        self.change_name(
            None,
            Some(name),
            Some(formula),
            scope.map(NameScope::Worksheet),
            comment,
        )
    }

    /// Edit the definition, scope and comment of a user name. An empty comment clears it.
    ///
    /// # Errors
    ///
    /// As for [`Self::set_defined_name`]. The new scope must exist and the name must be unique there.
    pub fn update_defined_name(
        &mut self,
        record_index: u32,
        name: Option<&str>,
        formula: Option<&str>,
        scope: Option<NameScope>,
        comment: Option<&str>,
    ) -> Result<()> {
        self.change_name(Some(record_index), name, formula, scope, comment)
    }

    /// Remove a user name and its companion records by one-based Lbl index.
    ///
    /// # Errors
    ///
    /// Refuses protected or built-in names and removals that may invalidate formula indices.
    pub fn remove_defined_name(&mut self, record_index: u32) -> Result<()> {
        self.ensure_ready()?;
        let globals = Globals::parse(&self.stream)?;
        check_protection(&globals, &self.stream)?;
        let (i, r) = globals
            .records
            .iter()
            .enumerate()
            .filter(|(_, r)| r.kind == stream::LBL)
            .nth(record_index.wrapping_sub(1) as usize)
            .ok_or_else(|| refused(RefusalKind::NotFound, "the defined-name index is absent"))?;
        let payload = r.payload(&self.stream);
        if payload.len() < 15 || payload[0] & 0x2e != 0 {
            return Err(refused(
                RefusalKind::UnsupportedTarget,
                "only user-defined names can be removed",
            ));
        }
        if self
            .base
            .package_entry_exists(&[crate::REVISION_LOG_STREAM_NAME])?
            || crate::cell_values::references_name_from(&self.stream, record_index) != Some(false)
        {
            return Err(refused(
                RefusalKind::UnsupportedOperation,
                "removing this name could break a formula referencing it or a later name",
            ));
        }
        let end = globals.records[i + 1..]
            .iter()
            .take_while(|r| companion(r.kind))
            .last()
            .unwrap_or(r)
            .end;
        let mut candidate = self.stream.clone();
        locations::update(
            &mut candidate,
            &globals,
            &self.base.raw_record_limits()?,
            Some(&user_name(payload)?),
            stream::u16_at(payload, 8),
            None,
            stream::u16_at(payload, 8),
        )?;
        stream::splice(&mut candidate, r.start, end, &[])?;
        crate::cell_values::InputChange::Name {
            definition: None,
            renamed: None,
        }
        .invalidate(&mut candidate)?;
        self.step()?;
        self.stream = candidate;
        Ok(())
    }

    fn change_name(
        &mut self,
        record_index: Option<u32>,
        name: Option<&str>,
        formula: Option<&str>,
        scope: Option<NameScope>,
        comment: Option<&str>,
    ) -> Result<()> {
        self.ensure_ready()?;
        let globals = Globals::parse(&self.stream)?;
        check_protection(&globals, &self.stream)?;
        let labels: Vec<_> = globals
            .records
            .iter()
            .enumerate()
            .filter(|(_, r)| r.kind == stream::LBL)
            .collect();
        let selected = record_index
            .map(|index| {
                index
                    .checked_sub(1)
                    .and_then(|n| labels.get(n as usize))
                    .copied()
                    .ok_or_else(|| {
                        refused(RefusalKind::NotFound, "the defined-name index is absent")
                    })
            })
            .transpose()?;
        if selected.is_none() && labels.len() >= 65_535 {
            return Err(invalid("the workbook has too many defined names"));
        }
        if matches!(scope,Some(NameScope::Worksheet(index)) if index>=globals.bounds.len() || index>=65_535)
        {
            return Err(invalid("the defined-name scope is outside the workbook"));
        }
        let mut payload =
            selected.map_or_else(|| vec![0; 15], |(_, r)| r.payload(&self.stream).to_vec());
        if payload.len() < 15 {
            return Err(invalid("truncated Lbl header"));
        }
        if payload[0] & 0x2e != 0 {
            return Err(refused(
                RefusalKind::UnsupportedTarget,
                "built-in and macro names retain their original definition",
            ));
        }
        let old_scope = stream::u16_at(&payload, 8);
        if let Some(scope) = scope {
            let tab = match scope {
                NameScope::Workbook => 0,
                NameScope::Worksheet(i) => i as u16 + 1,
            };
            payload[8..10].copy_from_slice(&tab.to_le_bytes());
        }
        let itab = stream::u16_at(&payload, 8);
        let old_name = selected.map(|_| user_name(&payload)).transpose()?;
        let name = name.filter(|name| Some(*name) != old_name.as_deref());
        if selected.is_some()
            && name.is_none()
            && formula.is_none()
            && old_scope == itab
            && comment.is_none()
        {
            return Ok(());
        }
        let encoded = name.map(name_bytes).transpose()?;
        if let Some(name) = name.or_else(|| old_name.as_deref().filter(|_| old_scope != itab)) {
            // Existing binary references keep selecting their ordinal. Only a
            // collision in the user-name directory can make a new label ambiguous.
            use litchi_sheet::names::{NameBinding, NameScope};
            let scope = NameScope::from_sheet(itab.checked_sub(1).map(usize::from));
            let proposed = NameBinding::new(0, scope, None, name.to_owned());
            for &(i, r) in &labels {
                if selected.is_some_and(|(index, _)| i == index) {
                    continue;
                }
                let p = r.payload(&self.stream);
                if p.len() < 15 {
                    return Err(invalid("truncated Lbl header"));
                }
                if stream::u16_at(p, 8) != itab || p[0] & 0x20 != 0 {
                    continue;
                }
                if proposed.same_identity(&NameBinding::new(i, scope, None, user_name(p)?)) {
                    return Err(invalid("a defined name already exists in this scope"));
                }
            }
        }
        let old_name_end = name_end(&payload, usize::from(payload[3]), 14)?;
        let mut candidate = self.stream.clone();
        let mut changed = false;
        if let Some(formula) = formula {
            let old_end = old_name_end + usize::from(stream::u16_at(&payload, 4));
            let auxiliaries = payload[10..14]
                .iter()
                .map(|&n| usize::from(n))
                .sum::<usize>();
            if old_end.checked_add(auxiliaries) != Some(payload.len())
                || selected.is_some_and(|(i, _)| {
                    globals
                        .records
                        .get(i + 1)
                        .is_some_and(|r| r.kind == stream::CONTINUE)
                })
            {
                return Err(field_refusal(
                    "ref",
                    "the defined-name formula has ancillary or continued data",
                ));
            }
            let tokens = compile(
                &mut candidate,
                itab.checked_sub(1).map(usize::from),
                formula,
            )?;
            let size = u16::try_from(tokens.len())
                .map_err(|_| invalid("defined-name formula exceeds the BIFF8 limit"))?;
            payload[4..6].copy_from_slice(&size.to_le_bytes());
            changed = payload[old_name_end..old_end] != tokens;
            payload.splice(old_name_end..old_end, tokens);
        }
        if let Some((count, text)) = &encoded {
            payload[3] = *count;
            payload.splice(14..old_name_end, text.iter().copied());
        }
        let globals = Globals::parse(&candidate)?;
        if name.is_some() || old_scope != itab {
            locations::update(
                &mut candidate,
                &globals,
                &self.base.raw_record_limits()?,
                old_name.as_deref(),
                old_scope,
                name.or(old_name.as_deref()),
                itab,
            )?;
        }
        let slots: Vec<_> = globals
            .records
            .iter()
            .enumerate()
            .filter(|(_, r)| r.kind == stream::LBL)
            .map(|(i, _)| i)
            .collect();
        let mut bytes = stream::record(stream::LBL, &payload)?;
        if let Some(text) = comment {
            bytes.extend(comment_record(&payload, text)?);
        }
        if let Some(slot) = record_index {
            let i = slots[(slot - 1) as usize];
            let mut end = globals.records[i].end;
            if comment.is_some()
                && let Some(r) = globals.records.get(i + 1)
            {
                match r.kind {
                    NAME_CMT_RECORD_TYPE => end = r.end,
                    stream::CONTINUE => {
                        return Err(field_refusal(
                            "comment",
                            "cannot change the comment on a continued name",
                        ));
                    },
                    _ => {},
                }
            }
            if let Some((count, name)) = encoded {
                for record in globals.records[i + 1..]
                    .iter()
                    .take_while(|r| companion(r.kind))
                    .collect::<Vec<_>>()
                    .into_iter()
                    .rev()
                {
                    let (length_at, start) = match record.kind {
                        NAME_CMT_RECORD_TYPE if comment.is_none() => (12, 16),
                        NAME_PUBLISH_RECORD_TYPE => (14, 16),
                        NAME_FN_GRP12_RECORD_TYPE => (16, 18),
                        _ => continue,
                    };
                    let mut p = record.payload(&candidate).to_vec();
                    if p.len() <= start {
                        return Err(invalid("truncated defined-name companion"));
                    }
                    let end = name_end(&p, usize::from(stream::u16_at(&p, length_at)), start)?;
                    p[length_at..length_at + 2].copy_from_slice(&u16::from(count).to_le_bytes());
                    if record.kind == NAME_FN_GRP12_RECORD_TYPE {
                        p[12..14].copy_from_slice(&u16::from(count).to_le_bytes());
                    }
                    p.splice(start..end, name.iter().copied());
                    stream::splice(
                        &mut candidate,
                        record.start,
                        record.end,
                        &stream::record(record.kind, &p)?,
                    )?;
                }
            }
            let record = globals.records[i];
            stream::splice(&mut candidate, record.start, end, &bytes)?;
        } else {
            let at = append_position(&globals)?;
            stream::splice(&mut candidate, at, at, &bytes)?;
        }
        if changed || name.is_some() || old_scope != itab {
            crate::cell_values::InputChange::Name {
                definition: record_index.filter(|_| changed || old_scope != itab),
                renamed: record_index.filter(|_| name.is_some() || old_scope != itab),
            }
            .invalidate(&mut candidate)?;
        }
        self.step()?;
        self.stream = candidate;
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn constants_and_new_supporting_links_follow_country_in_globals() {
        let mut builder = crate::Builder::new();
        let sheet = builder.add_worksheet("Data").unwrap();
        builder.write_string(sheet, 0, 0, "retained").unwrap();
        let package = builder.build().unwrap();
        let mut edit = package.edit_sheet_features().unwrap();
        edit.add_defined_name("Constant", "2+3", None).unwrap();
        let globals = Globals::parse(&edit.stream).unwrap();
        let country = globals
            .first(crate::environment::COUNTRY_RECORD_TYPE)
            .unwrap();
        assert!(globals.first(stream::SUP_BOOK).is_none());
        assert_eq!(globals.first(stream::LBL), Some(country + 1));
        edit.add_defined_name("Anchor", "Data!$A$1", None).unwrap();
        let globals = Globals::parse(&edit.stream).unwrap();
        let kinds: Vec<_> = globals.records[country + 1..country + 5]
            .iter()
            .map(|r| r.kind)
            .collect();
        assert_eq!(
            kinds,
            [
                stream::SUP_BOOK,
                stream::EXTERN_SHEET,
                stream::LBL,
                stream::LBL
            ]
        );
        let saved = edit.commit().unwrap().into_package();
        assert_eq!(saved.reader_ref().unwrap().defined_names().len(), 2);
    }
    #[test]
    fn compound_name_formulas_bind_each_reference_inside_the_expression() {
        let mut builder = crate::Builder::new();
        builder.add_worksheet("Data").unwrap();
        builder.add_worksheet("O'Brien!").unwrap();
        let package = builder.build().unwrap();
        let mut edit = package.edit_sheet_features().unwrap();
        edit.add_defined_name("Totals", "SUM(Data!A1:A3)", None)
            .unwrap();
        edit.add_defined_name(
            "Combined",
            r#"SUM('O''Brien!'!$B$1:$B$3)+LEN("!")+A1"#,
            Some(0),
        )
        .unwrap();
        assert!(
            edit.add_defined_name("Bad", "SUM(Missing!A1:A3)", None)
                .is_err()
        );
        let saved = edit.commit().unwrap().into_package();
        let names = saved.reader_ref().unwrap().defined_names();
        assert_eq!(names.len(), 2);
        assert_eq!(names[0].formula.as_deref(), Some("=SUM('Data'!A1:A3)"));
        let combined = names[1].formula.as_deref().unwrap();
        assert!(combined.contains("'O''Brien!'!$B$1:$B$3"), "{combined}");
        assert!(combined.contains(r#"LEN("!")"#), "{combined}");
        assert!(combined.contains("'Data'!A1"), "{combined}");
    }

    #[test]
    fn excel_address_spellings_are_refused_as_names() {
        for name in [
            "A1",
            "IV65536",
            "XFD1048576",
            "r1c1",
            "C4R12",
            "RC",
            "R1C",
            "RC4",
            "R",
            "c",
            "TRUE",
            "False",
        ] {
            assert!(name_bytes(name).is_err(), "{name}");
        }
        for name in ["X", "XFE1048576", "Regional.Total", "R1C1Totals", "R1_C1"] {
            assert!(name_bytes(name).is_ok(), "{name}");
        }
    }
}
