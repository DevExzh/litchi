//! Internal hyperlinks address sheets and defined names by spelling.

use super::{Globals, Result, field_refusal, invalid, stream, user_name};
use crate::consolidation::{ConsolidationSource, parse_source};
use crate::defined_names::unicode_name_eq;
use crate::hyperlinks::parse_hlink_record;
use crate::sheet_features::encode::hyperlink_string;
use std::collections::BTreeSet;

/// Receives the name of the sheet holding a link, if known, and its destination.
type Replacement<'a> = &'a mut dyn FnMut(Option<&str>, &str) -> Result<Option<String>>;

fn captured(location: &str, other: &str) -> super::Error {
    crate::Error::UnsupportedFeature(format!(
        "hyperlink destination {location:?} would select another defined name {other:?}"
    ))
    .into()
}

pub(super) fn update(
    bytes: &mut Vec<u8>,
    globals: &Globals,
    limits: &crate::SourceLimits,
    old: Option<&str>,
    from: u16,
    new: Option<&str>,
    to: u16,
) -> Result<()> {
    let tab_name = |scope: u16| {
        scope
            .checked_sub(1)
            .and_then(|i| globals.bounds.get(usize::from(i)))
            .and_then(|sheet| crate::sheet_features::read::sheet_name(sheet.record.payload(bytes)))
    };
    let changed = from != to || !old.zip(new).is_some_and(|(a, b)| unicode_name_eq(a, b));
    let original = tab_name(from);
    let proposed = tab_name(to);
    let mut old_locals = BTreeSet::new();
    let mut new_locals = BTreeSet::new();
    let mut ambiguous = false;
    let mut global = false;
    // A PtgName selects its record by ordinal, so formulas keep their
    // binding. Only destinations stored as text depend on the spelling.
    for label in globals.records.iter().filter(|r| r.kind == stream::LBL) {
        let p = label.payload(bytes);
        if p.len() < 15 || p[0] & 0x20 != 0 {
            continue;
        }
        let scope = stream::u16_at(p, 8);
        let spelling = user_name(p)?;
        if scope == from && old.is_some_and(|n| unicode_name_eq(&spelling, n)) {
            continue;
        }
        if old.is_some_and(|n| unicode_name_eq(&spelling, n)) {
            ambiguous = true;
            if from == 0
                && let Some(tab) = tab_name(scope)
            {
                old_locals.insert(crate::sheet_name::key(&tab));
            }
        }
        if changed && new.is_some_and(|n| unicode_name_eq(&spelling, n)) {
            if scope == 0 {
                global = true;
            } else if let Some(tab) = tab_name(scope) {
                new_locals.insert(crate::sheet_name::key(&tab));
            }
        }
    }
    if let Some(old) = old
        && (changed || new.is_none())
    {
        // A pivot cache finds its source by the spelling of the name.
        for r in &globals.records {
            if r.kind == crate::consolidation::DCON_NAME_RECORD_TYPE
                && let Ok(ConsolidationSource::DefinedName { name, file }) =
                    parse_source(r.kind, r.payload(bytes))
                && unicode_name_eq(&name, old)
                && match file {
                    Some(file) => original.as_ref().is_some_and(|tab| {
                        file.encoded_path()
                            .strip_prefix('\u{2}')
                            .is_some_and(|s| crate::sheet_name::equivalent(s, tab))
                    }),
                    None => from == 0 || !ambiguous,
                }
            {
                return Err(field_refusal(
                    if from != to { "scope" } else { "name" },
                    "a pivot table uses this defined name as its source",
                ));
            }
        }
    }
    if old.is_none() && !global && new_locals.is_empty() {
        return Ok(());
    }

    rewrite(bytes, globals, limits, &mut |holder, location| {
        let (prefix, name) = location.split_at(location.rfind('!').map_or(0, |i| i + 1));
        let sheet = prefix.strip_suffix('!').map(unquote);
        // Without a qualifier, the names of the link's own sheet come first.
        let home = sheet.as_deref().or(holder);
        let matches = |sheet: Option<&str>, tab: &Option<String>| {
            sheet.is_none_or(|s| {
                tab.as_ref()
                    .is_none_or(|t| crate::sheet_name::equivalent(s, t))
            })
        };
        let shadowed = |locals: &BTreeSet<String>| {
            !locals.is_empty() && home.is_none_or(|s| locals.contains(&crate::sheet_name::key(s)))
        };

        // A new local spelling can take over an unchanged reference
        // that previously fell back to the workbook name.
        if let Some(new) = new
            && unicode_name_eq(name, new)
            && ((to != 0 && global && matches(home, &proposed))
                || (to == 0 && home.is_none() && !new_locals.is_empty()))
        {
            return Err(captured(location, new));
        }
        if !old.is_some_and(|n| unicode_name_eq(name, n))
            || !matches(sheet.as_deref(), &original)
            || (sheet.is_some() && shadowed(&old_locals))
        {
            return Ok(None);
        }
        if from != to {
            return Err(field_refusal(
                "scope",
                "a hyperlink depends on the existing name scope",
            ));
        }
        let Some(new) = new else {
            return Err(field_refusal(
                "name",
                "a hyperlink refers to this defined name",
            ));
        };
        if ambiguous && sheet.is_none() {
            return Err(field_refusal(
                "name",
                "the hyperlink destination has more than one possible name scope",
            ));
        }
        // A renamed global may itself become shadowed on the destination tab.
        if to == 0 && shadowed(&new_locals) {
            return Err(captured(location, new));
        }
        Ok(Some(format!("{prefix}{new}")))
    })
}

fn formula_parts(record: stream::Raw, bytes: &[u8]) -> Option<(&[u8], &[u8])> {
    let p = record.payload(bytes);
    let (start, count) = match record.kind {
        0x0006 => (22, 20),
        0x04bc => (10, 8),
        0x0221 => (14, 12),
        stream::LBL => (super::name_end(p, usize::from(*p.get(3)?), 14).ok()?, 4),
        _ => return None,
    };
    p.get(start..)?
        .split_at_checked(usize::from(stream::u16_at(p, count)))
}

fn unquote(sheet: &str) -> std::borrow::Cow<'_, str> {
    match sheet.strip_prefix('\'').and_then(|s| s.strip_suffix('\'')) {
        Some(s) => s.replace("''", "'").into(),
        None => sheet.into(),
    }
}

/// Called on the surviving streams, after the tab directory has changed.
/// Reordering keeps the spelling, so only renames and removals need this.
pub(crate) fn sheet_links(
    bytes: &mut Vec<u8>,
    limits: &crate::SourceLimits,
    old: &str,
    rename: Option<&str>,
    links: &mut crate::cell_values::LinkSpellings,
) -> crate::Result<()> {
    let globals = Globals::parse(bytes)?;
    let mut locals = BTreeSet::new();
    if let Some(new) = rename
        && let Some(index) = globals.bounds.iter().position(|b| {
            crate::sheet_features::read::sheet_name(b.record.payload(bytes)).as_deref() == Some(new)
        })
    {
        for r in globals.records.iter().filter(|r| r.kind == stream::LBL) {
            let p = r.payload(bytes);
            if p.len() >= 15 && p[0] & 0x20 == 0 && usize::from(stream::u16_at(p, 8)) == index + 1 {
                locals.insert(
                    user_name(p)
                        .map_err(|_| crate::Error::InvalidData("invalid local name".into()))?
                        .to_lowercase(),
                );
            }
        }
    }
    let mut forms = links.restore.split_terminator('\0');
    rewrite(bytes, &globals, limits, &mut |_, location| {
        let Some((qualifier, target)) = location.rsplit_once('!') else {
            return Ok(None);
        };
        let tab = unquote(qualifier);
        if !crate::sheet_name::equivalent(old, &tab) {
            if rename.is_some_and(|new| crate::sheet_name::equivalent(new, &tab))
                && locals.contains(&target.to_lowercase())
            {
                return Err(captured(location, target));
            }
            return Ok(None);
        }
        let Some(new) = rename else {
            return Err(invalid("a hyperlink refers to the sheet"));
        };
        links.source.push_str(qualifier);
        links.source.push('\0');
        let sheet = if !links.restore.is_empty() {
            let original = forms
                .next()
                .filter(|s| crate::sheet_name::equivalent(&unquote(s), new))
                .ok_or_else(|| invalid("stale hyperlink qualifier"))?;
            original.to_owned()
        } else if qualifier.starts_with('\'') || litchi_core::selector::sheet_name_needs_quotes(new)
        {
            format!("'{}'", new.replace('\'', "''"))
        } else {
            new.to_owned()
        };
        Ok(Some(format!("{sheet}!{target}")))
    })
    .map_err(|e| {
        if let super::Error::Records(err @ crate::Error::UnsupportedFeature(_)) = e {
            return err;
        }
        crate::Error::refused(
            if rename.is_some() {
                super::RefusalKind::UnsupportedProperty
            } else {
                super::RefusalKind::UnsupportedOperation
            },
            "name",
            "an internal hyperlink cannot follow the worksheet change",
        )
    })?;
    if forms.next().is_some() {
        return Err(crate::Error::PatchConflict {
            operation: "rename sheet",
            reason: "stale hyperlink count",
        });
    }
    Ok(())
}

fn rewrite(
    bytes: &mut Vec<u8>,
    globals: &Globals,
    limits: &crate::SourceLimits,
    replacement: Replacement<'_>,
) -> Result<()> {
    for record in globals.records.iter().filter(|r| r.kind == stream::LBL) {
        if let Some((tokens, extra)) = formula_parts(*record, bytes) {
            formula_link(None, tokens, extra, replacement)?;
        }
    }
    // BoundSheet order can differ from the physical sheet order. Each key is
    // the 32-bit stream position followed by the index of the sheet.
    let mut sheets = Vec::new();
    for (sheet, index) in globals.bounds.iter().zip(0u64..) {
        if matches!(sheet.kind, 0 | 1) {
            sheets.push((sheet.position as u64) << 32 | index);
        }
    }
    sheets.sort_unstable();
    // Rebuild all matching records together so every INDEX and BoundSheet
    // pointer is relocated once. Preserve display, frame, GUID and time.
    let mut spans = Vec::new();
    let mut delta = 0i64;
    for key in sheets {
        let sheet = &globals.bounds[key as u32 as usize];
        let position = sheet.position;
        let tab = crate::sheet_features::read::sheet_name(sheet.record.payload(bytes));
        let tab = tab.as_deref();
        let mut links = Vec::new();
        let mut drawing = Vec::new();
        let mut continuation = false;
        let mut check = Ok(());
        stream::visit_substream(bytes, position, |r| {
            continuation =
                r.kind == stream::MSO_DRAWING || (continuation && r.kind == stream::CONTINUE);
            if continuation {
                drawing.extend_from_slice(r.payload(bytes));
            } else if r.kind == stream::HLINK {
                links.push(r);
            } else if check.is_ok()
                && let Some((tokens, extra)) = formula_parts(r, bytes)
            {
                check = formula_link(tab, tokens, extra, replacement);
            }
        })?;
        check?;
        drawing_links(tab, &drawing, limits, replacement)?;
        for r in links {
            let p = r.payload(bytes);
            if crate::hyperlinks::target_less_flags(p).is_some() || stream::u32_at(p, 28) & 9 != 8 {
                continue;
            }
            let Some((location, tail)) = stored_location(p, limits)? else {
                continue;
            };
            let Some(new) = replacement(tab, &location)? else {
                continue;
            };
            let end = p.len() - tail;
            let units = location.encode_utf16().count();
            let start = end
                .checked_sub(6 + 2 * units)
                .filter(|at| stream::u32_at(p, *at) as usize == units + 1)
                .ok_or_else(|| invalid("invalid hyperlink location length"))?;
            let mut data = p[..start].to_vec();
            hyperlink_string(&mut data, &new)?;
            data.extend_from_slice(&p[end..]);
            let record = stream::record(r.kind, &data)?;
            delta += record.len() as i64 - (r.end - r.start) as i64;
            spans.push((r, record, delta));
        }
    }
    let Some((first, _, _)) = spans.first() else {
        return Ok(());
    };
    let patches = stream::offset_patches(bytes, globals, false, &|at| at >= first.end, &|at| {
        let n = spans.partition_point(|(r, _, _)| r.end <= at);
        let shift = spans[..n].last().map_or(0, |s| s.2);
        u32::try_from(at as i64 + shift).map_err(|_| {
            crate::Error::InvalidData("hyperlink edit exceeds the Workbook stream limit".into())
        })
    })?;
    for (at, value) in patches {
        bytes[at..at + 4].copy_from_slice(&value.to_le_bytes());
    }
    let mut result = Vec::new();
    let mut start = 0;
    for (r, record, _) in spans {
        if r.start < start {
            return Err(invalid("overlapping worksheet hyperlinks"));
        }
        result.extend_from_slice(&bytes[start..r.start]);
        result.extend_from_slice(&record);
        start = r.end;
    }
    result.extend_from_slice(&bytes[start..]);
    *bytes = result;
    Ok(())
}

/// The internal destination of a link and the length of the fields after it.
#[inline(never)]
fn stored_location(
    payload: &[u8],
    limits: &crate::SourceLimits,
) -> Result<Option<(String, usize)>> {
    let link = parse_hlink_record(payload, limits)?;
    let tail = 16 * usize::from(link.hyperlink_guid().is_some())
        + 8 * usize::from(link.creation_time().is_some());
    Ok(link.location().map(|text| (text.to_owned(), tail)))
}

// Keep references opaque. We need the argument tree, not the value or
// rendered spelling of a link's label, which may itself be a name.
struct LinkOperands;
impl crate::formula_expr::DecodeContext for LinkOperands {
    fn scope(&self, _: u16) -> Option<litchi_sheet::formula::SheetScope> {
        Some(litchi_sheet::formula::SheetScope::Local)
    }
    fn name(&self, _: u16) -> Option<crate::formula_expr::NameTarget> {
        Some(crate::formula_expr::NameTarget::Defined(
            litchi_sheet::formula::NameRef {
                scope: litchi_sheet::formula::SheetScope::Local,
                name: String::new(),
            },
        ))
    }
    fn extern_name(&self, _: u16, index: u16) -> Option<crate::formula_expr::NameTarget> {
        self.name(index)
    }
}

fn formula_link(
    tab: Option<&str>,
    tokens: &[u8],
    extra: &[u8],
    replacement: Replacement<'_>,
) -> Result<()> {
    use litchi_sheet::formula::{Expr, Function};
    // The function index is only a prefilter. The BIFF decoder identifies
    // calls and their first arguments at actual token boundaries.
    if !tokens.contains(&b'#') || !tokens.windows(2).any(|w| w == 359u16.to_le_bytes()) {
        return Ok(());
    }
    let Ok(expr) = crate::formula_expr::decode(tokens, extra, (0, 0), &LinkOperands) else {
        return Ok(());
    };
    fn destination(expr: &Expr) -> Option<&str> {
        let Expr::Call(Function::Named(name), args) = expr else {
            return None;
        };
        if name != "HYPERLINK" {
            return None;
        }
        let mut target = args.first()?;
        while let Expr::Paren(inner) = target {
            target = inner;
        }
        let Expr::Text(text) = target else {
            return None;
        };
        text.strip_prefix('#')
    }
    let mut check = Ok(());
    expr.walk(&mut |node| {
        if check.is_ok()
            && let Some(location) = destination(node)
        {
            check = match replacement(tab, location) {
                Ok(None) => Ok(()),
                Ok(Some(_)) => Err(field_refusal(
                    "name",
                    "an internal hyperlink formula refers to this name",
                )),
                Err(e) => Err(e),
            };
        }
    });
    check
}

// Shape links are OfficeArt IHlink properties, including in nested
// groups. Reading them does not give permission to rebuild the drawing.
fn drawing_links(
    tab: Option<&str>,
    mut data: &[u8],
    limits: &crate::SourceLimits,
    replacement: Replacement<'_>,
) -> Result<()> {
    use litchi_odraw::{
        Record,
        prop::{Id, Props},
    };
    while let Ok((record, n)) = Record::parse(data, 0, Default::default()) {
        if matches!(record.raw_kind(), 0xf00b | 0xf121 | 0xf122)
            && let Ok(props) = Props::parse(&record, Default::default())
            && let Some(link) = props.get_binary(Id::Hyperlink)
            && stream::u32_at(link, 20) & 9 == 8
        {
            let mut payload = vec![0; 8];
            payload.extend_from_slice(link);
            if let Some((location, _)) = stored_location(&payload, limits)?
                && replacement(tab, &location)?.is_some()
            {
                return Err(field_refusal(
                    "name",
                    "an internal drawing hyperlink refers to this name",
                ));
            }
        }
        data = &data[if record.is_container() { 8 } else { n }..];
    }
    Ok(())
}
