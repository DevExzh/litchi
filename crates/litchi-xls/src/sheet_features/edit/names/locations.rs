//! Internal hyperlinks address sheets and defined names by spelling.

use super::{Globals, Result, field_refusal, invalid, stream, user_name};
use crate::hyperlinks::parse_hlink_record;
use crate::sheet_features::encode::hyperlink_string;

pub(super) fn update(
    bytes: &mut Vec<u8>,
    globals: &Globals,
    limits: &crate::SourceLimits,
    old: &str,
    scope: u16,
    rename: Option<&str>,
    moving: bool,
) -> Result<()> {
    let tab_name = |scope: u16| {
        scope
            .checked_sub(1)
            .and_then(|i| globals.bounds.get(usize::from(i)))
            .and_then(|sheet| crate::sheet_features::read::sheet_name(sheet.record.payload(bytes)))
    };
    let tab = tab_name(scope);
    let mut ambiguous = false;
    let mut locals = std::collections::BTreeSet::new();
    for label in globals.records.iter().filter(|r| r.kind == stream::LBL) {
        let p = label.payload(bytes);
        if p.len() >= 15
            && p[0] & 0x20 == 0
            && stream::u16_at(p, 8) != scope
            && crate::defined_names::unicode_name_eq(&user_name(p)?, old)
        {
            ambiguous = true;
            if scope == 0
                && let Some(sheet) = tab_name(stream::u16_at(p, 8))
            {
                locals.insert(crate::sheet_name::key(&sheet));
            }
        }
    }

    rewrite(bytes, globals, limits, &|location| {
        let (prefix, name) = location
            .rsplit_once('!')
            .map_or(("", location), |(prefix, name)| {
                (&location[..prefix.len() + 1], name)
            });
        if !crate::defined_names::unicode_name_eq(name, old) {
            return Ok(None);
        }
        if let Some(sheet) = prefix.strip_suffix('!') {
            let sheet = unquote(sheet);
            // A qualified destination binds to the local spelling before
            // the workbook name. Never change it on a global edit.
            if !locals.is_empty() && locals.contains(&crate::sheet_name::key(&sheet)) {
                return Ok(None);
            }
            if tab
                .as_ref()
                .is_some_and(|t| !crate::sheet_name::equivalent(t, &sheet))
            {
                return Ok(None);
            }
        }
        if moving {
            return Err(field_refusal(
                "scope",
                "a hyperlink depends on the existing name scope",
            ));
        }
        let Some(new) = rename else {
            return Err(field_refusal(
                "name",
                "a hyperlink refers to this defined name",
            ));
        };
        if ambiguous && prefix.is_empty() {
            return Err(field_refusal(
                "name",
                "the hyperlink destination has more than one possible name scope",
            ));
        }
        Ok(Some(format!("{prefix}{new}")))
    })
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
) -> crate::Result<()> {
    let globals = Globals::parse(bytes)?;
    rewrite(bytes, &globals, limits, &|location| {
        let Some((qualifier, target)) = location.rsplit_once('!') else {
            return Ok(None);
        };
        if !crate::sheet_name::equivalent(old, &unquote(qualifier)) {
            return Ok(None);
        }
        let Some(new) = rename else {
            return Err(invalid("a hyperlink refers to the sheet"));
        };
        let sheet =
            if qualifier.starts_with('\'') || litchi_core::selector::sheet_name_needs_quotes(new) {
                format!("'{}'", new.replace('\'', "''"))
            } else {
                new.to_owned()
            };
        Ok(Some(format!("{sheet}!{target}")))
    })
    .map_err(|_| {
        crate::Error::refused(
            if rename.is_some() {
                super::RefusalKind::UnsupportedProperty
            } else {
                super::RefusalKind::UnsupportedOperation
            },
            "name",
            "an internal hyperlink cannot follow the worksheet change",
        )
    })
}

fn rewrite(
    bytes: &mut Vec<u8>,
    globals: &Globals,
    limits: &crate::SourceLimits,
    replacement: &dyn Fn(&str) -> Result<Option<String>>,
) -> Result<()> {
    for record in globals.records.iter().filter(|r| r.kind == stream::LBL) {
        let p = record.payload(bytes);
        if p.len() >= 15
            && p.contains(&b'#')
            && let Ok(start) = super::name_end(p, usize::from(p[3]), 14)
            && let Some((tokens, extra)) =
                p[start..].split_at_checked(usize::from(stream::u16_at(p, 4)))
        {
            formula_link(tokens, extra, replacement)?;
        }
    }
    // BoundSheet order can differ from the physical sheet order.
    let mut sheets = Vec::new();
    for sheet in &globals.bounds {
        if matches!(sheet.kind, 0 | 1) {
            sheets.push(sheet.position);
        }
    }
    sheets.sort_unstable();
    let mut links = Vec::new();
    for position in sheets {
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
            } else if check.is_ok() && matches!(r.kind, 0x0006 | 0x04bc | 0x0221) {
                let start = match r.kind {
                    0x0006 => 22,
                    0x04bc => 10,
                    _ => 14,
                };
                let p = r.payload(bytes);
                if let Some((tokens, extra)) = p.get(start..).and_then(|data| {
                    data.split_at_checked(usize::from(stream::u16_at(p, start - 2)))
                }) {
                    check = formula_link(tokens, extra, replacement);
                }
            }
        })?;
        check?;
        drawing_links(&drawing, limits, replacement)?;
    }
    if links.is_empty() {
        return Ok(());
    }
    // Rebuild all matching records together so every INDEX and BoundSheet
    // pointer is relocated once. Preserve display, frame, GUID and time.
    let mut spans = Vec::new();
    let mut delta = 0i64;
    for r in links {
        let p = r.payload(bytes);
        if crate::hyperlinks::target_less_flags(p).is_some() || stream::u32_at(p, 28) & 9 != 8 {
            continue;
        }
        let link = parse_hlink_record(p, limits)?;
        let Some(location) = link.location() else {
            continue;
        };
        let Some(new) = replacement(location)? else {
            continue;
        };
        let end = p.len()
            - 16 * usize::from(link.hyperlink_guid().is_some())
            - 8 * usize::from(link.creation_time().is_some());
        let start = end
            .checked_sub(6 + 2 * location.encode_utf16().count())
            .ok_or_else(|| invalid("invalid hyperlink location length"))?;
        let mut data = p[..start].to_vec();
        if stream::u32_at(p, start) as usize != location.encode_utf16().count() + 1 {
            return Err(invalid("invalid hyperlink location length"));
        }
        hyperlink_string(&mut data, &new)?;
        data.extend_from_slice(&p[end..]);
        let record = stream::record(r.kind, &data)?;
        delta += record.len() as i64 - (r.end - r.start) as i64;
        spans.push((r, record, delta));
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
    tokens: &[u8],
    extra: &[u8],
    replacement: &dyn Fn(&str) -> Result<Option<String>>,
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
            check = match replacement(location) {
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
    mut data: &[u8],
    limits: &crate::SourceLimits,
    replacement: &dyn Fn(&str) -> Result<Option<String>>,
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
            if let Some(location) = parse_hlink_record(&payload, limits)?.location()
                && replacement(location)?.is_some()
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
