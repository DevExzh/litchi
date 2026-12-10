//! Dependency checks for changes to a defined name's identity.

use super::{Workbook, Worksheet, WorksheetKind};
use crate::error::{Result, invalid, malformed};
use crate::raw::{DefinedName, namespace::is_spreadsheetml_name};
use litchi_ooxml_common::xml::{decode_xml_reference, unqualified_attribute_value};
use litchi_sheet::{
    Cell,
    formula::{Expr, Function, NameRef, SheetScope, text::parse},
};
use quick_xml::{events::Event, name::ResolveResult, reader::NsReader};

impl Workbook {
    /// Find a worksheet cell or another defined name whose formula uses this
    /// definition. The returned positional path identifies the first dependency.
    /// An unfamiliar formula containing the name is treated conservatively.
    pub fn defined_name_dependency(&self, index: usize) -> Result<Option<String>> {
        let names = self.defined_names();
        let target = names
            .get(index)
            .ok_or_else(|| invalid("defined-name index outside the workbook"))?;
        for (position, sheet) in self.sheets().enumerate() {
            if sheet.kind() != WorksheetKind::Worksheet {
                continue;
            }
            if let Some(address) = first_cell(&sheet, |formula| {
                uses(self, target, Some(position), formula)
            })? {
                return Ok(Some(format!("/sheet[{}]/{address}", position + 1)));
            }
        }
        Ok(names
            .iter()
            .enumerate()
            .find(|(i, name)| {
                *i != index
                    && uses(
                        self,
                        target,
                        name.local_sheet_id.map(|n| n as usize),
                        &name.reference,
                    )
            })
            .map(|(i, _)| format!("/namedrange[{}]", i + 1)))
    }
}

fn uses(book: &Workbook, target: &DefinedName, context: Option<usize>, text: &str) -> bool {
    if target.name.is_empty() {
        return false;
    }
    let possible = if text.is_ascii() && target.name.is_ascii() {
        text.as_bytes()
            .windows(target.name.len())
            .any(|s| s.eq_ignore_ascii_case(target.name.as_bytes()))
    } else {
        text.to_lowercase().contains(&target.name.to_lowercase())
    };
    if !possible {
        return false;
    }
    let Ok(expression) = parse(text) else {
        return true;
    };
    let resolves = |spelling: &str, scope: &SheetScope| {
        if !same_name(spelling, &target.name) {
            return false;
        }
        let sheet = match scope {
            SheetScope::Local => context,
            SheetScope::Sheet(s) => book.sheets().position(|sheet| same_name(sheet.name(), s)),
            _ => return false,
        };
        if let Some(scope) = target.local_sheet_id {
            return sheet == Some(scope as usize);
        }
        !book.defined_names().iter().any(|n| {
            n.local_sheet_id.is_some()
                && n.local_sheet_id.map(|i| i as usize) == sheet
                && same_name(&n.name, spelling)
        })
    };
    let mut found = false;
    expression.walk(&mut |e| match e {
        Expr::Name(NameRef { name, scope })
        | Expr::Call(Function::Custom(NameRef { name, scope }), _) => {
            found |= resolves(name, scope)
        },
        Expr::Call(Function::Named(name), _) => found |= resolves(name, &SheetScope::Local),
        _ => {},
    });
    found
}

fn same_name(left: &str, right: &str) -> bool {
    left.chars()
        .flat_map(char::to_lowercase)
        .eq(right.chars().flat_map(char::to_lowercase))
}

// Scan only formula text and row/cell addresses. The shared strings, styles,
// and formula caches have no bearing on whether a name is referenced.
fn first_cell(sheet: &Worksheet, mut matches: impl FnMut(&str) -> bool) -> Result<Option<Cell>> {
    let mut reader = NsReader::from_reader(super::worksheet::xml(sheet)?);
    let decoder = reader.decoder();
    let mut row = 0u32;
    let mut next_row = 0u32;
    let mut col = 0u32;
    let mut cell = None;
    let mut formula = None;
    let mut data = false;
    let mut in_row = false;
    let mut depth = 0usize;
    loop {
        let (ns, event) = reader.read_resolved_event().map_err(malformed)?;
        // Inspect formulae in either compatibility branch. A name change
        // must also preserve a branch consumed by another Excel version.
        if matches!(&ns, ResolveResult::Bound(uri)
            if uri.as_ref() == litchi_ooxml_common::mce::NAMESPACE.as_bytes())
        {
            continue;
        }
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(e) | Event::Empty(e) => {
                if depth == 1 && is_spreadsheetml_name(&ns, e.name(), b"sheetData") {
                    data = !empty;
                }
                if data && depth == 2 && is_spreadsheetml_name(&ns, e.name(), b"row") {
                    in_row = !empty;
                    row = match unqualified_attribute_value(&e, b"r", decoder)? {
                        Some(n) => n
                            .parse::<u32>()
                            .ok()
                            .and_then(|n| n.checked_sub(1))
                            .ok_or_else(|| invalid("invalid formula row address"))?,
                        None => next_row,
                    };
                    next_row = row
                        .checked_add(1)
                        .ok_or_else(|| invalid("formula row exceeds the worksheet"))?;
                    col = 0;
                } else if in_row && depth == 3 && is_spreadsheetml_name(&ns, e.name(), b"c") {
                    let at = match unqualified_attribute_value(&e, b"r", decoder)? {
                        Some(r) => Cell::from_a1(&r)?,
                        None => Cell::at(row, col)?,
                    };
                    col = at.column().get() + 1;
                    cell = (!empty).then_some(at);
                } else if cell.is_some()
                    && depth == 4
                    && !empty
                    && is_spreadsheetml_name(&ns, e.name(), b"f")
                {
                    formula = Some(String::new());
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::Text(e) if formula.is_some() => {
                if let Some(text) = &mut formula {
                    text.push_str(&e.decode().map_err(malformed)?);
                }
            },
            Event::CData(e) if formula.is_some() => {
                if let Some(text) = &mut formula {
                    text.push_str(&e.decode().map_err(malformed)?);
                }
            },
            Event::GeneralRef(e) if formula.is_some() => {
                if let Some(text) = &mut formula {
                    text.push_str(&decode_xml_reference(&e)?);
                }
            },
            Event::End(_) => {
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| invalid("unexpected worksheet end tag"))?;
                match depth {
                    4 => {
                        if formula.take().is_some_and(|text| matches(&text)) {
                            return Ok(cell);
                        }
                    },
                    3 => cell = None,
                    2 => in_row = false,
                    1 => data = false,
                    _ => {},
                }
            },
            Event::Eof => return Ok(None),
            _ => {},
        }
    }
}
