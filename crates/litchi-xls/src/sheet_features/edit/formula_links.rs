//! Workbook operands for edited cell formulas. Existing ordinals never move.
//! Stage additions separately so a failed cell write cannot publish a name.

use super::{Globals, names, read, stream, u16_at};
use crate::error::{Error, Result};
use crate::formula_expr::{EncodeContext, NameToken, same_sheet};
use litchi_sheet::formula::{Function, NameRef, SheetScope};
use litchi_sheet::names::{NameScope, NameSyntax, NameTable};
use std::sync::Arc;

const INTERNAL: u16 = 0x0401;
const ADD_IN: u16 = 0x3a01;
const EXTERN_NAME: u16 = crate::external_link::EXTERN_NAME_RECORD_TYPE;

#[derive(Default)]
struct Catalog {
    names: NameTable,
    tabs: Vec<String>,
    books: Vec<u16>,
    add_ins: Vec<String>,
    xti: Vec<[u16; 3]>,
    continued: bool,
}

impl Catalog {
    fn read(bytes: &[u8]) -> Result<Self> {
        let globals = Globals::parse(bytes)?;
        let mut catalog = Self::default();
        for (i, r) in globals.records.iter().enumerate() {
            let data = r.payload(bytes);
            match r.kind {
                stream::BOUND_SHEET => catalog
                    .tabs
                    .push(read::sheet_name(data).unwrap_or_default()),
                stream::LBL => {
                    let slot = crate::defined_names::DefinedNameSlot::parse(data, 1)?;
                    let binding = slot.formula_symbol().unwrap_or_else(|| {
                        // Preserve the ordinal of a procedure without making it a value.
                        let mut binding = litchi_sheet::names::NameBinding::new(
                            0,
                            NameScope::from_sheet(u16_at(data, 8).checked_sub(1).map(usize::from)),
                            None,
                            names::defined_name(data).unwrap_or_default(),
                        );
                        binding.kind.xlm = true;
                        binding
                    });
                    catalog.names.push_binding(binding);
                },
                stream::SUP_BOOK => {
                    let kind = if data.len() == 4 { u16_at(data, 2) } else { 0 };
                    if kind == ADD_IN && catalog.books.contains(&ADD_IN) {
                        return Err(Error::UnsupportedFeature(
                            "multiple XLS add-in books are ambiguous".into(),
                        ));
                    }
                    catalog.books.push(kind);
                },
                EXTERN_NAME if catalog.books.last() == Some(&ADD_IN) => {
                    catalog.add_ins.push(crate::utils::parse_short_string(
                        data.get(6..).unwrap_or_default(),
                        &crate::records::Encoding::Utf16Le,
                    )?);
                },
                stream::EXTERN_SHEET => {
                    catalog.continued |= globals
                        .records
                        .get(i + 1)
                        .is_some_and(|r| r.kind == stream::CONTINUE)
                        || !catalog.xti.is_empty()
                        || data.len() != 2 + 6 * usize::from(u16_at(data, 0));
                    for entry in data.get(2..).unwrap_or_default().chunks_exact(6) {
                        catalog
                            .xti
                            .push([u16_at(entry, 0), u16_at(entry, 2), u16_at(entry, 4)]);
                    }
                },
                _ => {},
            }
        }
        Ok(catalog)
    }
}

#[derive(Clone)]
pub(crate) struct CellLinks {
    source: Arc<Catalog>,
    sheet: usize,
    future: Vec<String>,
    add_ins: Vec<String>,
    books: Vec<u16>,
    xti: Vec<[u16; 3]>,
    error: Option<String>,
}

impl CellLinks {
    pub(crate) fn compile(
        current: Option<&Self>,
        bytes: &[u8],
        sheet: usize,
        formula: litchi_sheet::formula::Expr,
    ) -> Result<(Vec<u8>, Box<Self>)> {
        let mut links = match current {
            Some(links) => links.clone(),
            None => Self {
                source: Arc::new(Catalog::read(bytes)?),
                sheet,
                future: vec![],
                add_ins: vec![],
                books: vec![],
                xti: vec![],
                error: None,
            },
        };
        links.sheet = sheet;
        let result = same_sheet::compile_linked(formula, &mut links);
        if let Some(reason) = links.error.take() {
            return Err(Error::UnsupportedFeature(reason));
        }
        Ok((result?, Box::new(links)))
    }

    fn book(&mut self, kind: u16) -> usize {
        if let Some(i) = self
            .source
            .books
            .iter()
            .chain(&self.books)
            .position(|&b| b == kind)
        {
            return i;
        }
        self.books.push(kind);
        self.source.books.len() + self.books.len() - 1
    }

    // A name in a different tab and an Analysis ToolPak function both
    // select a supporting book with the special sheet pair (-2, -2).
    fn name_x(&mut self, kind: u16, ordinal: u16) -> Option<NameToken> {
        if self.source.books.is_empty() {
            self.book(INTERNAL);
        }
        let target = [u16::try_from(self.book(kind)).ok()?, 0xfffe, 0xfffe];
        let at = if let Some(i) = self
            .source
            .xti
            .iter()
            .chain(&self.xti)
            .position(|&x| x == target)
        {
            i
        } else {
            if !self.source.books.is_empty() && self.source.xti.is_empty() {
                self.error = Some("the XLS supporting books lack an ExternSheet".into());
                return None;
            }
            let count = self.source.xti.len() + self.xti.len();
            if self.source.continued || count >= 1370 {
                self.error = Some(
                    "the XLS formula needs another entry in a full or continued ExternSheet".into(),
                );
                return None;
            }
            self.xti.push(target);
            count
        };
        Some(NameToken::NameX(u16::try_from(at).ok()?, ordinal))
    }

    pub(crate) fn publish(self, bytes: &mut Vec<u8>) -> Result<()> {
        if self.future.is_empty() && self.add_ins.is_empty() && self.xti.is_empty() {
            return Ok(());
        }
        let g = Globals::parse(bytes)?;
        // Work backwards through globals. A splice leaves earlier offsets intact.
        let mut labels = Vec::new();
        for name in self.future {
            let mut p = vec![0; 15];
            p[0] = 0x0b; // hidden function and procedure
            p[3] = u8::try_from(name.len())
                .map_err(|_| Error::InvalidFormula("XLS function name is too long".into()))?;
            p[4] = 2;
            p.extend(name.as_bytes());
            p.extend([0x1c, 0x1d]); // #NAME?
            labels.extend(stream::record(stream::LBL, &p)?);
        }
        if !labels.is_empty() {
            let at =
                names::append_position(&g).map_err(|e| Error::InvalidFormula(e.to_string()))?;
            stream::splice(bytes, at, at, &labels)?;
        }
        let mut external = Vec::new();
        for name in self.add_ins {
            let mut p = vec![0; 6];
            p.extend([name.len() as u8, 0]);
            p.extend(name.as_bytes());
            p.extend([2, 0, 0x1c, 0x17]);
            external.extend(stream::record(EXTERN_NAME, &p)?);
        }
        if !self.xti.is_empty() {
            let mut records = Vec::new();
            for kind in self.books {
                let count = if kind == INTERNAL {
                    g.bounds.len() as u16
                } else {
                    1
                };
                records.extend(stream::record(
                    stream::SUP_BOOK,
                    &[count.to_le_bytes(), kind.to_le_bytes()].concat(),
                )?);
                if kind == ADD_IN {
                    records.append(&mut external);
                }
            }
            let mut data = ((self.source.xti.len() + self.xti.len()) as u16)
                .to_le_bytes()
                .to_vec();
            for x in self.source.xti.iter().chain(&self.xti) {
                for word in x {
                    data.extend(word.to_le_bytes());
                }
            }
            records.extend(stream::record(stream::EXTERN_SHEET, &data)?);
            let (at, end) = if let Some(i) = g.first(stream::EXTERN_SHEET) {
                (g.records[i].start, g.records[i].end)
            } else {
                let at = names::first_link_position(&g)
                    .map_err(|e| Error::InvalidFormula(e.to_string()))?;
                (at, at)
            };
            stream::splice(bytes, at, end, &records)?;
        }
        if !external.is_empty() {
            let at = g
                .records
                .iter()
                .rfind(|r| r.kind == stream::SUP_BOOK && r.payload(bytes) == [1, 0, 1, 0x3a])
                .ok_or_else(|| Error::InvalidFormula("missing XLS add-in book".into()))?
                .end;
            let end = g
                .records
                .iter()
                .skip_while(|r| r.start < at)
                .take_while(|r| matches!(r.kind, EXTERN_NAME | stream::CONTINUE))
                .last()
                .map_or(at, |r| r.end);
            stream::splice(bytes, end, end, &external)?;
        }
        Ok(())
    }
}

fn intern(names: &mut Vec<String>, name: &str, base: usize) -> Option<u16> {
    let index = names.iter().position(|n| n == name).unwrap_or_else(|| {
        names.push(name.to_owned());
        names.len() - 1
    });
    u16::try_from(base + index + 1).ok()
}

impl EncodeContext for CellLinks {
    fn ixti(&mut self, _: &SheetScope) -> Option<u16> {
        None
    }

    fn name(&mut self, name: &NameRef) -> Option<NameToken> {
        let Some(binding) = self
            .source
            .names
            .resolve(
                name,
                NameScope::Sheet(self.sheet),
                |tab| {
                    self.source
                        .tabs
                        .iter()
                        .position(|n| crate::sheet_name::equivalent(n, tab))
                },
                NameSyntax::Biff,
            )
            .filter(|b| !b.kind.is_procedure())
        else {
            self.error = Some(format!("unknown XLS defined name '{}'", name.name));
            return None;
        };
        let ordinal = u16::try_from(binding.ordinal + 1).ok()?;
        if matches!(name.scope, SheetScope::Sheet(_)) {
            self.name_x(INTERNAL, ordinal)
        } else {
            Some(NameToken::Name(ordinal))
        }
    }

    fn function(&mut self, function: &Function) -> Option<NameToken> {
        let Function::Named(name) = function else {
            return None;
        };
        let bare = name.strip_prefix("_xlfn.").unwrap_or(name);
        if crate::formula_expr::extension::toolpak(bare) {
            let index = match self
                .source
                .add_ins
                .iter()
                .position(|n| n.eq_ignore_ascii_case(bare))
            {
                Some(i) => u16::try_from(i + 1).ok()?,
                None => intern(&mut self.add_ins, bare, self.source.add_ins.len())?,
            };
            self.name_x(ADD_IN, index)
        } else {
            let name = format!("_xlfn.{bare}");
            let ordinal = if let Some(b) =
                self.source.names.lookup(&name, NameScope::Workbook, false)
            {
                if !b.kind.function {
                    self.error = Some(format!("the XLS function name '{name}' is already in use"));
                    return None;
                }
                u16::try_from(b.ordinal + 1).ok()?
            } else {
                intern(&mut self.future, &name, self.source.names.entries().len())?
            };
            Some(NameToken::Name(ordinal))
        }
    }
}
