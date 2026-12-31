//! Workbook operands for edited cell formulas. Existing ordinals never move.
//! Stage additions separately so a failed cell write cannot publish a name.

use super::{Globals, names, read, stream, u16_at};
use crate::error::{Error, Result};
use crate::formula_expr::{EncodeContext, NameToken, same_sheet};
use litchi_sheet::formula::{Expr, Function, NameRef, SheetScope};
use litchi_sheet::names::{NameScope, NameTable};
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
    labels: Vec<String>,
    add_ins: Vec<String>,
    books: Vec<u16>,
    xti: Vec<[u16; 3]>,
    error: Option<String>,
    missing_sheet: Option<String>,
    undo: bool,
    required: Option<Vec<usize>>,
}

impl CellLinks {
    fn new(source: Catalog) -> Self {
        Self {
            source: Arc::new(source),
            sheet: 0,
            labels: Vec::new(),
            add_ins: Vec::new(),
            books: Vec::new(),
            xti: Vec::new(),
            error: None,
            missing_sheet: None,
            undo: false,
            required: None,
        }
    }

    pub(crate) fn compile(
        current: Option<&Self>,
        bytes: &[u8],
        sheet: usize,
        expression: &str,
    ) -> Result<(Vec<u8>, Option<Box<Self>>)> {
        match parse_cell(expression)? {
            CellFormula::Standalone(tokens) => Ok((tokens, None)),
            CellFormula::Linked(formula) => {
                let mut links = match current {
                    Some(links) => links.clone(),
                    None => Self::new(Catalog::read(bytes)?),
                };
                let tokens = links.encode(sheet, formula)?;
                Ok((tokens, Some(Box::new(links))))
            },
        }
    }

    pub(crate) fn array(
        current: Option<&Self>,
        bytes: &[u8],
        sheet: usize,
        range: crate::formula_metadata::Range,
        expression: &str,
    ) -> Result<(crate::formula_metadata::array::Owner, Box<Self>)> {
        let mut links = match current {
            Some(links) => links.clone(),
            None => Self::new(Catalog::read(bytes)?),
        };
        let owner = links.encode_array(sheet, range, expression)?;
        Ok((owner, Box::new(links)))
    }

    fn encode_array(
        &mut self,
        sheet: usize,
        range: crate::formula_metadata::Range,
        expression: &str,
    ) -> Result<crate::formula_metadata::array::Owner> {
        use crate::formula_expr::{self, Root};
        let mut expr = crate::writer::FormulaTokenizer::compile_edit(expression)?;
        formula_expr::extension::validate(&mut expr)?;
        self.sheet = sheet;
        let result = formula_expr::encode(&expr, Root::Array, self)
            .map_err(|e| Error::InvalidFormula(e.to_string()));
        crate::formula_metadata::array::bound(range, self.checked(result)?)
    }

    fn encode(&mut self, sheet: usize, formula: Expr) -> Result<Vec<u8>> {
        self.sheet = sheet;
        let result = same_sheet::compile_linked(formula, self);
        self.checked(result)
    }

    fn checked<T>(&mut self, result: Result<T>) -> Result<T> {
        if let Some(tab) = self.missing_sheet.take() {
            return Err(Error::InvalidFormula(format!(
                "unknown XLS worksheet '{tab}'"
            )));
        }
        if let Some(reason) = self.error.take() {
            return Err(Error::UnsupportedFeature(reason));
        }
        result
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
        self.link(kind, 0xfffe)
            .map(|i| NameToken::NameX(i, ordinal))
    }

    fn link(&mut self, kind: u16, sheet: u16) -> Option<u16> {
        if self.source.books.is_empty() {
            self.book(INTERNAL);
        }
        let target = [u16::try_from(self.book(kind)).ok()?, sheet, sheet];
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
        u16::try_from(at).ok()
    }

    // A semantic patch retains only the new symbols and their book markers.
    // Never accept raw record bytes from a serialized patch.
    pub(crate) fn additions(&self) -> (bool, serde_json::Value) {
        (
            self.undo,
            serde_json::json!([self.labels, self.add_ins, self.books, self.xti]),
        )
    }

    pub(crate) fn restore(
        bytes: &[u8],
        undo: bool,
        value: &serde_json::Value,
    ) -> Result<Box<Self>> {
        let [labels, add_ins, books, xti] = value.as_array().ok_or_else(stale)?.as_slice() else {
            return Err(stale());
        };
        let names = |v: &serde_json::Value| {
            v.as_array()
                .ok_or_else(stale)?
                .iter()
                .map(|name| name.as_str().map(str::to_owned).ok_or_else(stale))
                .collect::<Result<Vec<_>>>()
        };
        let (labels, add_ins) = (names(labels)?, names(add_ins)?);
        let words = |v: &serde_json::Value| {
            v.as_array()
                .ok_or_else(stale)?
                .iter()
                .map(|word| {
                    word.as_u64()
                        .and_then(|n| u16::try_from(n).ok())
                        .ok_or_else(stale)
                })
                .collect::<Result<Vec<_>>>()
        };
        let books = words(books)?;
        let mut entries = Vec::new();
        for entry in xti.as_array().ok_or_else(stale)? {
            entries.push(<[u16; 3]>::try_from(words(entry)?).map_err(|_| stale())?);
        }
        let xti = entries;
        let mut source = Catalog::read(bytes)?;
        if undo {
            if !source.xti.ends_with(&xti) || !source.books.ends_with(&books) {
                return Err(stale());
            }
            source.xti.truncate(source.xti.len() - xti.len());
            source.books.truncate(source.books.len() - books.len());
        }
        let valid = |n: &str| crate::formula_expr::extension::signature(n).is_some();
        if labels.iter().any(|n| match n.strip_prefix("_xlfn.") {
            Some(function) => !valid(function),
            None => !names::can_be_unresolved(n),
        }) || add_ins
            .iter()
            .any(|n| !crate::formula_expr::extension::toolpak(n))
            || books.iter().any(|&kind| !matches!(kind, INTERNAL | ADD_IN))
            || books.len() > 2
            || xti.iter().any(|&[book, first, last]| {
                let kind = source.books.iter().chain(&books).nth(usize::from(book));
                first != last
                    || !matches!(kind, Some(&INTERNAL | &ADD_IN))
                    || (first != 0xfffe
                        && (kind != Some(&INTERNAL) || usize::from(first) >= source.tabs.len()))
            })
            || (!xti.is_empty() && (source.continued || source.xti.len() + xti.len() > 1370))
        {
            return Err(stale());
        }
        Ok(Box::new(Self {
            source: Arc::new(source),
            sheet: 0,
            labels,
            add_ins,
            books,
            xti,
            error: None,
            missing_sheet: None,
            undo,
            required: None,
        }))
    }

    pub(crate) fn publish(&self, bytes: &mut Vec<u8>) -> Result<()> {
        if self.labels.is_empty() && self.add_ins.is_empty() && self.xti.is_empty() {
            return Ok(());
        }
        let g = Globals::parse(bytes)?;
        // Work backwards through globals. A splice leaves earlier offsets intact.
        let replace = |bytes: &mut Vec<u8>, end: usize, old: &[u8], new: &[u8]| {
            let (from, to) = if self.undo { (new, old) } else { (old, new) };
            let at = end.checked_sub(from.len()).ok_or_else(stale)?;
            if bytes.get(at..end) != Some(from) {
                return Err(stale());
            }
            stream::splice(bytes, at, end, to)
        };
        let mut labels = Vec::new();
        for name in &self.labels {
            let (count, text) = names::name_bytes(name).map_err(|_| stale())?;
            let mut p = vec![0; 14];
            p[3] = count;
            p.extend(text);
            // Excel binds undeclared operands to ordinary workbook labels
            // with an empty definition. Only future functions are procedures.
            if name.starts_with("_xlfn.") {
                p[0] = 0x0b;
                p[4] = 2;
                p.extend([0x1c, 0x1d]); // #NAME?
            }
            labels.extend(stream::record(stream::LBL, &p)?);
        }
        if !labels.is_empty() {
            let at =
                names::append_position(&g).map_err(|e| Error::InvalidFormula(e.to_string()))?;
            replace(bytes, at, &[], &labels)?;
        }
        let mut external = Vec::new();
        for name in &self.add_ins {
            let mut p = vec![0; 6];
            p.extend([name.len() as u8, 0]);
            p.extend(name.as_bytes());
            p.extend([2, 0, 0x1c, 0x17]);
            external.extend(stream::record(EXTERN_NAME, &p)?);
        }
        if !self.xti.is_empty() {
            let mut records = Vec::new();
            for &kind in &self.books {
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
            let end = match g.first(stream::EXTERN_SHEET) {
                Some(i) => g.records[i].end,
                None => names::first_link_position(&g)
                    .map_err(|e| Error::InvalidFormula(e.to_string()))?,
            };
            let mut old = Vec::new();
            if !self.source.xti.is_empty() {
                data.truncate(2 + 6 * self.source.xti.len());
                data[..2].copy_from_slice(&(self.source.xti.len() as u16).to_le_bytes());
                old = stream::record(stream::EXTERN_SHEET, &data)?;
            }
            replace(bytes, end, &old, &records)?;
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
            replace(bytes, end, &[], &external)?;
        }
        Ok(())
    }
}

fn stale() -> Error {
    Error::PatchConflict {
        operation: "edit cells",
        reason: "the formula links differ from their expected records",
    }
}

fn same_name(left: &str, right: &str) -> bool {
    if left.is_ascii() && right.is_ascii() {
        left.eq_ignore_ascii_case(right)
    } else {
        crate::defined_names::unicode_name_eq(left, right)
    }
}

fn intern(names: &mut Vec<String>, name: &str, base: usize) -> Option<u16> {
    let index = names
        .iter()
        .position(|n| same_name(n, name))
        .unwrap_or_else(|| {
            names.push(name.to_owned());
            names.len() - 1
        });
    u16::try_from(base + index + 1).ok()
}

impl EncodeContext for CellLinks {
    fn ixti(&mut self, scope: &SheetScope) -> Option<u16> {
        match scope {
            SheetScope::Sheet(tab) => {
                let Some(index) = self
                    .source
                    .tabs
                    .iter()
                    .position(|s| crate::sheet_name::equivalent(s, tab))
                else {
                    self.missing_sheet = Some(tab.clone());
                    return None;
                };
                self.link(INTERNAL, u16::try_from(index).ok()?)
            },
            SheetScope::External { book, first, .. } => {
                self.error = Some(format!(
                    "XLS formula cannot link to external workbook [{book}]{}",
                    first.as_deref().unwrap_or_default()
                ));
                None
            },
            SheetScope::Span(first, last) => {
                self.error = Some(format!(
                    "XLS formula cannot reference the sheet span '{first}:{last}'"
                ));
                None
            },
            SheetScope::Deleted | SheetScope::Local => None,
        }
    }

    fn name(&mut self, name: &NameRef) -> Option<NameToken> {
        if matches!(name.scope, SheetScope::External { .. }) {
            self.ixti(&name.scope)?;
            return None;
        }
        let current = NameScope::Sheet(self.sheet);
        let table = &self.source.names;
        let binding = match &name.scope {
            SheetScope::Local => table.lookup_biff(&name.name, current, true),
            SheetScope::Sheet(tab) => self
                .source
                .tabs
                .iter()
                .position(|s| crate::sheet_name::equivalent(s, tab))
                .and_then(|i| table.lookup_biff(&name.name, NameScope::Sheet(i), true)),
            _ => None,
        };
        // Failed lookup can also mean duplicate declarations. Never
        // hide an ambiguous operand by creating another declaration.
        if binding.is_none()
            && name.scope == SheetScope::Local
            && self.required.is_none()
            && names::can_be_unresolved(&name.name)
            && !table.entries().iter().any(|b| {
                (b.scope == current || b.scope == NameScope::Workbook)
                    && same_name(&b.spelling, &name.name)
            })
        {
            let ordinal = intern(&mut self.labels, &name.name, table.entries().len())?;
            return Some(NameToken::Name(ordinal));
        }
        // A workbook name is read back unqualified. Do not change its
        // binding to an identically spelled name on the formula's sheet.
        let Some(binding) = binding
            .filter(|b| {
                b.scope != NameScope::Workbook
                    || table.lookup_biff(&name.name, current, true) == Some(b)
            })
            .filter(|b| !b.kind.is_procedure())
        else {
            self.error = Some(format!("unknown XLS defined name '{}'", name.name));
            return None;
        };
        if let Some(required) = &mut self.required {
            required.push(binding.ordinal);
        }
        let ordinal = u16::try_from(binding.ordinal + 1).ok()?;
        if binding.scope != NameScope::Workbook && matches!(name.scope, SheetScope::Sheet(_)) {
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
                intern(&mut self.labels, &name, self.source.names.entries().len())?
            };
            Some(NameToken::Name(ordinal))
        }
    }
}

enum CellFormula {
    Standalone(Vec<u8>),
    Linked(Expr),
}

fn parse_cell(expression: &str) -> Result<CellFormula> {
    let expr = crate::writer::FormulaTokenizer::compile_edit(expression)?;
    match same_sheet::standalone(&expr, None) {
        Ok(tokens)
            if tokens.is_empty() || tokens.len() > crate::cell_values::MAX_FORMULA_TOKEN_BYTES =>
        {
            Err(Error::InvalidFormula(
                "the formula token length exceeds the BIFF8 record limit".into(),
            ))
        },
        Ok(tokens) => Ok(CellFormula::Standalone(tokens)),
        Err(_) => Ok(CellFormula::Linked(expr)),
    }
}

/// Checks formulas against a fresh workbook's sheet and name directories.
/// Only declarations accepted by the caller can be used in a cell.
pub struct FormulaReplay {
    links: CellLinks,
    declared: Vec<Option<bool>>,
}

impl FormulaReplay {
    /// Pass all entries from `defined_name_records()` in record order.
    /// Their zero-based indices are passed to the declaration check.
    pub fn new(tabs: &[crate::SheetMetadata], names: &[crate::DefinedName]) -> Self {
        let mut source = Catalog::default();
        source
            .tabs
            .extend(tabs.iter().map(|tab| tab.name().to_owned()));
        for (i, name) in names.iter().enumerate() {
            source.names.push_binding(name.binding(i));
        }
        let mut links = CellLinks::new(source);
        links.required = Some(Vec::new());
        Self {
            links,
            declared: vec![None; names.len()],
        }
    }

    /// Whether this replay has reserved the declaration at this ordinal.
    pub fn declared(&self, ordinal: usize) -> bool {
        self.declared.get(ordinal) == Some(&Some(true))
    }

    /// Whether an expression can be replayed without any workbook operands.
    #[must_use]
    pub fn standalone(formula: &str) -> bool {
        matches!(parse_cell(formula), Ok(CellFormula::Standalone(_)))
    }

    /// Check whether a formula can be set independently at the given tab.
    /// The callback reserves each declaration at most once for this replay.
    /// On failure, the caller can retain the cached result instead.
    pub fn accepts(
        &mut self,
        sheet: usize,
        formula: &str,
        cell: &crate::Cell,
        available: &mut dyn FnMut(usize) -> bool,
    ) -> bool {
        if !cell.is_array_formula()
            && let Some(r) = cell.rendered_formula()
            && r.display() == formula
        {
            if r.local {
                return true;
            }
            // A shared template can use the same omitted name in thousands
            // of cells. Only the first operand is safe to test ahead of time.
            if let Some(n) = r.first_name
                && self.declared.get(n.get() as usize - 1) == Some(&Some(false))
            {
                return false;
            }
        }
        let links = &mut self.links;
        let lengths = (
            links.labels.len(),
            links.add_ins.len(),
            links.books.len(),
            links.xti.len(),
        );
        if let Some(required) = &mut links.required {
            required.clear();
        }
        let accepted = if let Some(owner) = cell.array_formula() {
            links.encode_array(sheet, owner.range(), formula).is_ok()
        } else {
            match parse_cell(formula) {
                Ok(CellFormula::Standalone(_)) => return true,
                Ok(CellFormula::Linked(expr)) => links.encode(sheet, expr).is_ok(),
                Err(_) => return false,
            }
        };
        if accepted
            && original_names_match(links, cell)
            && links
                .required
                .iter()
                .flatten()
                .all(|&n| *self.declared[n].get_or_insert_with(|| available(n)))
        {
            return true;
        }
        links.labels.truncate(lengths.0);
        links.add_ins.truncate(lengths.1);
        links.books.truncate(lengths.2);
        links.xti.truncate(lengths.3);
        false
    }

    /// Whether a reference needs the sheet catalog before the cells.
    pub fn references_sheets(&self) -> bool {
        self.links.xti.iter().any(|entry| entry[1] != 0xfffe)
    }
}

/// A bare PtgName can point past a local declaration to the workbook
/// declaration. Replaying just its spelling would silently change the value.
fn original_names_match(links: &CellLinks, cell: &crate::Cell) -> bool {
    let names = &links.source.names;
    let current = NameScope::Sheet(links.sheet);
    if !links
        .required
        .iter()
        .flatten()
        .any(|&i| names.entries()[i].scope == current)
    {
        return true;
    }
    let Some(tokens) = cell
        .array_formula()
        .map(|a| a.tokens())
        .or_else(|| cell.expression_tokens())
    else {
        return false;
    };
    let mut matches = true;
    crate::formula_metadata::visit_formula_names(tokens, 0x0006, &mut |xti, n, _| {
        if xti.is_none()
            && let Some(binding) = names.indexed((n as usize).wrapping_sub(1))
            && !binding.kind.is_procedure()
        {
            matches &= names.lookup_biff(&binding.spelling, current, true) == Some(binding);
        }
    })
    .is_ok()
        && matches
}
