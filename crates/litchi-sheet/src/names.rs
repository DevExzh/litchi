//! Workbook name tables. Binary formulas select a declaration by ordinal;
//! formula text selects the same declaration by spelling and lexical scope.
use crate::formula::{Expr, Function, NameRef, SheetScope};
use std::collections::{HashMap, HashSet};
/// The scope of a defined name.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum NameScope {
    Workbook,
    /// A sheet, by zero-based tab index.
    Sheet(usize),
}

/// A built-in defined name.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum BuiltinName {
    ConsolidateArea,
    AutoOpen,
    AutoClose,
    Extract,
    Database,
    Criteria,
    PrintArea,
    PrintTitles,
    Recorder,
    DataForm,
    AutoActivate,
    AutoDeactivate,
    SheetTitle,
    FilterDatabase,
}

impl BuiltinName {
    pub const ALL: [Self; 14] = [
        Self::ConsolidateArea,
        Self::AutoOpen,
        Self::AutoClose,
        Self::Extract,
        Self::Database,
        Self::Criteria,
        Self::PrintArea,
        Self::PrintTitles,
        Self::Recorder,
        Self::DataForm,
        Self::AutoActivate,
        Self::AutoDeactivate,
        Self::SheetTitle,
        Self::FilterDatabase,
    ];

    /// The bare name, as BIFF8 shows it and SpreadsheetML prefixes with
    /// `_xlnm.`.
    pub const fn name(self) -> &'static str {
        match self {
            Self::ConsolidateArea => "Consolidate_Area",
            Self::AutoOpen => "Auto_Open",
            Self::AutoClose => "Auto_Close",
            Self::Extract => "Extract",
            Self::Database => "Database",
            Self::Criteria => "Criteria",
            Self::PrintArea => "Print_Area",
            Self::PrintTitles => "Print_Titles",
            Self::Recorder => "Recorder",
            Self::DataForm => "Data_Form",
            Self::AutoActivate => "Auto_Activate",
            Self::AutoDeactivate => "Auto_Deactivate",
            Self::SheetTitle => "Sheet_Title",
            Self::FilterDatabase => "_FilterDatabase",
        }
    }

    pub fn from_name(name: &str) -> Option<Self> {
        let bare = name
            .split_once('.')
            .filter(|(prefix, _)| prefix.eq_ignore_ascii_case("_xlnm"))
            .map_or(name, |(_, bare)| bare);
        Self::ALL
            .into_iter()
            .find(|builtin| builtin.name().eq_ignore_ascii_case(bare))
    }
}

impl NameScope {
    pub fn from_sheet(sheet: Option<usize>) -> Self {
        sheet.map_or(Self::Workbook, Self::Sheet)
    }

    /// SpreadsheetML evaluates a workbook definition's unqualified operands
    /// from the first sheet. A sheet-scoped definition uses its own sheet.
    pub fn formula_sheet(self) -> usize {
        match self {
            Self::Workbook => 0,
            Self::Sheet(i) => i,
        }
    }
}

/// Excel procedure and function flags are independent of a name's spelling.
/// A procedure cannot safely be published as an ordinary value definition.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct NameKind {
    pub function: bool,
    pub vb_procedure: bool,
    pub xlm: bool,
}

impl NameKind {
    pub fn is_procedure(self) -> bool {
        self.function || self.vb_procedure || self.xlm
    }
}

/// One declaration. Ordinals and sheet indices are zero-based in this model.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct NameBinding {
    pub ordinal: usize,
    pub scope: NameScope,
    pub builtin: Option<BuiltinName>,
    pub spelling: String,
    pub hidden: bool,
    pub kind: NameKind,
}

impl NameBinding {
    pub fn new(
        ordinal: usize,
        scope: NameScope,
        builtin: Option<BuiltinName>,
        spelling: String,
    ) -> Self {
        Self {
            ordinal,
            scope,
            builtin,
            spelling,
            hidden: false,
            kind: NameKind::default(),
        }
    }

    pub fn from_xml(ordinal: usize, scope: NameScope, spelling: &str) -> Self {
        let builtin = spelling
            .split_once('.')
            .filter(|(prefix, _)| prefix.eq_ignore_ascii_case("_xlnm"))
            .and_then(|(_, bare)| BuiltinName::from_name(bare));
        Self::new(
            ordinal,
            scope,
            builtin,
            builtin.map_or_else(|| spelling.to_owned(), |b| b.name().to_owned()),
        )
    }

    fn key(&self) -> NameKey {
        self.builtin.map_or_else(
            || NameKey::User(self.spelling.to_lowercase()),
            NameKey::Builtin,
        )
    }

    /// Compare declaration identities, independently of their position and body.
    pub fn same_identity(&self, other: &Self) -> bool {
        self.scope == other.scope && self.key() == other.key()
    }

    pub fn formula_spelling(&self) -> String {
        self.builtin
            .map_or_else(|| self.spelling.clone(), |b| format!("_xlnm.{}", b.name()))
    }
}

#[derive(Clone, Debug, PartialEq, Eq, Hash)]
enum NameKey {
    User(String),
    Builtin(BuiltinName),
}

/// The spelling convention used by a formula's source.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum NameSyntax {
    /// Built-ins use the reserved `_xlnm.` prefix.
    SpreadsheetMl,
    /// Native Lbl formulas also accept bare built-in names.
    Biff,
}

/// An ordered table and its scope-sensitive, case-insensitive text index.
/// Duplicate spellings in the same scope cannot be resolved by text.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct NameTable {
    entries: Vec<NameBinding>,
    by_scope: HashMap<NameScope, HashMap<NameKey, Option<usize>>>,
}

impl NameTable {
    pub fn push(
        &mut self,
        scope: NameScope,
        builtin: Option<BuiltinName>,
        spelling: String,
    ) -> usize {
        self.push_binding(NameBinding::new(
            self.entries.len(),
            scope,
            builtin,
            spelling,
        ))
    }

    /// Append a declaration to this catalog, assigning its destination ordinal.
    pub fn push_binding(&mut self, mut entry: NameBinding) -> usize {
        let ordinal = self.entries.len();
        entry.ordinal = ordinal;
        let scope = entry.scope;
        self.by_scope
            .entry(scope)
            .or_default()
            .entry(entry.key())
            .and_modify(|v| *v = None)
            .or_insert(Some(ordinal));
        self.entries.push(entry);
        ordinal
    }

    /// Build a read-only BIFF catalog. Legacy lookup uses the last declaration
    /// for a duplicate spelling, while compilation requires a unique operand.
    pub fn biff_catalog(bindings: impl IntoIterator<Item = NameBinding>) -> Self {
        let mut table = Self::default();
        for mut binding in bindings {
            binding.ordinal = table.entries.len();
            table
                .by_scope
                .entry(binding.scope)
                .or_default()
                .insert(binding.key(), Some(binding.ordinal));
            table.entries.push(binding);
        }
        table
    }

    /// Append a new workbook operand if the unqualified name is not in this
    /// directory yet. Preserve the original spelling and ordinal on reuse.
    pub fn intern_user(&mut self, spelling: &str) -> Option<usize> {
        let key = NameKey::User(spelling.to_lowercase());
        if let Some(index) = self
            .by_scope
            .get(&NameScope::Workbook)
            .and_then(|map| map.get(&key))
        {
            return *index;
        }
        Some(self.push(NameScope::Workbook, None, spelling.into()))
    }

    pub fn unique(&self, ordinal: usize) -> bool {
        self.indexed(ordinal).is_some_and(|b| {
            self.by_scope.get(&b.scope).and_then(|m| m.get(&b.key())) == Some(&Some(ordinal))
        })
    }

    pub fn builtin(&self, builtin: BuiltinName, scope: NameScope) -> Option<&NameBinding> {
        self.find(scope, false, &NameKey::Builtin(builtin), None)
    }

    /// Look up a declaration by scope and by user or built-in identity.
    pub fn declaration(&self, entry: &NameBinding) -> Option<&NameBinding> {
        self.find(entry.scope, false, &entry.key(), None)
    }

    /// Match the declaration after mapping its sheet to this catalog.
    /// A bare user spelling cannot substitute for a built-in, and procedure
    /// flags are part of the dependency even when the body bytes match.
    pub fn equivalent(&self, source: &NameBinding, scope: NameScope) -> Option<&NameBinding> {
        self.find(scope, false, &source.key(), None)
            .filter(|entry| entry.kind == source.kind)
    }

    pub fn entries(&self) -> &[NameBinding] {
        &self.entries
    }
    pub fn indexed(&self, ordinal: usize) -> Option<&NameBinding> {
        self.entries.get(ordinal)
    }

    /// Register an operand spelling for an already indexed declaration. Binary
    /// converters reserve these spellings before rendering any source formula.
    /// No declaration is added and subsequent ordinals retain their positions.
    pub fn bind_indexed_operand(&mut self, spelling: &str, ordinal: usize) -> bool {
        if self.indexed(ordinal).is_none() {
            return false;
        }
        let names = self.by_scope.entry(NameScope::Workbook).or_default();
        if let std::collections::hash_map::Entry::Vacant(slot) =
            names.entry(NameKey::User(spelling.to_lowercase()))
        {
            slot.insert(Some(ordinal));
            return true;
        }
        false
    }

    pub fn lookup(
        &self,
        spelling: &str,
        scope: NameScope,
        allow_global: bool,
    ) -> Option<&NameBinding> {
        let builtin = spelling
            .split_once('.')
            .filter(|(prefix, _)| prefix.eq_ignore_ascii_case("_xlnm"))
            .and_then(|(_, bare)| BuiltinName::from_name(bare));
        let key = builtin.map_or_else(|| NameKey::User(spelling.to_lowercase()), NameKey::Builtin);
        self.find(scope, allow_global, &key, None)
    }

    /// Bind a formula operand. A sheet qualifier selects that specific
    /// scope. Unqualified operands can fall back to the workbook.
    pub fn resolve(
        &self,
        operand: &NameRef,
        current: NameScope,
        sheet_index: impl FnOnce(&str) -> Option<usize>,
        syntax: NameSyntax,
    ) -> Option<&NameBinding> {
        let (scope, global) = match &operand.scope {
            SheetScope::Local => (current, true),
            SheetScope::Sheet(sheet) => (NameScope::Sheet(sheet_index(sheet)?), false),
            _ => return None,
        };
        match syntax {
            NameSyntax::SpreadsheetMl => self.lookup(&operand.name, scope, global),
            NameSyntax::Biff => self.lookup_biff(&operand.name, scope, global),
        }
    }

    /// Resolve one node visited by an expression walker. A named call can
    /// refer to a workbook function as well as to a native Excel function.
    pub fn node_binding(
        &self,
        node: &Expr,
        current: NameScope,
        sheet_index: impl FnOnce(&str) -> Option<usize>,
    ) -> Option<&NameBinding> {
        match node {
            Expr::Name(operand) | Expr::Call(Function::Custom(operand), _) => {
                self.resolve(operand, current, sheet_index, NameSyntax::SpreadsheetMl)
            },
            // An unqualified native call is a function token. PtgName
            // operands and explicitly qualified calls remain name operands.
            Expr::Call(Function::Named(spelling), _)
                if crate::formula::functions::biff12_by_name(spelling).is_none() =>
            {
                self.lookup(spelling, current, true)
            },
            _ => None,
        }
    }

    /// Compare the binding of every name operand in unchanged formula text.
    /// Surviving declarations may move to another ordinal. A scope, built-in
    /// or kind change is observable even when both declarations spell alike.
    pub fn changes_formula(
        &self,
        after: &Self,
        formula: &str,
        from: NameScope,
        to: NameScope,
        sheet_index: impl Fn(&str) -> Option<usize> + Copy,
    ) -> bool {
        let Ok(expr) = crate::formula::text::parse(formula) else {
            // Conservatively protect spellings whose binding is uncertain.
            return [(self, after), (after, self)].into_iter().any(|(a, b)| {
                a.entries().iter().any(|entry| {
                    (from != to || b.equivalent(entry, entry.scope).is_none())
                        && mentions(formula, &entry.formula_spelling())
                })
            });
        };
        let mut differs = false;
        expr.walk(&mut |node| {
            let old = self.node_binding(node, from, sheet_index);
            let new = after.node_binding(node, to, sheet_index);
            differs |= match (old, new) {
                (Some(a), Some(b)) => !a.same_identity(b) || a.kind != b.kind,
                (None, None) => false,
                _ => true,
            };
        });
        differs
    }

    /// PtgName is interoperable for a workbook declaration. Excel-compatible
    /// readers can evaluate the same ordinal naming a sheet-local BrtName as
    /// #NAME?, even on the declaring tab. Keep the declaration, and report
    /// each consumer of that operand or an alias that depends on it.
    pub fn unavailable_xlsb_operands(
        &self,
        dependencies: &[Vec<usize>],
        missing: impl IntoIterator<Item = usize>,
    ) -> HashSet<usize> {
        unavailable_names(
            dependencies,
            missing.into_iter().chain(
                self.entries
                    .iter()
                    .filter(|b| matches!(b.scope, NameScope::Sheet(_)))
                    .map(|b| b.ordinal),
            ),
        )
    }

    /// BIFF8 authoring accepts the stored Lbl spelling. A user Lbl can
    /// literally be named _xlnm.Print_Area alongside the built-in Print_Area.
    pub fn lookup_biff(
        &self,
        spelling: &str,
        scope: NameScope,
        allow_global: bool,
    ) -> Option<&NameBinding> {
        self.find(
            scope,
            allow_global,
            &NameKey::User(spelling.to_lowercase()),
            BuiltinName::from_name(spelling).map(NameKey::Builtin),
        )
    }
    fn find(
        &self,
        scope: NameScope,
        allow_global: bool,
        key: &NameKey,
        fallback: Option<NameKey>,
    ) -> Option<&NameBinding> {
        // The bare BIFF spelling is only a compatibility fallback. A local
        // built-in must not hide a workbook user name with that spelling.
        let visible = |key: &NameKey| {
            let at = |s| self.by_scope.get(&s).and_then(|names| names.get(key));
            at(scope).or_else(|| {
                if allow_global {
                    at(NameScope::Workbook)
                } else {
                    None
                }
            })
        };
        let ordinal = visible(key).or_else(|| fallback.as_ref().and_then(visible))?;
        self.indexed((*ordinal)?)
    }
}

/// How an indexed reference is published as formula text.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum NameUse {
    Formula,
    Chart,
}

#[derive(Debug, Clone)]
pub struct ProjectedName {
    pub declaration: String,
    reference: String,
    indexed_operand: bool,
    filter_alias: bool,
    pub alias_sheet: Option<usize>,
    unavailable: bool,
    omitted: bool,
}
impl ProjectedName {
    /// A compiler-only spelling for this declaration's exact target ordinal.
    pub fn indexed_operand(&self) -> Option<&str> {
        self.indexed_operand.then_some(&self.reference)
    }

    /// An ordinary name carrying a hidden filter's range for formula consumers.
    pub fn filter_alias(&self) -> Option<&str> {
        self.filter_alias.then_some(&self.reference)
    }

    pub fn alias_name(&self) -> Option<&str> {
        self.alias_sheet.map(|_| self.reference.as_str())
    }
}

/// Representation used when publishing an indexed source name operand.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum NameOutput {
    /// Keep native spellings for another text format.
    Native,
    /// Use a live worksheet alias when a workbook name is shadowed.
    SpreadsheetMl,
    /// Compile a shadowed workbook reference directly to its binary ordinal.
    Xlsb,
    /// Compile a shadowed workbook reference directly to its BIFF8 ordinal.
    Xls,
}

/// SpreadsheetML spelling of each original ordinal and any live alias
/// needed to address a shadowed workbook declaration from worksheet cells.
#[derive(Debug, Clone, Default)]
pub struct NameProjection {
    table: NameTable,
    sheets: Vec<String>,
    projected: Vec<ProjectedName>,
}

impl NameProjection {
    pub fn new(table: NameTable, sheets: Vec<String>, grids: &[usize], output: NameOutput) -> Self {
        let excel = output != NameOutput::Native;
        let mut taken: HashSet<_> = table
            .entries
            .iter()
            .flat_map(|b| {
                [
                    b.spelling.to_lowercase(),
                    b.formula_spelling().to_lowercase(),
                ]
            })
            .collect();
        let mut empty = 0;
        let mut filters = 0;
        let mut projected = Vec::with_capacity(table.entries.len());
        for b in &table.entries {
            let mut declaration = b.spelling.clone();
            if b.builtin.is_none() && declaration.is_empty() {
                loop {
                    empty += 1;
                    declaration = format!("_EmptyName{empty}");
                    if taken.insert(declaration.to_lowercase()) {
                        break;
                    }
                }
            } else if excel
                && b.builtin.is_none()
                && let Some((prefix, bare)) = b.spelling.split_once('.')
                && prefix.eq_ignore_ascii_case("_xlnm")
                && BuiltinName::from_name(bare).is_some()
            {
                let stem = format!("_User_{bare}");
                declaration.clone_from(&stem);
                let mut suffix = 1;
                while !taken.insert(declaration.to_lowercase()) {
                    suffix += 1;
                    declaration = format!("{stem}_{suffix}");
                }
            }
            if excel && b.builtin.is_none() && !is_valid(&declaration) {
                let mut safe = String::from("_");
                safe.extend(declaration.chars().map(|c| {
                    if c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '?') {
                        c
                    } else {
                        '_'
                    }
                }));
                while !taken.insert(safe.to_lowercase()) {
                    safe.push('_');
                }
                declaration = safe;
            }
            // Hidden filter names are reserved for AutoFilter metadata by
            // SpreadsheetML readers. Their formulas need a separate range.
            let filter_alias = output == NameOutput::SpreadsheetMl
                && b.hidden
                && b.builtin == Some(BuiltinName::FilterDatabase);
            let reference = if filter_alias {
                loop {
                    filters += 1;
                    let candidate = format!("_FilterRange{filters}");
                    if taken.insert(candidate.to_lowercase()) {
                        break candidate;
                    }
                }
            } else if excel && b.builtin.is_some() {
                b.formula_spelling()
            } else {
                declaration.clone()
            };
            projected.push(ProjectedName {
                declaration,
                reference,
                alias_sheet: None,
                indexed_operand: false,
                filter_alias,
                unavailable: false,
                omitted: false,
            });
        }
        if excel {
            let mut shadows: HashMap<String, HashSet<usize>> = HashMap::new();
            for (b, p) in table.entries.iter().zip(&projected) {
                if let NameScope::Sheet(sheet) = b.scope {
                    shadows
                        .entry(p.reference.to_lowercase())
                        .or_default()
                        .insert(sheet);
                }
            }
            let mut next = 0;
            for (b, p) in table.entries.iter().zip(&mut projected) {
                if b.scope != NameScope::Workbook {
                    continue;
                }
                let Some(local) = shadows.get(&p.reference.to_lowercase()) else {
                    continue;
                };
                if matches!(output, NameOutput::Xlsb | NameOutput::Xls) {
                    p.indexed_operand = true;
                } else {
                    p.alias_sheet = grids.iter().copied().find(|i| !local.contains(i));
                    if p.alias_sheet.is_none() && b.builtin.is_some() {
                        p.unavailable = true;
                        continue;
                    }
                }
                loop {
                    next += 1;
                    p.reference = format!("_Workbook_Name{next}");
                    if taken.insert(p.reference.to_lowercase()) {
                        break;
                    }
                }
                if p.alias_sheet.is_none() && !p.indexed_operand {
                    p.declaration.clone_from(&p.reference);
                }
            }
        }
        Self {
            table,
            sheets,
            projected,
        }
    }
    pub fn table(&self) -> &NameTable {
        &self.table
    }

    pub fn declaration(&self, ordinal: usize) -> Option<&ProjectedName> {
        self.projected.get(ordinal)
    }

    pub fn reference(&self, ordinal: usize, surface: NameUse, qualify: bool) -> Option<NameRef> {
        let b = self.table.indexed(ordinal)?;
        let p = self.declaration(ordinal)?;
        if p.omitted {
            return None;
        }
        if surface == NameUse::Chart {
            // Chart series use workbook names. A worksheet alias is parsed
            // as a cell-range reference by chart readers.
            if b.scope != NameScope::Workbook {
                return None;
            }
            if let Some(alias) = p.filter_alias() {
                return Some(NameRef {
                    scope: SheetScope::Local,
                    name: alias.into(),
                });
            }
            return Some(NameRef {
                scope: SheetScope::Local,
                name: b
                    .builtin
                    .map_or_else(|| p.declaration.clone(), |_| b.formula_spelling()),
            });
        }
        if p.unavailable {
            return None;
        }
        let scope = p.alias_sheet.map(NameScope::Sheet).unwrap_or(b.scope);
        let scope = match scope {
            NameScope::Sheet(i) if qualify => SheetScope::Sheet(self.sheets.get(i)?.clone()),
            _ => SheetScope::Local,
        };
        Some(NameRef {
            scope,
            name: p.reference.clone(),
        })
    }

    /// Suppress references to a definition whose body cannot be published.
    pub fn omit(&mut self, ordinal: usize) {
        if let Some(p) = self.projected.get_mut(ordinal) {
            p.omitted = true;
        }
    }
}

/// Ordinals whose values depend on an unavailable declaration. Forward
/// references and cycles are allowed. Each edge is visited at most once.
pub fn unavailable_names(
    dependencies: &[Vec<usize>],
    initially: impl IntoIterator<Item = usize>,
) -> HashSet<usize> {
    let mut unavailable: HashSet<_> = initially.into_iter().collect();
    let mut dependents = vec![Vec::new(); dependencies.len()];
    for (owner, refs) in dependencies.iter().enumerate() {
        for &index in refs {
            if let Some(users) = dependents.get_mut(index) {
                users.push(owner);
            } else {
                unavailable.insert(owner);
            }
        }
    }
    let mut pending = unavailable.iter().copied().collect::<Vec<_>>();
    while let Some(i) = pending.pop() {
        if let Some(users) = dependents.get(i) {
            for &user in users {
                if unavailable.insert(user) {
                    pending.push(user);
                }
            }
        }
    }
    unavailable
}

fn mentions(text: &str, name: &str) -> bool {
    if name.is_empty() {
        return false;
    }
    if text.is_ascii() && name.is_ascii() {
        text.as_bytes()
            .windows(name.len())
            .any(|s| s.eq_ignore_ascii_case(name.as_bytes()))
    } else {
        text.to_lowercase().contains(&name.to_lowercase())
    }
}

/// Whether `name` is a valid SpreadsheetML defined name: a letter,
/// underscore or backslash, then letters, digits, `_`, `.`, `\` or `?`,
/// and no reading as a cell reference, an R1C1 reference or a boolean.
fn is_valid(name: &str) -> bool {
    let mut chars = name.chars();
    let Some(first) = chars.next() else {
        return false;
    };
    if !(first.is_alphabetic() || first == '_' || first == '\\') {
        return false;
    }
    if !chars.all(|c| c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '?')) {
        return false;
    }
    let upper = name.to_ascii_uppercase();
    if matches!(upper.as_str(), "TRUE" | "FALSE" | "R" | "C") {
        return false;
    }
    if crate::formula::text::parse_range(name).is_some() {
        return false;
    }
    let r1c1 = upper
        .strip_prefix('R')
        .is_some_and(|rest| rest.chars().all(|c| c.is_ascii_digit() || c == 'C'))
        || upper
            .strip_prefix('C')
            .is_some_and(|rest| rest.chars().all(|c| c.is_ascii_digit()));
    !r1c1
}

/// Split a `c:pivotSource` name into its optional sheet qualifier and the
/// pivot-table name, stripping any `[workbook]` prefix and sheet quoting.
#[doc(hidden)]
pub fn split_pivot_source_name(name: &str) -> (Option<String>, String) {
    let Some(bang) = name.rfind('!') else {
        return (None, name.to_string());
    };
    let mut sheet = &name[..bang];
    if let Some(rest) = sheet.strip_prefix('[')
        && let Some(end) = rest.find(']')
    {
        sheet = &rest[end + 1..];
    }
    (
        Some(unquote_sheet_name(sheet)),
        name[bang + 1..].to_string(),
    )
}

fn unquote_sheet_name(sheet: &str) -> String {
    if sheet.len() >= 2 && sheet.starts_with('\'') && sheet.ends_with('\'') {
        sheet[1..sheet.len() - 1].replace("''", "'")
    } else {
        sheet.to_string()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn pivot_source_uses_the_last_separator_and_unquotes_only_the_sheet() {
        assert_eq!(
            split_pivot_source_name("[Book]'O''Brien! West'!Sales"),
            (Some("O'Brien! West".into()), "Sales".into())
        );
        assert_eq!(split_pivot_source_name("Sales"), (None, "Sales".into()));
    }

    #[test]
    fn names_follow_the_grammar() {
        for valid in ["Total", "_x", "Sales.2024", "\\path", "Tax_Rate"] {
            assert!(is_valid(valid), "{valid}");
        }
        for invalid in ["A1", "TAX2024", "R1C1", "R", "1abc", "my name", "TRUE", ""] {
            assert!(!is_valid(invalid), "{invalid}");
        }
    }
}
