//! Find the table columns that structured references name.

use crate::sheet::key;
use litchi_sheet::{Cell as Address, Rect};
use std::cell::{Cell, RefCell};
use std::collections::HashMap;

/// Where a formula stands, for a reference that omits the table name.
#[derive(Clone, Copy)]
enum Place {
    Elsewhere,
    Cell(usize, Address),
    Table(usize),
}

/// One table and which of its columns formulas name.
struct Table {
    uri: String,
    id: u32,
    sheet: usize,
    area: Rect,
    columns: HashMap<String, usize>,
    used: RefCell<Vec<bool>>,
}

/// The column names of tables, collected so that one scan serves them all.
pub(crate) struct ColumnUse {
    tables: Vec<Table>,
    names: HashMap<String, usize>,
    place: Cell<Place>,
    /// The formulas being read, for the message when that fails.
    reading: RefCell<String>,
}

impl ColumnUse {
    #[cold]
    pub(crate) fn new() -> Self {
        Self {
            tables: Vec::new(),
            names: HashMap::new(),
            place: Cell::new(Place::Elsewhere),
            reading: RefCell::new("the workbook".to_owned()),
        }
    }

    #[cold]
    pub(crate) fn push(
        &mut self,
        uri: &str,
        id: u32,
        sheet: usize,
        name: &str,
        area: Rect,
        columns: &[String],
    ) {
        self.names.insert(key(name).into(), self.tables.len());
        self.tables.push(Table {
            uri: uri.to_ascii_lowercase(),
            id,
            sheet,
            area,
            columns: columns
                .iter()
                .enumerate()
                .map(|(i, name)| (key(name).into(), i))
                .collect(),
            used: RefCell::new(vec![false; columns.len()]),
        });
    }

    /// The use of each column, in the order of the tables.
    pub(crate) fn into_used(self) -> impl Iterator<Item = Vec<bool>> {
        self.tables.into_iter().map(|table| table.used.into_inner())
    }

    pub(crate) fn unreadable(&self, error: &crate::Error) -> crate::Error {
        crate::Error::UnreadableFormulas {
            place: self.reading.borrow().clone(),
            reason: error.to_string(),
        }
    }

    /// The formulas that are read next stand outside a table.
    pub(super) fn enter(&self, what: &str, place: &str) {
        self.place.set(Place::Elsewhere);
        let mut reading = self.reading.borrow_mut();
        reading.clear();
        reading.push_str(what);
        reading.push_str(place);
    }

    pub(super) fn enter_cell(&self, sheet: usize, at: Address) {
        self.place.set(Place::Cell(sheet, at));
    }

    pub(super) fn enter_part(&self, uri: &str) {
        self.enter("", uri);
        let uri = uri.to_ascii_lowercase();
        if let Some(i) = self.tables.iter().position(|table| table.uri == uri) {
            self.place.set(Place::Table(i));
        }
    }

    /// The table that holds the formula, for a reference without its name.
    fn own(&self) -> Option<usize> {
        match self.place.get() {
            Place::Elsewhere => None,
            Place::Cell(sheet, at) => self
                .tables
                .iter()
                .position(|table| table.sheet == sheet && table.area.contains(at)),
            Place::Table(i) => Some(i),
        }
    }

    pub(super) fn note(&self, formula: &str) {
        // A string is a reference only when a function evaluates it.
        let evaluated = formula.contains('"') && formula.to_ascii_uppercase().contains("INDIRECT");
        if formula.contains('[') {
            references(formula, evaluated, &mut |name, group| {
                let table = match name {
                    Some(name) => self.names.get(&*key(name)).copied(),
                    None => self.own(),
                };
                if let Some(table) = table {
                    self.tables[table].note(group);
                }
            });
        }
    }

    /// A slicer of a table names the table column in its cache.
    pub(super) fn slicer(&self, xml: &[u8]) {
        if memchr::memmem::find(xml, b"tableSlicerCache").is_some() {
            let mut reader = quick_xml::Reader::from_reader(xml);
            while let Ok(event) = reader.read_event() {
                use quick_xml::events::Event;
                match event {
                    Event::Start(tag) | Event::Empty(tag)
                        if tag.local_name().as_ref() == b"tableSlicerCache" =>
                    {
                        let id = crate::pivot::reader::reports::attribute(&tag, b"tableId")
                            .and_then(|s| s.parse::<u32>().ok());
                        if let Some(id) = id {
                            for table in &self.tables {
                                if table.id == id {
                                    table.used.borrow_mut().fill(true);
                                }
                            }
                            return;
                        }
                        break;
                    },
                    Event::Eof => break,
                    _ => {},
                }
            }
            // Without a readable table ID any table might be the source.
            for table in &self.tables {
                table.used.borrow_mut().fill(true);
            }
        }
    }
}

impl Table {
    /// Mark the columns in the brackets of one reference, such as `Sales`,
    /// `@Sales`, `#All` and `[#This Row],[Sales]:[Net]`.
    fn note(&self, group: &str) {
        let mut at = 0;
        let mut nested = false;
        while let Some(open) = find(group, at, b'[') {
            nested = true;
            let Some(end) = close(group, open) else {
                return;
            };
            self.mark(&group[open + 1..end]);
            at = end + 1;
        }
        if !nested {
            let name = group.trim();
            self.mark(name.strip_prefix('@').unwrap_or(name));
        }
    }

    fn mark(&self, name: &str) {
        // A number sign starts an item such as `#Totals`; in a name it is
        // escaped.
        if name.trim_start().starts_with('#') {
            return;
        }
        // An apostrophe escapes the next character, but some writers store
        // the apostrophe of a name alone.
        let mut plain = String::with_capacity(name.len());
        let mut chars = name.chars();
        while let Some(c) = chars.next() {
            plain.push(if c == '\'' {
                chars.next().unwrap_or(c)
            } else {
                c
            });
        }
        for name in [&plain, name, plain.trim()] {
            if let Some(&i) = self.columns.get(&*key(name)) {
                self.used.borrow_mut()[i] = true;
            }
        }
    }
}

/// The next `wanted` byte that no apostrophe escapes.
fn find(text: &str, from: usize, wanted: u8) -> Option<usize> {
    let bytes = text.as_bytes();
    let mut i = from;
    while i < bytes.len() {
        match bytes[i] {
            b'\'' => i += 1,
            b if b == wanted => return Some(i),
            _ => {},
        }
        i += 1;
    }
    None
}

/// The bracket that closes the one at `open`.
fn close(text: &str, open: usize) -> Option<usize> {
    let bytes = text.as_bytes();
    let mut depth = 0usize;
    let mut i = open;
    while i < bytes.len() {
        match bytes[i] {
            b'\'' => i += 1,
            b'[' => depth += 1,
            b']' => {
                depth -= 1;
                if depth == 0 {
                    return Some(i);
                }
            },
            _ => {},
        }
        i += 1;
    }
    None
}

fn in_name(c: char) -> bool {
    c.is_alphanumeric()
        || matches!(c, '_' | '.' | '\\' | '?')
        || unicode_normalization::char::is_combining_mark(c)
}

/// The text before the name that ends `text`, and that name.
fn last_name(text: &str) -> (&str, &str) {
    text.split_at(text.trim_end_matches(in_name).len())
}

/// Whether the text before a table name selects another workbook, as `[1]!`,
/// `'[Other.xlsx]Sheet1'!` and `Other.xlsx!` do.
fn other_workbook(before: &str) -> bool {
    let Some(before) = before.strip_suffix('!') else {
        return false;
    };
    let file = |text: &str| text.to_ascii_lowercase().contains(".xls");
    if let Some(quoted) = before.strip_suffix('\'') {
        let text = quoted.rsplit('\'').next().unwrap_or(quoted);
        return text.contains(']') || file(text);
    }
    let (rest, name) = last_name(before);
    // Index zero is the workbook itself.
    file(name) || (rest.ends_with(']') && !rest.ends_with("[0]"))
}

/// Report the table name, if any, and the bracket contents of each
/// structured reference into this workbook.
fn references(formula: &str, evaluated: bool, found: &mut dyn FnMut(Option<&str>, &str)) {
    let bytes = formula.as_bytes();
    let mut i = 0;
    while i < bytes.len() {
        let quote = bytes[i];
        match quote {
            // A doubled quote reads as two adjacent texts.
            b'"' | b'\'' => {
                let start = i + 1;
                let Some(length) = memchr::memchr(quote, &bytes[start..]) else {
                    return;
                };
                i = start + length;
                if quote == b'"' && evaluated {
                    references(&formula[start..i], false, found);
                }
            },
            b'[' => {
                let Some(end) = close(formula, i) else {
                    return;
                };
                let (before, name) = last_name(&formula[..i]);
                let group = &formula[i + 1..end];
                if !name.is_empty() {
                    if !other_workbook(before) {
                        found(Some(name), group);
                    }
                } else if !formula[end + 1..]
                    .starts_with(|c| in_name(c) || matches!(c, '!' | '\'' | '['))
                {
                    // Otherwise the brackets hold a workbook, as in `[1]Sheet1!A1`.
                    found(None, group);
                }
                i = end;
            },
            _ => {},
        }
        i += 1;
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The columns of `Table1`, then those of `Table10`, that a formula in
    /// C3 names. `Table1` covers A1:C4.
    fn used(formula: &str) -> String {
        let mut uses = ColumnUse::new();
        let names = ["Sales", "Q", "Bob's [x] #1", "Größe"].map(str::to_owned);
        let area = |a1| Rect::from_a1(a1).unwrap();
        uses.push(
            "/xl/tables/table1.xml",
            11,
            0,
            "Table1",
            area("A1:C4"),
            &names,
        );
        uses.push(
            "/xl/tables/table2.xml",
            12,
            0,
            "Table10",
            area("F1:H4"),
            &names,
        );
        uses.enter_cell(0, Address::from_a1("C3").unwrap());
        uses.note(formula);
        uses.into_used()
            .map(|used| {
                used.into_iter()
                    .map(|used| if used { '1' } else { '0' })
                    .collect::<String>()
            })
            .collect::<Vec<_>>()
            .join(" ")
    }

    #[test]
    fn a_column_counts_only_inside_the_brackets_of_its_table() {
        for (formula, expected) in [
            ("SUM(Table1[Sales])", "1000 0000"),
            ("SUM(table1[ SALES ])", "1000 0000"),
            ("SUM(Table10[Sales])", "0000 1000"),
            ("SUM(MyTable1[Sales])", "0000 0000"),
            ("SUM(Table1[Q],Table10[Sales])", "0100 1000"),
            ("SUM(Table1[Q])+Sales", "0100 0000"),
            ("Table1[[#This Row],[Sales]]", "1000 0000"),
            ("Table1[[#Headers],[#Data],[Sales]:[Q]]", "1100 0000"),
            ("Table1[@Sales]*2", "1000 0000"),
            ("Table1[@[Sales]:[Q]]", "1100 0000"),
            ("ROWS(Table1[#All])+ROWS(Table1[])", "0000 0000"),
            ("SUM(Table1[Größe])", "0001 0000"),
            ("SUM(Table1[Bob''s '[x'] '#1])", "0010 0000"),
            ("SUM(Table1[[#All],[Bob''s '[x'] '#1]])", "0010 0000"),
        ] {
            assert_eq!(used(formula), expected, "{formula}");
        }
    }

    #[test]
    fn a_reference_without_a_table_name_belongs_to_the_table_around_it() {
        for formula in ["[@Sales]*2", "[Sales]", "SUM([[#This Row],[Sales]])"] {
            assert_eq!(used(formula), "1000 0000", "{formula}");
        }
        let mut uses = ColumnUse::new();
        let area = Rect::from_a1("A1:B4").unwrap();
        uses.push(
            "/xl/tables/table1.xml",
            11,
            0,
            "Table1",
            area,
            &["Sales".into()],
        );
        uses.enter_cell(1, Address::from_a1("A2").unwrap());
        uses.note("[@Sales]");
        uses.enter_part("/xl/tables/table2.xml");
        uses.note("[@Sales]");
        assert!(!uses.tables[0].used.borrow()[0]);
        uses.enter_part("/xl/Tables/table1.xml");
        uses.note("[@Sales]");
        assert!(uses.tables[0].used.borrow()[0]);
    }

    #[test]
    fn other_workbooks_and_strings_do_not_name_the_table() {
        for formula in [
            "[1]!Table1[Sales]",
            "[1]Sheet1!Table1[Sales]",
            "'[Table1.xlsx]Sales'!A1",
            "'C:\\[Table1[Sales]]x'!A1",
            "'[Bob''s Table1.xlsx]Sales'!Table1[Sales]",
            "'Other book.xlsx'!Table1[Sales]",
            "Other.xlsx!Table1[Sales]",
            "\"Table1[Sales]\"&A1",
            "\"say \"\"Table1[Sales]\"\"\"",
            "[Sales]Sheet1!A1",
        ] {
            assert_eq!(used(formula), "0000 0000", "{formula}");
        }
        for formula in [
            "[0]!Table1[Sales]",
            "'My sheet'!Table1[Sales]",
            "'It''s'!A1+Table1[Sales]",
            "\"[\"&Table1[Sales]",
            "SUM(INDIRECT(\"Table1[Sales]\"))",
        ] {
            assert_eq!(used(formula), "1000 0000", "{formula}");
        }
        for formula in [
            "Table1[Sales",
            "]Table1[",
            "'Table1[Sales]",
            "Table1['",
            "é[",
            "[",
        ] {
            assert_eq!(used(formula), "0000 0000", "{formula}");
        }
    }

    #[test]
    fn a_table_slicer_uses_the_stored_table_id() {
        let mut uses = ColumnUse::new();
        let area = Rect::from_a1("A1:A3").unwrap();
        uses.push("/xl/tables/table1.xml", 11, 0, "T1", area, &["Name".into()]);
        uses.push("/xl/tables/table2.xml", 12, 1, "T2", area, &["Name".into()]);
        uses.slicer(br#"<x15:tableSlicerCache tableId="12" column="1"/>"#);
        assert_eq!(
            uses.into_used().collect::<Vec<_>>(),
            [vec![false], vec![true]]
        );
    }
}
