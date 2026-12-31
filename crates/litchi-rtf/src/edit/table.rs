//! Exact-source formatting of top-level table definitions.

pub(super) mod inner;
mod replay;
mod structure;
pub use replay::BodyTables;
pub use structure::TableChange;

use super::{Change, Commit, Edit, Error, splice_body_ranges};
use crate::lexer::{ControlWord as C, Lexer, Token};
use crate::table::{Row, Table};
use crate::table::{
    TableCellTextFlow as Flow, TableCellVerticalAlignment as Vertical, TableRowAlignment as Align,
};
use crate::{Border, BorderStyle, Package};
use std::ops::Range;

/// Zero-based position in the top-level table collection.
#[derive(Clone, Copy, Debug, Eq, PartialEq, Ord, PartialOrd)]
pub enum TableTarget {
    /// Table index.
    Table(usize),
    /// Table and row indices.
    Row(usize, usize),
    /// Table, row and cell indices.
    Cell(usize, usize, usize),
}

/// Partial table formatting. Distances are twips. Side arrays are ordered
/// top, bottom, left, right. The two extra borders are horizontal and vertical
/// for a table, or descending and ascending diagonals for a cell.
#[derive(Debug, Default)]
#[non_exhaustive]
pub struct TableFormat {
    /// Table alignment.
    pub alignment: Option<Align>,
    /// Table indent.
    pub indent: Option<i32>,
    /// Preferred table or cell width.
    pub width: Option<u16>,
    /// Exact grid widths, one per column in every row.
    pub columns: Vec<u16>,
    /// Uniform table or row cell spacing.
    pub spacing: Option<u16>,
    /// Table default or individual cell padding.
    pub padding: [Option<u16>; 4],
    /// Table or cell borders.
    pub borders: [Option<Border>; 6],
    /// Row height, negative for an exact height.
    pub height: Option<i32>,
    /// Repeat as a header row.
    pub header: Option<bool>,
    /// Keep the row together.
    pub keep: Option<bool>,
    /// Cell background palette index.
    pub fill: Option<u16>,
    /// Cell vertical alignment.
    pub vertical: Option<Vertical>,
    /// Cell text direction.
    pub flow: Option<Flow>,
    /// Prevent text wrapping.
    pub nowrap: Option<bool>,
    /// Fit text to the cell.
    pub fit: Option<bool>,
    /// Hide the cell end mark.
    pub hide_mark: Option<bool>,
}

fn ambiguous() -> Error {
    Error::unsupported_source(
        "RTF formatting needs explicit row and cell boundaries. Save the table in Word first",
    )
}

#[derive(Default)]
struct Controls {
    replace: Vec<&'static str>,
    insert: String,
}

impl Controls {
    fn set(&mut self, words: &'static [&'static str], value: &str) {
        self.replace.extend_from_slice(words);
        self.insert.push_str(value);
    }
}

static CELL_BORDERS: [&str; 6] = [
    "clbrdrt", "clbrdrb", "clbrdrl", "clbrdrr", "cldglu", "cldgll",
];
static ROW_BORDERS: [&str; 6] = [
    "trbrdrt", "trbrdrb", "trbrdrl", "trbrdrr", "trbrdrh", "trbrdrv",
];
// Word uses clpadl for top and clpadt for left, including the unit
// controls. Row defaults retain the literal edge names.
static CELL_PADDING: [[&str; 2]; 4] = [
    ["clpadl", "clpadfl"],
    ["clpadb", "clpadfb"],
    ["clpadt", "clpadft"],
    ["clpadr", "clpadfr"],
];
static ROW_PADDING: [[&str; 2]; 4] = [
    ["trpaddt", "trpaddft"],
    ["trpaddb", "trpaddfb"],
    ["trpaddl", "trpaddfl"],
    ["trpaddr", "trpaddfr"],
];
static ROW_SPACING: [[&str; 2]; 4] = [
    ["trspdt", "trspdft"],
    ["trspdb", "trspdfb"],
    ["trspdl", "trspdfl"],
    ["trspdr", "trspdfr"],
];

type Selection = std::collections::BTreeMap<(usize, usize), Vec<usize>>;
type Splices = Vec<(Range<usize>, Vec<u8>)>;

struct Word<'a> {
    name: &'a str,
    control: &'a C<'a>,
    span: &'a Range<usize>,
    depth: usize,
}

// A row marker and its definition may be inside different formatting
// groups. Only destinations hide their contents from the outer table.
fn body_words<'a>(
    tokens: &'a [Token<'a>],
    spans: &'a [Range<usize>],
    input: &'a str,
) -> impl Iterator<Item = Word<'a>> {
    let mut depth = 0usize;
    let mut skip = None;
    tokens
        .iter()
        .zip(spans)
        .enumerate()
        .filter_map(move |(i, (token, span))| {
            match token {
                Token::OpenBrace => {
                    depth += 1;
                    if skip.is_none() && super::ordinary_run_group_is_destination(tokens, i) {
                        skip = Some(depth);
                    }
                },
                Token::CloseBrace => {
                    if skip == Some(depth) {
                        skip = None;
                    }
                    depth = depth.saturating_sub(1);
                },
                Token::Control(C::IgnorableDestination | C::NestedTableProperties(_))
                    if skip.is_none() =>
                {
                    skip = Some(depth)
                },
                Token::Control(control) if skip.is_none() => {
                    let raw = input.get(span.clone())?.strip_prefix('\\')?;
                    let name = raw.split(|ch: char| !ch.is_ascii_alphabetic()).next()?;
                    return Some(Word {
                        name,
                        control,
                        span,
                        depth,
                    });
                },
                _ => {},
            }
            None
        })
}

fn number(words: &[Word<'_>], name: &str) -> Option<i32> {
    match words.iter().rev().find(|word| word.name == name)?.control {
        C::TableRowHeight(n)
        | C::TableRowLeft(n)
        | C::TableIndentUnit(n)
        | C::TableIndentValue(n)
        | C::TableDistanceValue(_, n)
        | C::TableDistanceUnit(_, n)
        | C::TablePreferredWidthUnit(_, n)
        | C::TablePreferredWidthValue(_, n)
        | C::TableShadingAmount(_, n)
        | C::TableShadingForeground(_, n)
        | C::TableShadingBackground(_, n) => *n,
        _ => None,
    }
}

impl Controls {
    fn choice(&mut self, words: &[Word<'_>], keys: &'static [&'static str], key: &'static str) {
        if words
            .iter()
            .rev()
            .find(|w| keys.contains(&w.name))
            .is_none_or(|w| w.name != key)
        {
            self.replace.extend_from_slice(keys);
            self.insert.push('\\');
            self.insert.push_str(key);
        }
    }

    fn flag(&mut self, words: &[Word<'_>], key: &'static str, value: Option<bool>) {
        if let Some(on) = value
            && words.iter().any(|w| w.name == key) != on
        {
            self.replace.push(key);
            if on {
                self.insert.push('\\');
                self.insert.push_str(key);
            }
        }
    }

    fn distances(
        &mut self,
        words: &[Word<'_>],
        names: &'static [[&str; 2]; 4],
        values: [Option<u16>; 4],
    ) {
        for (keys, value) in names.iter().zip(values) {
            if let ([name, unit], Some(n)) = (keys, value)
                && (number(words, name) != Some(n.into()) || number(words, unit) != Some(3))
            {
                self.set(keys, &format!("\\{name}{n}\\{unit}3"));
            }
        }
    }

    fn borders(
        &mut self,
        names: &[&'static str; 6],
        borders: [Option<Border>; 6],
    ) -> Result<(), Error> {
        for (&key, border) in names.iter().zip(borders) {
            let Some(b) = border else { continue };
            b.validate_table()?;
            // Writer ignores brdrth on a cell. Spell the same solid stroke
            // with its explicit width, keeping brdrth on the row selector.
            let style = if key.starts_with("cl") && b.style == BorderStyle::Thick {
                BorderStyle::Single
            } else {
                b.style
            };
            self.replace.push(key);
            self.insert
                .push_str(&format!("\\{key}\\{}", style.control_word()));
            if b.style != BorderStyle::None {
                self.insert.push_str(&format!(
                    "\\brdrw{}\\brdrcf{}\\brsp{}",
                    b.width, b.color_ref, b.space
                ));
                if b.shadow {
                    self.insert.push_str("\\brdrsh");
                }
                if b.frame {
                    self.insert.push_str("\\brdrframe");
                }
            }
        }
        Ok(())
    }

    fn cell(
        &mut self,
        words: &[Word<'_>],
        patch: &TableFormat,
        source: &Package,
    ) -> Result<(), Error> {
        self.distances(words, &CELL_PADDING, patch.padding);
        self.borders(&CELL_BORDERS, patch.borders)?;
        self.flag(words, "clFitText", patch.fit);
        self.flag(words, "clNoWrap", patch.nowrap);
        self.flag(words, "clhidemark", patch.hide_mark);
        if let Some(n) = patch.fill {
            let key = if number(words, "clshdng") == Some(10000) {
                "clcfpat"
            } else {
                "clcbpat"
            };
            let held = number(words, key)
                .and_then(|id| usize::try_from(id).ok())
                .and_then(|id| source.colors().at(id));
            if held.is_none() || held != source.colors().resolve(n) {
                self.set(
                    &[
                        "clcbpat",
                        "clshdng",
                        "clcfpat",
                        "clshdngraw",
                        "clshdrawnil",
                        "clcbpatraw",
                        "clcfpatraw",
                    ],
                    &format!("\\clcbpat{n}\\clshdng0"),
                );
            }
        }
        if let Some(v) = patch.vertical {
            self.choice(
                words,
                &["clvertalt", "clvertalc", "clvertalb"],
                match v {
                    Vertical::Top => "clvertalt",
                    Vertical::Center => "clvertalc",
                    Vertical::Bottom => "clvertalb",
                },
            );
        }
        if let Some(flow) = patch.flow {
            self.choice(
                words,
                &["cltxlrtb", "cltxtbrl", "cltxbtlr", "cltxlrtbv", "cltxtbrlv"],
                match flow {
                    Flow::LeftToRightTopToBottom => "cltxlrtb",
                    Flow::RightToLeftTopToBottom => "cltxtbrl",
                    Flow::LeftToRightBottomToTop => "cltxbtlr",
                    Flow::LeftToRightTopToBottomVertical => "cltxlrtbv",
                    Flow::TopToBottomRightToLeftVertical => "cltxtbrlv",
                },
            );
        }
        Ok(())
    }

    fn row(
        &mut self,
        words: &[Word<'_>],
        patch: &TableFormat,
        current: Option<i32>,
    ) -> Result<(), Error> {
        self.distances(words, &ROW_PADDING, patch.padding);
        self.distances(words, &ROW_SPACING, [patch.spacing; 4]);
        self.borders(&ROW_BORDERS, patch.borders)?;
        self.flag(words, "trhdr", patch.header);
        self.flag(words, "trkeep", patch.keep);
        if let Some(align) = patch.alignment {
            self.choice(
                words,
                &["trql", "trqc", "trqr"],
                match align {
                    Align::Left => "trql",
                    Align::Center => "trqc",
                    Align::Right => "trqr",
                },
            );
        }
        if let Some(n) = patch.indent
            && !match number(words, "tblindtype") {
                None | Some(0..=2) => current == Some(n),
                _ => number(words, "tblind").unwrap_or_default() == n,
            }
        {
            self.set(
                &["tblind", "tblindtype"],
                &format!("\\tblind{n}\\tblindtype3"),
            );
        }
        if let Some(n) = patch.height {
            let old = number(words, "trrh").unwrap_or(0);
            // Setting the displayed magnitude must not turn exact into minimum.
            if old != n && !(n > 0 && old == -n) {
                self.set(&["trrh"], &format!("\\trrh{n}"));
            }
        }
        Ok(())
    }

    fn remove(&self, words: &[Word<'_>], edits: &mut Splices) {
        if self.replace.is_empty() {
            return;
        }
        let mut border = false;
        for word in words {
            let replace = self.replace.contains(&word.name);
            let component = border
                && (word.name == "brsp"
                    || word.name == "brdrtbl"
                    || (word.name.starts_with("brdr")
                        && !matches!(
                            word.control,
                            C::Unknown(..)
                                | C::BorderTop
                                | C::BorderLeft
                                | C::BorderBottom
                                | C::BorderRight
                        )));
            // An unknown producer extension can separate a border selector
            // from its style. Preserve it and keep the selector active.
            if !matches!(word.control, C::Unknown(..)) {
                border = component || (replace && matches!(word.control, C::TableBorder(..)));
            }
            if replace
                || component
                || (matches!(
                    word.control,
                    C::TableShadingPattern(crate::TableDistanceScope::Cell, ..)
                ) && self.replace.contains(&"clcbpat"))
            {
                edits.push((word.span.clone(), Vec::new()));
            }
        }
    }
}

// The text starts one left padding inside the edge of a left-aligned row.
// Move all cell boundaries with that edge.
fn left_edge(alignment: Option<Align>, indent: Option<i32>, gap: u16) -> Option<i32> {
    indent
        .filter(|_| matches!(alignment, None | Some(Align::Left)))
        .map(|n| n.saturating_sub(i32::from(gap)))
}

impl TableFormat {
    // A fallback indent depends on the padding that will be written, even
    // on centered and right-aligned rows whose grid does not move.
    fn padded_geometry(&self, row: &Row<'_>) -> crate::table::TableRowGeometry {
        let mut padding = row.padding().clone();
        for (edge, distance) in [
            (&mut padding.left, self.padding[2]),
            (&mut padding.right, self.padding[3]),
        ] {
            if let Some(n) = distance {
                edge.unit = Some(crate::table::TableDistanceUnit::Twips);
                edge.value = Some(n);
            }
        }
        row.geometry().with_row_padding(&padding)
    }

    /// Grid origin required by this indent, including any simultaneous
    /// change to the left padding or alignment.
    #[must_use]
    pub fn row_left_edge(&self, row: &Row<'_>) -> Option<i32> {
        let padding = self.padded_geometry(row).effective_left_padding();
        left_edge(
            self.alignment.or(row.layout().alignment),
            self.indent,
            padding,
        )
    }

    /// Left edge of a new row whose columns span `width` twips, if both
    /// edges fit the RTF table geometry limits.
    #[must_use]
    pub fn added_left_edge(
        alignment: Option<Align>,
        indent: Option<i32>,
        width: i32,
    ) -> Option<i32> {
        let left = left_edge(alignment, indent, 108).unwrap_or(0);
        let limit = crate::MAX_TABLE_GEOMETRY_TWIPS;
        (left >= -limit && width >= 0 && left.saturating_add(width) <= limit).then_some(left)
    }
}

struct Rewrite<'a> {
    edit: &'a Edit,
    patch: &'a TableFormat,
    edits: Splices,
    added: usize,
}

impl Rewrite<'_> {
    fn insert(&mut self, span: Range<usize>, bytes: &[u8]) -> Result<(), Error> {
        if !bytes.is_empty() {
            self.added = self.added.saturating_add(bytes.len());
            self.edit.admit_replacement(self.added)?;
            self.edits.push((span, bytes.to_vec()));
        }
        Ok(())
    }

    fn definition(
        &mut self,
        definition: &[Word<'_>],
        selected: &[usize],
        row: &Row<'_>,
        r: usize,
        row_count: usize,
        input: &str,
    ) -> Result<(), Error> {
        let (start, words) = definition.split_first().ok_or_else(ambiguous)?;
        let patch = self.patch;
        if patch.indent.is_some() && row.geometry().has_unresolved_indent() {
            return Err(Error::unsupported_source(
                "unrecognized RTF table indent unit",
            ));
        }
        let mut row_edit = Controls::default();
        if selected.is_empty() {
            row_edit.row(
                words,
                patch,
                patch.padded_geometry(row).indent().map(|i| i.value()),
            )?;
        }
        let original = number(words, "trleft").unwrap_or(0);
        let left = patch.row_left_edge(row).unwrap_or(original);
        if left != original {
            row_edit.set(&["trleft"], &format!(r"\trleft{left}"));
        }
        let mut previous = original;
        let mut edge = left;
        let mut cells = words.split_inclusive(|w| matches!(w.control, C::CellX(_)));
        for i in 0..row.cell_count() {
            let (boundary, cell) = cells
                .next()
                .and_then(|w| w.split_last())
                .ok_or_else(ambiguous)?;
            let C::CellX(old) = *boundary.control else {
                return Err(ambiguous());
            };
            let mut change = Controls::default();
            let chosen = selected.binary_search(&i).is_ok();
            if chosen {
                change.cell(cell, patch, &self.edit.source)?;
            } else if selected.is_empty() {
                // Explicit cell edges override row borders in Word. LibreOffice
                // imports only the cell edges, including both sides of a seam.
                let [top, bottom, left, right, h, v] = patch.borders;
                change.borders(
                    &CELL_BORDERS,
                    [
                        if r == 0 { top } else { h },
                        if r + 1 == row_count { bottom } else { h },
                        if i == 0 { left } else { v },
                        if i + 1 == row.cell_count() { right } else { v },
                        None,
                        None,
                    ],
                )?;
            }
            let mut width = old.checked_sub(previous).ok_or_else(ambiguous)?;
            let column = patch.columns.get(i).copied();
            if let Some(w) = column.or(if chosen { patch.width } else { None }) {
                let preferred = if number(cell, "clftsWidth") == Some(3) {
                    number(cell, "clwWidth")
                } else {
                    None
                };
                if preferred.unwrap_or(width) != i32::from(w)
                    || (column.is_some() && width != i32::from(w))
                {
                    width = i32::from(w);
                    change.set(
                        &["clftsWidth", "clwWidth"],
                        &format!("\\clftsWidth3\\clwWidth{w}"),
                    );
                }
            }
            change.remove(cell, &mut self.edits);
            // Keep the width of every following cell when a boundary moves.
            edge = edge.checked_add(width).ok_or_else(ambiguous)?;
            previous = old;
            let pos = boundary.span.start;
            let mut end = pos;
            if edge != old {
                end = boundary.span.end
                    - usize::from(
                        input
                            .get(boundary.span.clone())
                            .is_some_and(|s| s.ends_with(' ')),
                    );
                change.insert.push_str(&format!("\\cellx{edge}"));
            }
            self.insert(pos..end, change.insert.as_bytes())?;
        }
        if cells.next().is_some() {
            return Err(ambiguous());
        }
        let twips = number(words, "trftsWidth") == Some(3);
        let mut total = if selected.is_empty() {
            patch.width.map(i32::from)
        } else {
            None
        };
        if !patch.columns.is_empty()
            || (twips && edge.checked_sub(left) != previous.checked_sub(original))
        {
            let sum = edge.checked_sub(left).ok_or_else(ambiguous)?;
            if !(1..=crate::MAX_TABLE_GEOMETRY_TWIPS).contains(&sum)
                || total.is_some_and(|n| n != sum)
            {
                return Err(Error::unsupported_operation(
                    "RTF column widths need a matching total within the table width limit",
                ));
            }
            total = Some(sum);
        }
        if let Some(n) = total
            && (!twips || number(words, "trwWidth") != Some(n))
        {
            row_edit.set(
                &["trftsWidth", "trwWidth"],
                &format!("\\trftsWidth3\\trwWidth{n}"),
            );
        }
        row_edit.remove(words, &mut self.edits);
        // Never leave a cell border selected when emitting row controls.
        let pos = start.span.end;
        self.insert(pos..pos, row_edit.insert.as_bytes())
    }
}

// Copy only a short, contiguous run of plain table controls. A definition
// interrupted by groups, text or extensions cannot be replayed in a new scope.
fn reusable(words: &[Word<'_>]) -> Option<Range<usize>> {
    let first = words.first()?;
    let range = first.span.start..words.last()?.span.end;
    if first.depth != 1 || range.len() > 4096 {
        return None;
    }
    let mut pos = range.start;
    for word in words {
        if word.span.start != pos
            || matches!(word.control, C::Unknown(..))
            || !["tr", "cl", "cellx", "brdr", "brsp", "tblind"]
                .iter()
                .any(|prefix| word.name.starts_with(prefix))
        {
            return None;
        }
        pos = word.span.end;
    }
    Some(range)
}

impl Rewrite<'_> {
    fn plan(&mut self, input: &str, rows: &Selection) -> Result<(), Error> {
        let source = &self.edit.source;
        let arena = bumpalo::Bump::new();
        let mut lexer = Lexer::new_with_limits(input, &arena, source.limits())
            .for_document(source.options().leniency_value());
        let (tokens, spans) = lexer.tokenize_with_spans()?;
        let mut controls = body_words(&tokens, &spans, input);
        let provenance = source.model().text_provenance();
        let mut pending = None;
        let mut remaining = rows.len();
        let mut words = Vec::new();
        for (t, table) in source.tables().iter().enumerate() {
            for (r, row) in table.rows().iter().enumerate() {
                let selected = rows.get(&(t, r));
                if selected.is_none() && pending.is_none() {
                    continue;
                }
                let first = provenance
                    .cell((t, r, 0))
                    .and_then(|s| s.terminator)
                    .ok_or_else(ambiguous)?;
                let count = row.cell_count();
                if let Some(cells) = selected {
                    remaining -= 1;
                    if count == 0
                        || cells.last().is_some_and(|&c| c >= count)
                        || (!self.patch.columns.is_empty() && self.patch.columns.len() != count)
                    {
                        return Err(ambiguous());
                    }
                }
                // Anchor each physical row on the parser's cell provenance.
                // A preceding unselected row may still be in the token stream.
                words.clear();
                let mut depth = None;
                let mut column = 0;
                let mut anchor = false;
                let mut in_table = None;
                loop {
                    let word = controls.next().ok_or_else(ambiguous)?;
                    if word.span.start == first {
                        anchor = true;
                    }
                    match word.control {
                        C::TableRow if word.span.start < first => {
                            words.clear();
                            depth = None;
                            column = 0;
                            in_table = None;
                            continue;
                        },
                        C::TableRow => break,
                        C::TableRowDefaults => {
                            depth = Some(word.depth);
                            column = 0;
                        },
                        C::InTable if word.depth == 1 && in_table.is_none() => {
                            in_table = Some(word.span.start)
                        },
                        _ => {},
                    }
                    if depth == Some(word.depth) && column < count {
                        if matches!(word.control, C::CellX(_)) {
                            column += 1;
                        }
                        words.push(word);
                    }
                }
                if !anchor {
                    return Err(ambiguous());
                }
                if words.is_empty() {
                    if selected.is_some() {
                        return Err(ambiguous());
                    }
                    // The previous definition persists even across a table
                    // break. Restore it once, before the first inheriting cell.
                    let range = pending.take().flatten().ok_or_else(ambiguous)?;
                    let pos = in_table.filter(|&pos| pos < first).ok_or_else(ambiguous)?;
                    self.insert(pos..pos, input.as_bytes().get(range).ok_or_else(ambiguous)?)?;
                    continue;
                }
                pending = None;
                let Some(cells) = selected else { continue };
                let before = self.edits.len();
                let mut restore = None;
                for definition in
                    words.chunk_by(|_, next| !matches!(next.control, C::TableRowDefaults))
                {
                    self.definition(definition, cells, row, r, table.row_count(), input)?;
                    if definition.first().is_some_and(|w| w.depth == 1) {
                        restore = reusable(definition);
                    }
                }
                if self.edits.len() != before {
                    pending = Some(restore);
                }
            }
        }
        if remaining != 0 {
            return Err(ambiguous());
        }
        order_edits(&mut self.edits);
        Ok(())
    }
}

fn order_edits(edits: &mut Splices) {
    // With no existing controls between trowd and cellx, both insertions
    // have the same offset. Order the row before the first cell.
    edits
        .sort_unstable_by_key(|(span, insert)| (span.start, span.end, insert.starts_with(br"\cl")));
}

fn same_format(a: &Row<'_>, b: &Row<'_>) -> bool {
    a.layout() == b.layout()
        && a.geometry() == b.geometry()
        && a.direction() == b.direction()
        && a.padding() == b.padding()
        && a.spacing() == b.spacing()
        && a.borders() == b.borders()
        && a.shading() == b.shading()
        && a.table_style() == b.table_style()
        && a.cell_defaults() == b.cell_defaults()
        && a.positioning() == b.positioning()
        && a.autoformat_flags() == b.autoformat_flags()
        && a.banding() == b.banding()
        && a.revision() == b.revision()
        && a.table_rsid() == b.table_rsid()
}

fn unchanged(left: &Table<'_>, right: &Table<'_>, t: usize, rows: &Selection) -> bool {
    if left.direction() != right.direction() || left.row_count() != right.row_count() {
        return false;
    }
    for (r, (a, b)) in left.rows().iter().zip(right.rows()).enumerate() {
        let key = if t == usize::MAX {
            left.inner_rows
                .get(r)
                .map_or(usize::MAX, |source| source.definition.end)
        } else {
            r
        };
        let selected = rows.get(&(t, key));
        if a.cell_count() != b.cell_count() || !same_row(a, b, selected, rows) {
            return false;
        }
    }
    true
}

fn same_row(a: &Row<'_>, b: &Row<'_>, selected: Option<&Vec<usize>>, rows: &Selection) -> bool {
    if selected.is_none() && !same_format(a, b) {
        return false;
    }
    for (i, (x, y)) in a.cells().iter().zip(b.cells()).enumerate() {
        if x.text() != y.text()
            || x.paragraphs() != y.paragraphs()
            || x.merge() != y.merge()
            || x.nested_tables().len() != y.nested_tables().len()
        {
            return false;
        }
        for (u, v) in x.nested_tables().iter().zip(y.nested_tables()) {
            if u.text_offset != v.text_offset || !unchanged(&u.table, &v.table, usize::MAX, rows) {
                return false;
            }
        }
        if selected.is_some_and(|cells| cells.is_empty() || cells.binary_search(&i).is_ok()) {
            continue;
        }
        if x.layout() != y.layout()
            || x.padding() != y.padding()
            || x.spacing() != y.spacing()
            || x.shading() != y.shading()
            || x.borders() != y.borders()
            || x.revision() != y.revision()
            || x.preferred_width() != y.preferred_width()
            || (selected.is_none() && x.right_boundary() != y.right_boundary())
        {
            return false;
        }
    }
    true
}
impl Edit {
    /// Apply one patch to a selection of tables, rows or cells in a fresh edit.
    ///
    /// # Errors
    /// Refuses mixed targets, missing source boundaries,
    /// invalid controls, protection and edits exceeding the configured limits.
    pub fn commit_table_format(
        self,
        targets: &[TableTarget],
        patch: &TableFormat,
    ) -> Result<Commit, Error> {
        self.format_cells(targets, patch, None)
    }

    fn format_cells(
        self,
        targets: &[TableTarget],
        patch: &TableFormat,
        inner: Option<crate::TableCellPath>,
    ) -> Result<Commit, Error> {
        if self.operation_count() != 0 || targets.is_empty() {
            return Err(Error::unsupported_operation(
                "table formatting requires a fresh edit and a selection",
            ));
        }
        self.ensure_operation_room_for(targets.len())?;
        let source = &self.source;
        let bytes = source.source_bytes().ok_or_else(ambiguous)?;
        let input = std::str::from_utf8(bytes).map_err(|_| ambiguous())?;
        let mut rows = Selection::new();
        let first_target = targets.first().ok_or_else(ambiguous)?;
        let cell = matches!(first_target, TableTarget::Cell(..));
        let table = matches!(first_target, TableTarget::Table(_));
        if (!table
            && (!patch.columns.is_empty() || patch.indent.is_some() || patch.alignment.is_some()))
            || (cell
                && (patch.spacing.is_some()
                    || patch.header.is_some()
                    || patch.keep.is_some()
                    || patch.height.is_some()))
            || (!cell
                && (patch.fill.is_some()
                    || patch.vertical.is_some()
                    || patch.flow.is_some()
                    || patch.fit.is_some()
                    || patch.nowrap.is_some()
                    || patch.hide_mark.is_some()))
        {
            return Err(Error::unsupported_operation(
                "the formatting does not apply to this RTF table target",
            ));
        }
        for &target in targets {
            if std::mem::discriminant(&target) != std::mem::discriminant(first_target) {
                return Err(ambiguous());
            }
            match target {
                TableTarget::Cell(t, r, c) => {
                    if inner.is_none() {
                        rows.entry((t, r)).or_default().push(c);
                    }
                },
                TableTarget::Row(t, r) => {
                    rows.entry((t, r)).or_default();
                },
                TableTarget::Table(t) => {
                    for r in 0..source.tables().get(t).ok_or_else(ambiguous)?.row_count() {
                        rows.entry((t, r)).or_default();
                    }
                },
            }
        }
        for cells in rows.values_mut() {
            cells.sort_unstable();
        }
        let mut rewrite = Rewrite {
            edit: &self,
            patch,
            edits: Vec::new(),
            added: 0,
        };
        if let Some(path) = inner {
            rewrite.inner(input, path, &mut rows)?;
        } else {
            rewrite.plan(input, &rows)?;
        }
        let output = if rewrite.edits.is_empty() {
            None
        } else {
            Some(splice_body_ranges(bytes, &rewrite.edits, source.limits())?)
        };
        let Some(output) = output.filter(|out| out != bytes) else {
            return Ok(Commit::new(
                source.clone(),
                self.source,
                targets.len(),
                Vec::new(),
            ));
        };
        super::ensure_changed_publication_allowed(source)?;
        let candidate = Package::from_bytes_with_options(&output, source.options()).map_err(
            |err| match err {
                crate::Error::MalformedDocument(_) | crate::Error::ParserError(_) => {
                    Error::unsupported_source(
                        "the edited RTF table definition cannot be reopened safely",
                    )
                },
                other => Error::from(other),
            },
        )?;
        if source.text() != candidate.text()
            || source.tables().len() != candidate.tables().len()
            || source
                .tables()
                .iter()
                .zip(candidate.tables())
                .enumerate()
                .any(|(t, (a, b))| !unchanged(a, b, t, &rows))
        {
            return Err(Error::unsupported_source(
                "RTF table formatting would change content outside the selection",
            ));
        }
        let change = Change::RootTransfer {
            vocabulary: "mark.transfer",
            effect: "body:tables".into(),
            before: bytes.to_vec(),
            after: output,
        };
        Ok(Commit::new(
            self.source,
            candidate,
            targets.len(),
            vec![change],
        ))
    }
}
