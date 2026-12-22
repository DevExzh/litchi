//! Exact-source formatting of top-level table definitions.

use super::{Change, Commit, Edit, Error, splice_body_ranges};
use crate::lexer::{ControlWord as C, Lexer, Token};
use crate::table::{
    TableCellTextFlow as Flow, TableCellVerticalAlignment as Vertical, TableRowAlignment as Align,
};
use crate::{Border, BorderStyle};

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
        "RTF formatting needs an unmerged, non-nested row with explicit cell definitions",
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

impl TableFormat {
    fn controls(&self, cell: bool) -> Result<Controls, Error> {
        let mut out = Controls::default();
        if let Some(width) = self.width {
            if cell {
                out.set(
                    &["clftsWidth", "clwWidth"],
                    &format!("\\clftsWidth3\\clwWidth{width}"),
                );
            } else {
                out.set(
                    &["trftsWidth", "trwWidth"],
                    &format!("\\trftsWidth3\\trwWidth{width}"),
                );
            }
        }
        for (names, values) in [
            (
                if cell { &CELL_PADDING } else { &ROW_PADDING },
                self.padding,
            ),
            (&ROW_SPACING, [self.spacing; 4]),
        ] {
            for (keys, value) in names.iter().zip(values) {
                if let ([name, unit], Some(n)) = (keys, value) {
                    out.set(keys, &format!("\\{name}{n}\\{unit}3"));
                }
            }
        }
        for (&key, border) in (if cell { &CELL_BORDERS } else { &ROW_BORDERS })
            .iter()
            .zip(self.borders)
        {
            let Some(b) = border else { continue };
            b.validate_table()?;
            out.replace.push(key);
            out.insert
                .push_str(&format!("\\{key}\\{}", b.style.control_word()));
            if b.style != BorderStyle::None {
                out.insert.push_str(&format!(
                    "\\brdrw{}\\brdrcf{}\\brsp{}",
                    b.width, b.color_ref, b.space
                ));
                if b.shadow {
                    out.insert.push_str("\\brdrsh");
                }
                if b.frame {
                    out.insert.push_str("\\brdrframe");
                }
            }
        }
        for (key, value) in [
            ("clFitText", self.fit),
            ("clNoWrap", self.nowrap),
            ("clhidemark", self.hide_mark),
            ("trhdr", self.header),
            ("trkeep", self.keep),
        ] {
            if let Some(on) = value {
                out.replace.push(key);
                if on {
                    out.insert.push('\\');
                    out.insert.push_str(key);
                }
            }
        }
        if let Some(n) = self.fill {
            out.set(
                &["clcbpat", "clshdng", "clcfpat", "clshdngraw", "clshdrawnil"],
                &format!("\\clcbpat{n}\\clshdng0"),
            );
        }
        if let Some(v) = self.vertical {
            out.set(
                &["clvertalt", "clvertalc", "clvertalb"],
                match v {
                    Vertical::Top => "\\clvertalt",
                    Vertical::Center => "\\clvertalc",
                    Vertical::Bottom => "\\clvertalb",
                },
            );
        }
        if let Some(flow) = self.flow {
            out.set(
                &["cltxlrtb", "cltxtbrl", "cltxbtlr", "cltxlrtbv", "cltxtbrlv"],
                match flow {
                    Flow::LeftToRightTopToBottom => "\\cltxlrtb",
                    Flow::RightToLeftTopToBottom => "\\cltxtbrl",
                    Flow::LeftToRightBottomToTop => "\\cltxbtlr",
                    Flow::LeftToRightTopToBottomVertical => "\\cltxlrtbv",
                    Flow::TopToBottomRightToLeftVertical => "\\cltxtbrlv",
                },
            );
        }
        if let Some(align) = self.alignment {
            out.set(
                &["trql", "trqc", "trqr"],
                match align {
                    Align::Left => "\\trql",
                    Align::Center => "\\trqc",
                    Align::Right => "\\trqr",
                },
            );
        }
        if let Some(n) = self.indent {
            out.set(
                &["tblind", "tblindtype"],
                &format!("\\tblind{n}\\tblindtype1"),
            );
        }
        if let Some(n) = self.height {
            out.set(&["trrh"], &format!("\\trrh{n}"));
        }
        Ok(out)
    }
}

impl Edit {
    /// Apply one patch to a selection of tables, rows or cells in a fresh edit.
    ///
    /// # Errors
    /// Refuses mixed targets, merged or nested rows, missing source boundaries,
    /// invalid controls, protection and edits exceeding the configured limits.
    pub fn commit_table_format(
        self,
        targets: &[TableTarget],
        patch: &TableFormat,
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
        let mut rows = std::collections::BTreeMap::<_, Vec<usize>>::new();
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
                TableTarget::Cell(t, r, c) => rows.entry((t, r)).or_default().push(c),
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
        let controls = patch.controls(cell)?;
        let arena = bumpalo::Bump::new();
        let mut lexer = Lexer::new_with_limits(input, &arena, source.limits())
            .for_document(source.options().leniency_value());
        let (tokens, spans) = lexer.tokenize_with_spans()?;
        let mut edits = Vec::new();
        let mut cursor = 0;
        let mut added = 0usize;
        for ((t, r), mut cells) in rows {
            let row = source
                .tables()
                .get(t)
                .and_then(|table| table.rows().get(r))
                .ok_or_else(ambiguous)?;
            let count = row.cell_count();
            cells.sort_unstable();
            if count == 0
                || cells.last().is_some_and(|&c| c >= count)
                || row
                    .cells()
                    .iter()
                    .any(|c| !c.nested_tables().is_empty() || c.merge() != Default::default())
                || (!patch.columns.is_empty() && patch.columns.len() != count)
            {
                return Err(ambiguous());
            }
            // Anchor on the parser's first cell terminator, never a count of
            // apparent rows in destinations, binary data or discarded groups.
            let first = source
                .model()
                .text_provenance()
                .cell((t, r, 0))
                .and_then(|s| s.terminator)
                .ok_or_else(ambiguous)?;
            let start = spans.partition_point(|s| s.start < first);
            let stop = start
                + tokens
                    .get(start..)
                    .ok_or_else(ambiguous)?
                    .iter()
                    .position(|token| matches!(token, Token::Control(C::TableRow)))
                    .ok_or_else(ambiguous)?;
            let slice = tokens.get(cursor..stop).ok_or_else(ambiguous)?;
            let begin = cursor
                + slice
                    .iter()
                    .rposition(|token| matches!(token, Token::Control(C::TableRow)))
                    .map_or(0, |i| i + 1);
            cursor = stop + 1;
            let mut column = None;
            let mut depth = 0i32;
            let mut border = false;
            let mut edge = row.geometry().left_edge_twips().unwrap_or(0);
            for (token, span) in tokens
                .get(begin..stop)
                .ok_or_else(ambiguous)?
                .iter()
                .zip(spans.get(begin..stop).ok_or_else(ambiguous)?)
            {
                match token {
                    Token::OpenBrace if column.is_some() => {
                        depth += 1;
                        continue;
                    },
                    Token::CloseBrace if column.is_some() => {
                        depth -= 1;
                        if depth < 0 {
                            return Err(ambiguous());
                        }
                        continue;
                    },
                    Token::Control(C::TableRowDefaults) if depth == 0 => {
                        if column.is_some_and(|n| n != count) {
                            return Err(ambiguous());
                        }
                        column = Some(0);
                        edge = row.geometry().left_edge_twips().unwrap_or(0);
                        continue;
                    },
                    Token::Control(_) if depth == 0 => {},
                    _ => continue,
                }
                let Some(index) = column else { continue };
                let selected = !cell || cells.binary_search(&index).is_ok();
                if matches!(token, Token::Control(C::CellX(_))) {
                    let mut insert = Vec::new();
                    if selected && (cell || index == 0) {
                        insert.extend_from_slice(controls.insert.as_bytes());
                    }
                    let mut end = span.start;
                    if let Some(&width) = patch.columns.get(index) {
                        edge = edge.checked_add(i32::from(width)).ok_or_else(ambiguous)?;
                        insert.extend_from_slice(
                            format!("\\clftsWidth3\\clwWidth{width}\\cellx{edge}").as_bytes(),
                        );
                        end = span.end
                            - usize::from(
                                bytes
                                    .get(span.clone())
                                    .is_some_and(|raw| raw.ends_with(b" ")),
                            );
                    }
                    if !insert.is_empty() {
                        added = added.saturating_add(insert.len());
                        self.admit_replacement(added)?;
                        edits.push((span.start..end, insert));
                    }
                    column = Some(index + 1);
                    border = false;
                    continue;
                }
                if !selected {
                    continue;
                }
                let raw = input.get(span.clone()).ok_or_else(ambiguous)?;
                let name = raw
                    .strip_prefix('\\')
                    .unwrap_or_default()
                    .split(|ch: char| !ch.is_ascii_alphabetic())
                    .next()
                    .unwrap_or_default();
                let replace = controls.replace.contains(&name);
                // Border modifiers are local to their preceding side selector.
                let component = border
                    && !matches!(
                        token,
                        Token::Control(
                            C::Unknown(..)
                                | C::BorderTop
                                | C::BorderLeft
                                | C::BorderBottom
                                | C::BorderRight
                        )
                    )
                    && (name == "brsp" || name.starts_with("brdr"));
                border =
                    component || (replace && matches!(token, Token::Control(C::TableBorder(..))));
                if replace
                    || component
                    || (patch.fill.is_some()
                        && matches!(
                            token,
                            Token::Control(C::TableShadingPattern(
                                crate::TableDistanceScope::Cell,
                                ..
                            ))
                        ))
                    || (!patch.columns.is_empty() && matches!(name, "clftsWidth" | "clwWidth"))
                {
                    edits.push((span.clone(), Vec::new()));
                }
            }
            if column != Some(count) || depth != 0 {
                return Err(ambiguous());
            }
        }
        let output = splice_body_ranges(bytes, &edits, source.limits())?;
        if output == bytes {
            return Ok(Commit::new(
                source.clone(),
                self.source,
                targets.len(),
                Vec::new(),
            ));
        }
        super::ensure_changed_publication_allowed(source)?;
        let candidate = crate::Package::from_bytes_with_options(&output, source.options())?;
        if source.text() != candidate.text() || source.tables().len() != candidate.tables().len() {
            return Err(ambiguous());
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
