//! Decide whether an edit of whole lines can change what a formula returns.
//!
//! A stored result is kept only if every reference reads the same cells and
//! every function that sees another address is known not to care.
#![allow(
    clippy::wildcard_enum_match_arm,
    reason = "only the tokens that name cells matter here; the shift refuses unknown ones"
)]

use super::formulas::{Place, Use};
use super::policy::Stream;
use super::results::Effects;
use super::{Action, Result, Shift};
use crate::formula::function_table::BUILTIN_FUNCTIONS;
use crate::formula::{
    BinaryOperator, TableColumns, TableDataType, TableReference, TableRowType, Token,
};
use crate::package::formula::{Context, SupportingLink};
use std::ops::Range;

type Tokens<'a> = &'a [(Token, Range<usize>)];

/// The effect of an edit on one formula or defined name.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(super) struct Name {
    /// It can have another result.
    pub(super) changed: bool,
    /// Lines came, went or changed places inside the area it names.
    pub(super) resized: bool,
    /// It refers to the edited sheet.
    pub(super) applies: bool,
    /// It refers to a cell that has a new address.
    pub(super) moved: bool,
    /// Whether the area it names, if any, is on the edited sheet.
    pub(super) area: Option<bool>,
    /// The formula reads differently.
    pub(super) text: bool,
    /// Its text is stored with a shared or array formula.
    pub(super) group: bool,
}

// Functions of [MS-XLS] 2.5.198.17, which [MS-XLSB] shares. The first group
// skips blank cells and ignores the order of its arguments. The second also
// pairs the cells of several areas, which must keep the same shape.
const AGGREGATES: [u16; 13] = [0, 4, 5, 6, 7, 12, 46, 169, 183, 227, LARGE, SMALL, SUBTOTAL];
const PAIRED: [u16; 5] = [228, SUMIF, SUMIFS, AVERAGEIF, AVERAGEIFS];
const LARGE: u16 = 325;
const SMALL: u16 = 326;
const SUBTOTAL: u16 = 344;
const SUMIFS: u16 = 482;
const AVERAGEIFS: u16 = 484;
const SUMIF: u16 = 345;
const AVERAGEIF: u16 = 483;
const HLOOKUP: u16 = 101;
const VLOOKUP: u16 = 102;
const ROW: u16 = 8;
const COLUMN: u16 = 9;
pub(super) const OFFSET: u16 = 78;
const CELL: u16 = 125;
const INDIRECT: u16 = 148;
const INFO: u16 = 244;
const GETPIVOTDATA: u16 = 358;
/// ISNA, ISERR and ERROR.TYPE tell one error from another.
const ERROR_KINDS: [u16; 3] = [2, 126, 261];
/// A function named by its first operand.
const NAMED: u16 = 255;

/// Takes one cell of an area by the position of the formula.
pub(super) const SINGLE: &str = "SINGLE";
/// The area that the formula in a cell fills.
pub(super) const ANCHOR: &str = "ANCHORARRAY";

/// Functions newer than Excel 2007 that return the same for cells with the
/// same content at another address. The text that FORMULATEXT shows is followed
/// separately.
const FUTURE: &str = "\
    ACOT ACOTH AGGREGATE ANCHORARRAY ARABIC BASE BETA.DIST BETA.INV BINOM.DIST \
    BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW \
    CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST \
    CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P \
    COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST \
    F.DIST.RT F.INV F.INV.RT F.TEST FILTER FLOOR.MATH FLOOR.PRECISE FORECAST.LINEAR \
    FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS HSTACK HYPGEOM.DIST IFNA IFS \
    IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOWEEKNUM LAMBDA LET \
    LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT \
    NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION \
    PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI \
    POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ REDUCE RRI SCAN SEC SECH \
    SEQUENCE SHEET SHEETS SINGLE SKEW.P SORT SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T \
    T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW \
    TRIMRANGE UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEIBULL.DIST WRAPCOLS \
    WRAPROWS XLOOKUP XMATCH XOR Z.TEST";

/// Those that skip blank cells and ignore the order.
const FUTURE_AGGREGATES: &str = "\
    SKEW.P STDEV.P STDEV.S VAR.P VAR.S";

/// The name of a newer function that a token stands for.
pub(super) fn future<'a>(context: &'a Context, token: &Token) -> Option<&'a str> {
    let name = context.defined_names.get(token.name_ordinal()?)?;
    let name = name.strip_prefix("_xlfn.")?;
    Some(name.strip_prefix("_xlws.").unwrap_or(name))
}

pub(super) fn is_own_name(context: &Context, index: u16) -> bool {
    context
        .external_sheets
        .get(usize::from(index))
        .and_then(|x| context.supporting_links.get(x.external_link as usize))
        .is_none_or(|link| {
            matches!(
                link,
                SupportingLink::SelfWorkbook | SupportingLink::SameSheet
            )
        })
}

fn is_skipped(token: &Token) -> bool {
    matches!(token, Token::Attribute(_) | Token::Parenthesis)
}

fn is_area(token: &Token) -> bool {
    matches!(token, Token::AreaRef { .. } | Token::AreaRef3d { .. })
}

fn is_operand(token: &Token) -> bool {
    is_area(token)
        || matches!(
            token,
            Token::Number(_)
                | Token::String(_)
                | Token::Bool(_)
                | Token::Int(_)
                | Token::MissingArg
                | Token::CellRef { .. }
                | Token::CellRef3d { .. }
                | Token::Name(_)
        )
}

/// Values that are equal for areas with the same rows and columns.
fn shape(token: &Token) -> Option<(u32, u32, Option<TableRowType>)> {
    match token {
        Token::AreaRef {
            row_first,
            row_last,
            col_first,
            col_last,
            ..
        }
        | Token::AreaRef3d {
            row_first,
            row_last,
            col_first,
            col_last,
            ..
        } => Some((
            row_last.wrapping_sub(*row_first),
            col_last.wrapping_sub(*col_first),
            None,
        )),
        Token::TableReference(TableReference {
            list_index: Some(id),
            row_type,
            columns: Some(TableColumns::One(_)),
            ..
        }) => Some((*id, 0, Some(row_type.unwrap_or(TableRowType::Data)))),
        _ => None,
    }
}

impl Shift<'_> {
    /// Rewrite the workbook part. A name can use another one that comes later,
    /// so read them until nothing new is found.
    pub(super) fn names(&self, data: &[u8], effects: &mut Effects, part: &str) -> Result<Vec<u8>> {
        const PASSES: usize = 16;
        let count = self.context.defined_names.len();
        effects.names = vec![Name::default(); count];
        effects.shows_text = (self.context.defined_names.iter())
            .any(|name| name.eq_ignore_ascii_case("_xlfn.FORMULATEXT"));
        for _ in 0..PASSES {
            let out = self.rewrite(data, false, effects, &[], Stream::Book, part)?;
            let found = std::mem::take(&mut effects.found);
            if found == effects.names {
                return Ok(out);
            }
            effects.names = found;
        }
        effects.names.fill(Name {
            changed: true,
            applies: true,
            moved: true,
            ..Name::default()
        });
        let out = self.rewrite(data, false, effects, &[], Stream::Book, part)?;
        effects.found.clear();
        Ok(out)
    }

    /// How a token reads the edited sheet, as far as it has no address itself.
    pub(super) fn outline(&self, token: &Token, is_value: bool, effects: &Effects) -> Use {
        let mut usage = Use {
            applies: false,
            moved: false,
            area: false,
            picks: false,
            place: Place::Kept,
            lines: (0, 0),
        };
        match token {
            Token::Name(_) => {
                let name = token.name_ordinal().and_then(|n| effects.names.get(n));
                let Some(name) = name else {
                    usage.applies = true;
                    usage.moved = true;
                    return usage;
                };
                usage.applies = name.applies;
                usage.moved = name.moved;
                usage.area = name.area.is_some();
                usage.picks = is_value && usage.area;
                if name.resized {
                    usage.place = Place::Resized;
                }
            },
            Token::TableReference(t) if t.external.is_none() && !t.invalid => {
                let table = t
                    .list_index
                    .and_then(|id| self.context.tables.iter().find(|t| t.table_id() == id));
                usage.applies = table.is_none_or(|t| t.sheet_index() == self.sheet);
                usage.moved = table.is_none_or(|t| effects.tables.contains(&t.table_id()));
                usage.area = true;
                // An edit of rows does not matter to an area of one row.
                let is_line = if self.rows {
                    matches!(
                        t.row_type,
                        Some(TableRowType::Headers | TableRowType::Totals)
                    )
                } else {
                    matches!(t.columns, Some(TableColumns::One(_)))
                };
                usage.picks = !is_line
                    && (is_value
                        || t.data_type == TableDataType::Value
                        || t.row_type == Some(TableRowType::Current));
            },
            _ => {},
        }
        usage
    }

    /// Note what a defined name stands for after the edit.
    pub(super) fn define(&self, tokens: Tokens<'_>, uses: &[Use], name: &mut Name) {
        name.applies |= uses.iter().any(|u| u.applies);
        name.moved |= uses.iter().any(|u| u.moved);
        name.area = uses.iter().find(|u| u.area).map(|u| u.applies);
        let mut parts = tokens.iter().zip(uses).filter(|((t, _), _)| !is_skipped(t));
        if let (Some(((token, _), usage)), None) = (parts.next(), parts.next())
            && usage.place == Place::Resized
            && (is_area(token) || matches!(token, Token::Name(_)))
        {
            name.resized = true;
        } else {
            name.changed |= self.affects(tokens, uses, None, false, true);
        }
    }

    /// The tab that the last token, INDIRECT, reads. `None` for another token.
    pub(super) fn named_sheet(&self, tokens: Tokens<'_>) -> Option<Option<usize>> {
        let (
            (
                Token::Function {
                    index: INDIRECT, ..
                },
                _,
            ),
            rest,
        ) = tokens.split_last()?
        else {
            return None;
        };
        let mut rest = rest.iter().map(|(t, _)| t).filter(|t| !is_skipped(t));
        let Some(Token::String(text)) = rest.next_back() else {
            return Some(None);
        };
        // The text belongs to a longer expression unless it is alone.
        if rest.next_back().is_some_and(is_operand) {
            return Some(None);
        }
        let sheet = text.rsplit_once('!').map(|(sheet, _)| {
            let bare = sheet.strip_prefix('\'').and_then(|s| s.strip_suffix('\''));
            bare.map_or_else(|| sheet.to_owned(), |s| s.replace("''", "'"))
        });
        Some(sheet.and_then(|sheet| {
            let mut all = self.context.worksheet_names.iter();
            all.position(|name| name.to_lowercase() == sheet.to_lowercase())
        }))
    }

    /// Whether the last token is SUMIF or AVERAGEIF with a third area that can
    /// have another size than the first one. Excel then reads other cells than
    /// the formula names.
    pub(super) fn stretches(&self, tokens: Tokens<'_>) -> bool {
        let Some((
            (
                Token::Function {
                    index: SUMIF | AVERAGEIF,
                    arg_count: 3,
                    ..
                },
                _,
            ),
            rest,
        )) = tokens.split_last()
        else {
            return false;
        };
        let last = rest.iter().rev().find(|(t, _)| !is_skipped(t));
        let Some(size) = last.and_then(|(t, _)| shape(t)) else {
            return true;
        };
        (rest.iter()).any(|(t, _)| {
            matches!(t, Token::Name(_)) || shape(t).is_some_and(|other| other != size)
        }) || rest.iter().filter(|(t, _)| shape(t).is_some()).count() < 2
    }

    /// Whether this edit alone, without its effect on other cells, can change
    /// what a formula returns. `at_edit` tells whether the formula is on the
    /// edited sheet, if that is known, and `still` that its cell stays.
    pub(super) fn affects(
        &self,
        tokens: Tokens<'_>,
        uses: &[Use],
        at_edit: Option<bool>,
        still: bool,
        is_error: bool,
    ) -> bool {
        let moved = uses.iter().any(|u| u.moved);
        let applies = uses.iter().any(|u| u.applies);
        // Which error comes first matters only where one can be seen.
        let ordered = matches!(self.action, Action::Move(_))
            && (is_error
                || tokens.iter().any(|(t, _)| {
                    matches!(t, Token::Function { index, .. } if ERROR_KINDS.contains(index))
                        || future(self.context, t) == Some("IFNA")
                }));
        tokens
            .iter()
            .zip(uses)
            .enumerate()
            .any(|(i, ((token, _), use_))| {
                match token {
                Token::Function {
                    is_command: true, ..
                } => true,
                Token::Function {
                    index, arg_count, ..
                } => match *index {
                    INDIRECT => self
                        .named_sheet(&tokens[..=i])
                        .flatten()
                        .is_none_or(|sheet| sheet == self.sheet),
                    // It reads cells that no token names.
                    OFFSET => applies,
                    ROW | COLUMN if *arg_count == 0 => !still,
                    CELL => {
                        moved
                            && !tokens.iter().any(|(t, _)| {
                                matches!(t, Token::String(s) if s.eq_ignore_ascii_case("filename"))
                            })
                    },
                    ROW | COLUMN | INFO | GETPIVOTDATA => moved,
                    NAMED => moved && !self.is_known(tokens),
                    SUMIF | AVERAGEIF if applies && self.stretches(&tokens[..=i]) => true,
                    _ => {
                        moved && BUILTIN_FUNCTIONS.binary_search_by_key(index, |f| f.0).is_err()
                    },
                },
                // The cells between two ends are not in any token.
                Token::BinaryOp(BinaryOperator::Range) => {
                    moved || applies && matches!(self.action, Action::Move(_))
                },
                Token::BinaryOp(BinaryOperator::Intersection) => moved,
                Token::ExternalName { sheet_index, .. } => is_own_name(self.context, *sheet_index),
                Token::PivotName(_) => true,
                _ => match use_.place {
                    Place::Gone => true,
                    Place::Resized => ordered || !self.ignores_blanks(tokens, uses, i),
                    // One cell of the area is picked by the formula's own line.
                    Place::Kept => {
                        use_.picks && (use_.moved || !still) && at_edit != Some(use_.applies)
                    },
                },
            }
            })
    }

    /// Whether all functions called by name are in [`FUTURE`].
    fn is_known(&self, tokens: Tokens<'_>) -> bool {
        let called = (tokens.iter())
            .filter(|(t, _)| matches!(t, Token::Function { index: NAMED, .. }))
            .count();
        let known = (tokens.iter())
            .filter_map(|(t, _)| future(self.context, t))
            .filter(|name| FUTURE.split(' ').any(|known| known == *name))
            .count();
        known >= called
    }

    /// Whether the function that takes the area at `at` returns the same after
    /// blank lines came or went, or lines changed places, inside the area.
    fn ignores_blanks(&self, tokens: Tokens<'_>, uses: &[Use], at: usize) -> bool {
        let moves = matches!(self.action, Action::Move(_));
        if self.action == Action::Delete && !self.blank {
            return false;
        }
        let mut own = 0;
        let Some((end, index, count)) = tokens[at..]
            .iter()
            .enumerate()
            .find_map(|(n, (t, _))| {
                if is_operand(t) {
                    own += 1;
                    return None;
                }
                match t {
                    t if is_skipped(t) => None,
                    Token::Function {
                        index, arg_count, ..
                    } => Some(Some((at + n, *index, usize::from(*arg_count)))),
                    _ => Some(None),
                }
            })
            .flatten()
        else {
            return false;
        };
        if own > count {
            return false;
        }
        // The operands from the area on are one argument each.
        let position = count - own;
        if AGGREGATES.contains(&index) {
            return match index {
                LARGE | SMALL => position == 0,
                SUBTOTAL => position > 0,
                _ => true,
            };
        }
        let args: Vec<_> = tokens[..end]
            .iter()
            .zip(uses)
            .rev()
            .filter(|((t, _), _)| !is_skipped(t))
            .take(count)
            .collect();
        let Some(((first, _), _)) = args.last() else {
            return false;
        };
        if args.len() < count || !args.iter().all(|((t, _), _)| is_operand(t)) {
            return false;
        }
        if index == NAMED {
            // The first operand is the name of the function.
            let name = future(self.context, first).unwrap_or_default();
            return match name {
                "PERCENTILE.EXC" | "PERCENTILE.INC" | "QUARTILE.EXC" | "QUARTILE.INC" => {
                    position == 1
                },
                "RANK.AVG" | "RANK.EQ" => position == 2,
                // The next one can be the position to look for.
                "AGGREGATE" => position == 3,
                "CONCAT" | "MODE.SNGL" => !moves,
                _ => FUTURE_AGGREGATES.split(' ').any(|n| n == name),
            };
        }
        if args.iter().any(|((t, _), _)| matches!(t, Token::Name(_))) {
            return false;
        }
        if index == if self.rows { VLOOKUP } else { HLOOKUP } {
            // Only the searched line grows; the picked one keeps its number.
            // An approximate search takes another path through more lines.
            let is_exact = count == 4
                && args.first().is_some_and(|((t, _), _)| match t {
                    Token::Bool(approximate) => !approximate,
                    Token::Int(n) => *n == 0,
                    _ => false,
                });
            return !moves && position == 1 && is_exact;
        }
        // A blank condition matches other cells than none does.
        let is_condition = |position: usize| match index {
            SUMIF | AVERAGEIF => position == 1,
            SUMIFS | AVERAGEIFS => position > 0 && position.is_multiple_of(2),
            _ => false,
        };
        if (args.iter().rev().enumerate()).any(|(i, ((t, _), _))| is_area(t) && is_condition(i)) {
            return false;
        }
        let mut areas = args.iter().filter(|((t, _), _)| is_area(t)).map(|(_, u)| u);
        PAIRED.contains(&index)
            && (count < 3 || !matches!(index, SUMIF | AVERAGEIF) || areas.clone().count() == 2)
            && areas.all(|u| u.place == Place::Resized && u.lines == uses[at].lines)
    }
}
