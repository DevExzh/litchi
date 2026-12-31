//! Rebase one-based PtgName operands after deleting a BrtName record.

use super::{Record, Splice, formula_offset, read_u32};
use crate::formula::{ParsedFormula, Parser, Token};
use crate::package::error::{Error, Result};
use crate::raw::{Header, Kind, Limits, Records, kind};
use litchi_opc::{OpcPackage, PackURI};
use litchi_sheet::Cell;

/// Return the local operand of an explicitly qualified name. Other
/// supporting links have their own name tables and must stay untouched.
pub(super) fn qualified_name(
    context: Option<&crate::package::formula::Context>,
    token: &Token,
) -> Option<u32> {
    if let Token::ExternalName {
        sheet_index,
        name_index,
    } = token
        && context?.workbook_name_xti(*sheet_index)
    {
        return Some(*name_index);
    }
    None
}

/// A BIFF12 formula may have a reference, value, or array-class name token.
/// This filter only establishes absence. All mutations use parser-proven spans.
fn may_contain_name(bytes: &[u8], removed: u32, count: u32) -> bool {
    for (offset, &tag) in bytes.iter().enumerate() {
        let index = match tag {
            0x23 | 0x43 | 0x63 => offset + 1,
            0x39 | 0x59 | 0x79 => offset + 3,
            _ => continue,
        };
        if let Some(raw) = bytes.get(index..index + 4)
            && let Ok(raw) = <[u8; 4]>::try_from(raw)
            && (removed..=count).contains(&u32::from_le_bytes(raw))
        {
            return true;
        }
    }
    false
}

/// A saved deletion can only rewrite the operands its writer understood.
#[derive(Clone, Copy)]
pub(super) enum Grammar {
    Current,
    Original,
}

impl Grammar {
    fn parser<'a>(self, tokens: &'a [u8], extra: &'a [u8], limits: Limits) -> Parser<'a> {
        match self {
            // The base only helps parse relative operands. We keep their coordinates.
            Self::Current => Parser::with_base_cell_and_extra(tokens, extra, 0, 0, limits),
            Self::Original => Parser::with_extra(tokens, extra, limits),
        }
    }

    fn rules(
        self,
        removal: &Removal<'_>,
        kind: Kind,
        payload: &[u8],
    ) -> Result<Vec<[super::Span<usize>; 2]>> {
        match self {
            Self::Current => crate::sheet::settings::formulas(kind, payload, removal.limits)
                .map_err(|_error| removal.opaque(kind)),
            Self::Original => Err(removal.opaque(kind)),
        }
    }
}

pub(super) struct Removal<'a> {
    removed: u32,
    pub(super) context: Option<&'a crate::package::formula::Context>,
    pub(super) grammar: Grammar,
    count: u32,
    limits: Limits,
    part: &'a PackURI,
    // For a sheet deletion several names can disappear in the same edit.
    pub(super) remap: Option<&'a [u32]>,
}
impl Removal<'_> {
    fn opaque(&self, record: Kind) -> Error {
        Error::OpaqueNameReference {
            part: self.part.clone(),
            record,
        }
    }

    fn formula(
        &self,
        payload: &[u8],
        offset: usize,
        base: usize,
        record: Kind,
        cell: Option<Cell>,
        patches: &mut Vec<Splice>,
    ) -> Result<()> {
        let data = payload
            .get(offset..)
            .ok_or(Error::InvalidFormat("missing parsed formula"))?;
        if !may_contain_name(data, self.removed, self.count) {
            return Ok(());
        }
        let (formula, _) = ParsedFormula::parse(data, self.limits)?;
        self.operands(
            &formula.rgce,
            &formula.rgcb,
            base + offset + 4,
            record,
            cell,
            patches,
        )
    }

    fn operands(
        &self,
        tokens: &[u8],
        extra: &[u8],
        base: usize,
        record: Kind,
        cell: Option<Cell>,
        patches: &mut Vec<Splice>,
    ) -> Result<()> {
        if !may_contain_name(tokens, self.removed, self.count) {
            return Ok(());
        }
        let tokens = self
            .grammar
            .parser(tokens, extra, self.limits)
            .parse_spanned()
            .map_err(|error| match error {
                crate::formula::Error::Wire(source) => Error::Wire(source),
                crate::formula::Error::UnsupportedFeature(_)
                | crate::formula::Error::UnresolvedDependency(_) => self.opaque(record),
                other @ (crate::formula::Error::InvalidFormula(_)
                | crate::formula::Error::InvalidCellReference(_)
                | crate::formula::Error::InvalidLength { .. }
                | crate::formula::Error::Encoding(_)) => other.into(),
            })?;
        for (token, span) in tokens {
            let token = qualified_name(self.context, &token).map_or(token, Token::Name);
            match token {
                Token::Name(index) if index > self.count => return Err(self.opaque(record)),
                Token::Name(index) if index >= self.removed => {
                    let new = self.remap.map_or_else(
                        || if index == self.removed { 0 } else { index - 1 },
                        |map| map[index as usize - 1],
                    );
                    if new == 0 {
                        return Err(Error::ReferencedName {
                            part: self.part.clone(),
                            cell,
                        });
                    }
                    // Only the final four bytes of the token change, keeping BIFF12
                    // record lengths and binary-index offsets intact.
                    let at = base + span.end - 4;
                    patches.push(Splice {
                        span: at..at + 4,
                        bytes: new.to_le_bytes().to_vec(),
                    });
                },
                Token::Unknown(_) => return Err(self.opaque(record)),
                // The name table of a PtgNameX depends on its supporting link.
                Token::ExternalName { name_index, .. }
                    if (self.removed..=self.count).contains(&name_index) =>
                {
                    return Err(self.opaque(record));
                },
                Token::Number(_)
                | Token::String(_)
                | Token::Bool(_)
                | Token::Error(_)
                | Token::Int(_)
                | Token::MissingArg
                | Token::Parenthesis
                | Token::Attribute(_)
                | Token::Array { .. }
                | Token::Memory { .. }
                | Token::CellRef { .. }
                | Token::AreaRef { .. }
                | Token::CellRef3d { .. }
                | Token::AreaRef3d { .. }
                | Token::ReferenceError { .. }
                | Token::BinaryOp(_)
                | Token::UnaryOp(_)
                | Token::Function { .. }
                | Token::Name(_)
                | Token::ExternalName { .. }
                | Token::TableReference(_)
                | Token::PivotName(_) => {},
            }
        }
        Ok(())
    }

    fn references(&self, stream: &[u8], table: bool) -> Result<Vec<Splice>> {
        let mut edits = Vec::new();
        let mut row = None;
        for record in Records::new(stream, self.limits) {
            let record = record?;
            let kind = record.kind();
            let payload = record.payload();
            if !table && kind == kind::ROW_HDR {
                row = Some(read_u32(payload, 0)?);
                continue;
            }
            if !may_contain_name(payload, self.removed, self.count) {
                continue;
            }
            // Only calculated columns and totals have a known formula
            // layout here. Never interpret an unknown table record as a cell.
            if table != matches!(kind, kind::LIST_CC_FMLA | kind::LIST_TR_FMLA) {
                return Err(self.opaque(kind));
            }
            let base = record.offset() + Header::parse(&stream[record.offset()..], self.limits)?.1;
            let offset = match kind {
                kind::FMLA_NUM => 18,
                kind::FMLA_BOOL | kind::FMLA_ERROR => 11,
                kind::FMLA_STRING => 14usize
                    .checked_add(
                        (read_u32(payload, 8)? as usize)
                            .checked_mul(2)
                            .ok_or(Error::InvalidFormat("formula string length overflow"))?,
                    )
                    .ok_or(Error::InvalidFormat("formula string length overflow"))?,
                kind::ARR_FMLA => 17,
                kind::SHR_FMLA => 16,
                kind::LIST_CC_FMLA
                | kind::LIST_TR_FMLA
                | kind::D_VAL
                | kind::BEGIN_CF_RULE
                | kind::CFVO
                | kind::D_VAL14
                | kind::BEGIN_CF_RULE14
                | kind::CFVO14 => {
                    for [tokens, extra] in self.grammar.rules(self, kind, payload)? {
                        if table && extra.end != payload.len() {
                            return Err(self.opaque(kind));
                        }
                        let at = base + tokens.start;
                        self.operands(
                            &payload[tokens],
                            &payload[extra],
                            at,
                            kind,
                            None,
                            &mut edits,
                        )?;
                    }
                    continue;
                },
                // Scalar cells, cell metadata, and worksheet layout records contain no Ptgs.
                kind::CELL_BLANK
                | kind::CELL_RK
                | kind::CELL_ERROR
                | kind::CELL_BOOL
                | kind::CELL_REAL
                | kind::CELL_ST
                | kind::CELL_ISST
                | kind::CELL_R_STRING
                | kind::CELL_META
                | kind::VALUE_META
                | kind::WS_PROP
                | kind::WS_DIM
                | kind::COL_INFO
                | kind::PANE
                | kind::SEL
                | kind::UID => continue,
                _ => return Err(self.opaque(kind)),
            };
            let cell = if matches!(kind, kind::ARR_FMLA | kind::SHR_FMLA) {
                Cell::at(read_u32(payload, 0)?, read_u32(payload, 8)?)?
            } else {
                Cell::at(
                    row.ok_or(Error::InvalidFormat("formula cell precedes the first row"))?,
                    read_u32(payload, 0)?,
                )?
            };
            self.formula(payload, offset, base, kind, Some(cell), &mut edits)?;
        }
        Ok(edits)
    }
}

impl<'a> Removal<'a> {
    pub(super) fn new(part: &'a PackURI, removed: u32, count: u32, limits: Limits) -> Self {
        Self {
            part,
            removed,
            remap: None,
            context: None,
            grammar: Grammar::Current,
            count,
            limits,
        }
    }

    pub(super) fn dependencies(
        &self,
        package: &OpcPackage,
        stream: &[u8],
        records: &[Record],
        deleted: Option<usize>,
        book_edits: &mut Vec<Splice>,
    ) -> Result<Vec<(PackURI, Vec<u8>)>> {
        let removal = self;
        for (index, r) in records.iter().enumerate() {
            if Some(index) == deleted {
                continue;
            }
            let payload = &stream[r.payload.clone()];
            if !may_contain_name(payload, self.removed, self.count) {
                continue;
            }
            if r.kind == kind::NAME {
                removal.formula(
                    payload,
                    formula_offset(payload)?,
                    r.payload.start,
                    r.kind,
                    None,
                    book_edits,
                )?;
            } else if !matches!(
                r.kind,
                kind::BUNDLE_SH
                    | kind::BOOK_VIEW
                    | kind::FILE_VERSION
                    | kind::EXTERN_SHEET
                    | kind::UID
            ) {
                return Err(removal.opaque(r.kind));
            }
        }
        let mut result = Vec::new();
        for part in package.iter_parts() {
            if part.partname() == self.part {
                continue;
            }
            let ty = part.content_type();
            let table = ty.eq_ignore_ascii_case("application/vnd.ms-excel.table");
            if table
                || ty == "application/vnd.ms-excel.worksheet"
                || ty == "application/vnd.ms-excel.macrosheet"
                || ty == "application/vnd.ms-excel.intlmacrosheet"
            {
                let bytes = package.get_part(part.partname())?.blob();
                let removal = Removal {
                    part: part.partname(),
                    ..*removal
                };
                let edits = removal.references(bytes, table)?;
                if !edits.is_empty() {
                    result.push((part.partname().clone(), super::apply_splices(bytes, edits)?));
                }
            } else if ty.starts_with("application/vnd.ms-excel.")
                && !ty.ends_with("+xml")
                && !matches!(
                    ty,
                    "application/vnd.ms-excel.styles"
                        | "application/vnd.ms-excel.sharedStrings"
                        | "application/vnd.ms-excel.calcChain"
                        | "application/vnd.ms-excel.binIndexWs"
                        | "application/vnd.ms-excel.comments"
                        | "application/vnd.ms-excel.chartsheet"
                )
            {
                // A pivot cache, validation extension or other BIFF12 part
                // can own a formula outside the cell/name grammar. Never patch an
                // unproven offset in one of those records.
                let bytes = package.get_part(part.partname())?.blob();
                for r in Records::new(bytes, self.limits) {
                    let r = r?;
                    if may_contain_name(r.payload(), self.removed, self.count) {
                        return Err(Error::OpaqueNameReference {
                            part: part.partname().clone(),
                            record: r.kind(),
                        });
                    }
                }
            }
        }
        Ok(result)
    }
}
