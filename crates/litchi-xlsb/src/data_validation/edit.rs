//! Immutable data-validation edits of an XLSB [`Package`].
//!
//! A worksheet stores its classic validations in one `BrtBeginDVals`
//! collection: each validation is a `BrtDVal` record, optionally preceded by
//! its `BrtDValList` override. [`Edit`] lists, adds, replaces and removes
//! classic validations one at a time; the collection header's count is
//! updated in place, every other record keeps its bytes, the collection is
//! created with the first validation and removed with the last. Office 2013
//! `BrtDVal14` validations are not listed here and keep their bytes.
//! [`Edit::commit`] returns a [`Commit`] with the new package, the
//! reversible [`Patch`] and the [`Diagnostics`];
//! [`Package::apply_data_validations`] replays a patch.
//!
//! ```
//! use litchi_xlsb::Package;
//! use litchi_xlsb::data_validation::Validation;
//!
//! # fn main() -> Result<(), litchi_xlsb::package::PackageError> {
//! let package = Package::new()?;
//! let mut edit = package.edit_data_validations()?;
//! let mut list = Validation::new(3, "A1:A9".to_owned());
//! list.formula1 = Some("\"a,b\"".to_owned());
//! assert_eq!(edit.add(0, list)?, 0);
//! let after = edit.commit()?.into_package();
//! let validations = after.edit_data_validations()?.validations(0)?;
//! assert_eq!(validations[0].cell_ranges, "A1:A9");
//! # Ok(())
//! # }
//! ```

use std::ops::Range;

use super::prelude::{Prelude, Step};
use super::{RecordKind, Validation};
use crate::formula::{ParsedFormula, Parser};
use crate::package::Package;
use crate::package::error::Result;
use crate::part_edit::{
    Rank, SheetLayout, Staged, family, invalid, record_with_limits, snapshot_options, splice,
};
use crate::raw::{Records, kind};

family!("data-validation");
snapshot_options!("data-validation");

/// A bounded dimension of this family.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum LimitKind {
    /// Classic validations of one worksheet ([`MAX_VALIDATIONS`]).
    Validations,
}

/// The most classic validations one collection holds.
pub const MAX_VALIDATIONS: usize = 65_534;

/// A staged data-validation edit. Dropping it discards it.
#[derive(Debug, Clone)]
pub struct Edit {
    staged: Staged,
    options: EditOptions,
}

impl Package {
    /// Start a data-validation edit.
    ///
    /// # Errors
    ///
    /// Returns the workbook materialization errors of this package.
    pub fn edit_data_validations(&self) -> Result<Edit> {
        self.edit_data_validations_with_options(EditOptions::default())
    }

    /// Start a data-validation edit with an explicit retained-payload ceiling.
    pub fn edit_data_validations_with_options(&self, options: EditOptions) -> Result<Edit> {
        Ok(Edit {
            staged: Staged::of_package(self)?,
            options,
        })
    }

    /// Apply a data-validation patch to a new package; this one is
    /// unchanged.
    ///
    /// # Errors
    ///
    /// Returns [`Error::PatchConflict`] when this package is not the patch's
    /// before state and [`Error::Signed`] for a changed patch of a signed
    /// workbook.
    pub fn apply_data_validations(&self, patch: &Patch) -> Result<Commit> {
        Ok(Commit::new((patch.0.apply(self)?, patch.0.clone())))
    }
}

/// The record spans of a classic validation collection.
struct Collection {
    unit: Range<usize>,
    header_payload: Vec<u8>,
    items: Vec<Item>,
    end: Range<usize>,
}

struct Item {
    span: Range<usize>,
    prefix: Range<usize>,
    opaque: Vec<Range<usize>>,
}

fn collection(
    bytes: &[u8],
    layout: &SheetLayout,
    raw_limits: crate::raw::Limits,
) -> Result<Option<Collection>> {
    let mut units = layout.units_of(kind::BEGIN_D_VALS);
    let Some(unit) = units.next() else {
        return Ok(None);
    };
    if units.next().is_some() {
        return Err(invalid(
            "a worksheet has more than one validation collection",
        ));
    }
    let base = unit.span.start;
    let mut records = Records::new(&bytes[unit.span.clone()], raw_limits);
    let header = records
        .next()
        .transpose()?
        .ok_or_else(|| invalid("an empty validation collection"))?;
    let header_payload = header.payload().to_vec();
    let mut items = Vec::new();
    let mut pending: Option<usize> = None;
    let mut alternate_start = None;
    let mut opaque = Vec::new();
    let mut prelude = Prelude::default();
    let mut end = None;
    while let Some(item) = records.next() {
        let item = item?;
        let start = base + item.offset();
        let stop = base + records.offset();
        match prelude.feed(item.kind(), item.payload(), raw_limits)? {
            Step::Begin => {
                pending.get_or_insert(start);
                alternate_start = Some(start);
                continue;
            },
            Step::Content => continue,
            Step::End { list } => {
                let begin = alternate_start
                    .take()
                    .ok_or_else(|| invalid("unmatched alternate end"))?;
                if !list {
                    opaque.push(begin..stop);
                }
                continue;
            },
            Step::BareList => {
                pending.get_or_insert(start);
                continue;
            },
            Step::Other => {},
        }
        if item.kind() == kind::D_VAL {
            let _ = prelude.take_list()?;
            if items.len() >= MAX_VALIDATIONS {
                return Err(invalid("too many validations"));
            }
            let begin = pending.take().unwrap_or(start);
            items.push(Item {
                span: begin..stop,
                prefix: begin..start,
                opaque: std::mem::take(&mut opaque),
            });
        } else if item.kind() == kind::END_D_VALS {
            prelude.finish()?;
            end = Some(start..stop);
        } else {
            return Err(invalid(
                "a validation collection holds an unexpected record",
            ));
        }
    }
    let end = end.ok_or_else(|| invalid("a validation collection has no end"))?;
    if header_payload.len() != 18 {
        return Err(invalid("a validation collection header is not 18 bytes"));
    }
    let declared = u32::from_le_bytes(header_payload[14..18].try_into().unwrap());
    if usize::try_from(declared).ok() != Some(items.len()) {
        return Err(invalid("validation count does not match its records"));
    }
    Ok(Some(Collection {
        unit: unit.span.clone(),
        header_payload,
        items,
        end,
    }))
}

impl Edit {
    /// Discard every staged change.
    pub fn reset(&mut self) {
        self.staged.reset();
    }

    /// The staged classic validations of the worksheet at complete-catalog
    /// position `sheet`, in stream order.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing or non-worksheet tab or a malformed
    /// stream.
    pub fn validations(&self, sheet: usize) -> Result<Vec<Validation>> {
        let worksheet = self.staged.worksheet(sheet)?;
        Ok(classic(
            self.staged.feature_pass(&worksheet, sheet)?.validations,
        ))
    }

    /// Rewrite the collection with `items` (the exact bytes of each kept or
    /// new validation).
    fn publish(&mut self, sheet: usize, change: Change) -> Result<bool> {
        let worksheet = self.staged.worksheet(sheet)?;
        let bytes = self.staged.blob(&worksheet)?;
        let raw_limits = self.staged.raw_limits();
        let layout = SheetLayout::scan_with_limits(bytes, raw_limits)?;
        let current = collection(bytes, &layout, raw_limits)?;
        let mut items: Vec<Vec<u8>> = current
            .as_ref()
            .map(|collection| {
                collection
                    .items
                    .iter()
                    .map(|item| bytes[item.span.clone()].to_vec())
                    .collect()
            })
            .unwrap_or_default();
        match change {
            Change::Add(encoded) => {
                if items.len() >= MAX_VALIDATIONS {
                    return Err(invalid("the worksheet holds the most validations it can"));
                }
                items.push(encoded);
            },
            Change::Set(index, encoded, keep_list) => {
                let source = current
                    .as_ref()
                    .and_then(|collection| collection.items.get(index))
                    .ok_or_else(|| invalid("the validation is missing"))?;
                let mut replacement = Vec::new();
                if keep_list {
                    replacement.extend_from_slice(&bytes[source.prefix.clone()]);
                    let start = Records::new(&encoded, raw_limits)
                        .find_map(|record| match record {
                            Ok(record) if record.kind() == kind::D_VAL => Some(Ok(record.offset())),
                            Ok(_) => None,
                            Err(error) => Some(Err(error)),
                        })
                        .transpose()?
                        .ok_or_else(|| invalid("encoded validation is missing"))?;
                    replacement.extend_from_slice(&encoded[start..]);
                } else {
                    for span in &source.opaque {
                        replacement.extend_from_slice(&bytes[span.clone()]);
                    }
                    replacement.extend_from_slice(&encoded);
                }
                let slot = items
                    .get_mut(index)
                    .ok_or_else(|| invalid("the validation is missing"))?;
                if *slot == replacement {
                    return Ok(false);
                }
                *slot = replacement;
            },
            Change::Remove(index) => {
                if index >= items.len() {
                    return Err(invalid("the validation is missing"));
                }
                items.remove(index);
            },
        }
        let replacement = if items.is_empty() {
            Vec::new()
        } else {
            let count =
                u32::try_from(items.len()).map_err(|_overflow| invalid("too many validations"))?;
            let (header, end) = match &current {
                Some(collection) => {
                    let mut payload = collection.header_payload.clone();
                    payload[14..18].copy_from_slice(&count.to_le_bytes());
                    (
                        record_with_limits(kind::BEGIN_D_VALS, &payload, raw_limits)?,
                        bytes[collection.end.clone()].to_vec(),
                    )
                },
                None => {
                    let mut payload = vec![0u8; 18];
                    payload[14..18].copy_from_slice(&count.to_le_bytes());
                    (
                        record_with_limits(kind::BEGIN_D_VALS, &payload, raw_limits)?,
                        record_with_limits(kind::END_D_VALS, &[], raw_limits)?,
                    )
                },
            };
            // The header keeps every field but its count.
            let mut out = header;
            for item in &items {
                out.extend_from_slice(item);
            }
            out.extend(end);
            out
        };
        let span = match &current {
            Some(collection) => collection.unit.clone(),
            None => {
                let at = layout.insertion(Rank::DataValidations);
                at..at
            },
        };
        let updated = splice(bytes, span, &replacement);
        self.staged.replace_worksheet(&worksheet, updated)
    }

    /// Append a classic validation; returns its position.
    ///
    /// # Errors
    ///
    /// Returns an error for a validation the record cannot encode (an
    /// Office 2013 record kind, an invalid range list or formula), more
    /// than [`MAX_VALIDATIONS`], or a changed edit of a signed workbook.
    pub fn add(&mut self, sheet: usize, validation: Validation) -> Result<usize> {
        let encoded = encode(&validation, self.staged.raw_limits(), [false; 2])?;
        let index = self.validations(sheet)?.len();
        self.publish(sheet, Change::Add(encoded))?;
        Ok(index)
    }

    /// Replace the classic validation at `index`. Returns whether anything
    /// changed.
    ///
    /// # Errors
    ///
    /// The errors of [`Self::add`], and an error for a missing position.
    pub fn set(&mut self, sheet: usize, index: usize, mut validation: Validation) -> Result<bool> {
        let existing = self.validations(sheet)?;
        let previous = existing
            .get(index)
            .ok_or_else(|| invalid("the validation is missing"))?;
        // A displayed expression can include grouping supplied by the reader.
        // Reuse its tokens only when the origin and interpretation still match.
        if previous.cell_ranges == validation.cell_ranges
            && previous.validation_type == validation.validation_type
            && previous.string_list == validation.string_list
        {
            let limits = self.staged.raw_limits();
            if validation.formula1_binary.is_none()
                && previous.formula1 == validation.formula1
                && previous.list_formula == validation.list_formula
            {
                validation.formula1_binary = reusable(
                    &previous.cell_ranges,
                    previous.formula1_binary.as_ref(),
                    limits,
                );
            }
            if validation.formula2_binary.is_none() && previous.formula2 == validation.formula2 {
                validation.formula2_binary = reusable(
                    &previous.cell_ranges,
                    previous.formula2_binary.as_ref(),
                    limits,
                );
            }
        }
        let retained = retained_operands(previous, &validation);
        // Excel stores relative references as offsets from the origin. A rule
        // that only moves keeps the displayed text, so its offsets change.
        if let (Some(from), Some(to)) = (
            origin(&previous.cell_ranges),
            origin(&validation.cell_ranges),
        ) && from != to
        {
            let limits = self.staged.raw_limits();
            if retained[0]
                && let Some(formula) = &mut validation.formula1_binary
            {
                rebase(formula, from, to, limits);
            }
            if retained[1]
                && let Some(formula) = &mut validation.formula2_binary
            {
                rebase(formula, from, to, limits);
            }
        }
        if previous == &validation {
            return Ok(false);
        }
        let keep_list = previous.list_formula == validation.list_formula;
        let encoded = encode(&validation, self.staged.raw_limits(), retained)?;
        self.publish(sheet, Change::Set(index, encoded, keep_list))
    }

    /// Remove the classic validation at `index`.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing position, a malformed stream or a
    /// changed edit of a signed workbook.
    pub fn remove(&mut self, sheet: usize, index: usize) -> Result<()> {
        self.publish(sheet, Change::Remove(index)).map(|_| ())
    }

    /// Validate the staged package and publish it.
    ///
    /// # Errors
    ///
    /// Returns the workbook validation errors of the staged package.
    pub fn commit(self) -> Result<Commit> {
        Ok(Commit::new(self.staged.commit_with_snapshot_limit(
            self.options.max_snapshot_bytes_value(),
        )?))
    }
}

enum Change {
    Add(Vec<u8>),
    Set(usize, Vec<u8>, bool),
    Remove(usize),
}

pub(crate) fn classic(validations: Vec<Validation>) -> Vec<Validation> {
    validations
        .into_iter()
        .filter(|validation| validation.record_kind == RecordKind::Classic)
        .collect()
}

/// The row and column relative references of a rule count from: the top left
/// cell of its first range, also when another range starts before it.
fn origin(ranges: &str) -> Option<(u32, u32)> {
    let first = crate::formula::Range::parse_a1(ranges.split_whitespace().next()?).ok()?;
    Some((first.row_first, first.col_first))
}

fn token_spans(
    formula: &ParsedFormula,
    (row, column): (u32, u32),
    limits: crate::raw::Limits,
) -> Option<Vec<Range<usize>>> {
    let tokens =
        Parser::with_base_cell_and_extra(&formula.rgce, &formula.rgcb, row, column, limits)
            .parse_spanned()
            .ok()?;
    Some(tokens.into_iter().map(|(_, span)| span).collect())
}

/// Keep the cells the offset tokens refer to when the origin moves. A
/// formula that cannot be read keeps its tokens.
fn rebase(
    formula: &mut ParsedFormula,
    from: (u32, u32),
    to: (u32, u32),
    limits: crate::raw::Limits,
) {
    const ROW: u32 = litchi_sheet::formula::MAX_ROW;
    const COLUMN: u32 = litchi_sheet::formula::MAX_COLUMN;
    for span in token_spans(formula, from, limits).unwrap_or_default() {
        let token = &mut formula.rgce[span];
        // PtgRefN and PtgAreaN: the rows, then the columns whose two high
        // bits say which axes are relative.
        let ends = match (token[0] & 0x1f, token.len()) {
            (0x0c, 7) => 1,
            (0x0d, 13) => 2,
            _ => continue,
        };
        for end in 0..ends {
            let row_at = 1 + 4 * end;
            let column_at = 1 + 4 * ends + 2 * end;
            let field = u16::from_le_bytes([token[column_at], token[column_at + 1]]);
            if field & 0x8000 != 0 {
                let mut row = [0; 4];
                row.copy_from_slice(&token[row_at..row_at + 4]);
                let row = u32::from_le_bytes(row)
                    .wrapping_add(from.0)
                    .wrapping_sub(to.0)
                    & ROW;
                token[row_at..row_at + 4].copy_from_slice(&row.to_le_bytes());
            }
            if field & 0x4000 != 0 {
                let column = u32::from(field).wrapping_add(from.1).wrapping_sub(to.1) & COLUMN;
                let field = (field & 0xc000) | column as u16;
                token[column_at..column_at + 2].copy_from_slice(&field.to_le_bytes());
            }
        }
    }
}

fn reusable(
    ranges: &str,
    formula: Option<&ParsedFormula>,
    limits: crate::raw::Limits,
) -> Option<ParsedFormula> {
    let formula = formula?;
    // Older writers used cell tokens for relative operands. Recompile those
    // even when the displayed A1 text matches, so Office gets the offsets.
    for span in token_spans(formula, origin(ranges)?, limits)? {
        let bytes = &formula.rgce[span];
        match bytes[0] & 0x1f {
            4 if bytes.len() == 7 && bytes[6] & 0xc0 != 0 => return None,
            5 if bytes.len() == 13 && (bytes[10] | bytes[12]) & 0xc0 != 0 => return None,
            _ => {},
        }
    }
    Some(formula.clone())
}

/// Compare before rebase changes the offsets. For text-only assignments
/// the compiler may add grouping parentheses to a retained expression.
pub(crate) fn retained_operands(previous: &Validation, next: &Validation) -> [bool; 2] {
    [
        previous.formula1 == next.formula1
            && previous.string_list == next.string_list
            && previous.list_formula == next.list_formula
            && (next.formula1_binary.is_none() || next.formula1_binary == previous.formula1_binary),
        previous.formula2 == next.formula2
            && (next.formula2_binary.is_none() || next.formula2_binary == previous.formula2_binary),
    ]
}

fn encode(
    validation: &Validation,
    limits: crate::raw::Limits,
    retained: [bool; 2],
) -> Result<Vec<u8>> {
    if validation.record_kind != RecordKind::Classic {
        return Err(invalid(
            "only classic validations are authored; BrtDVal14 records are kept as they are",
        ));
    }
    crate::writer::data_validation::encode_classic_records(validation, limits, retained)
}

#[cfg(test)]
mod tests {
    use crate::Package;
    use crate::data_validation::Validation;

    #[test]
    fn validation_references_use_the_first_range_as_origin() {
        let package = Package::new().unwrap();
        let mut edit = package.edit_data_validations().unwrap();
        let mut custom = Validation::new(7, "I2:I4".to_owned());
        custom.formula1 = Some("MOD(I2,2)=0".to_owned());
        edit.add(0, custom).unwrap();
        let mut bounds = Validation::new(1, "D5:D9 A1".to_owned());
        bounds.formula1 = Some("$A1".to_owned());
        bounds.formula2 = Some("SUM(B$2:$C3)".to_owned());
        edit.add(0, bounds).unwrap();
        let after = edit.commit().unwrap().into_package();
        let rules = after
            .edit_data_validations()
            .unwrap()
            .validations(0)
            .unwrap();
        // Excel's custom rule in excel-interaction-print.xlsb uses PtgRefN.
        assert_eq!(
            rules[0].formula1_binary.as_ref().unwrap().rgce,
            [
                0x4c, 0, 0, 0, 0, 0, 0xc0, 0x1e, 2, 0, 0x41, 0x27, 0, 0x1e, 0, 0, 0x0b
            ]
        );
        let mut same = rules[0].clone();
        same.formula1_binary = None;
        let mut edit = after.edit_data_validations().unwrap();
        assert!(!edit.set(0, 0, same).unwrap());
        assert_eq!(rules[1].formula1.as_deref(), Some("$A1"));
        assert_eq!(rules[1].formula2.as_deref(), Some("SUM(B$2:$C3)"));
        assert_eq!(
            rules[1].formula1_binary.as_ref().unwrap().rgce,
            [0x4c, 0xfc, 0xff, 0x0f, 0, 0, 0x80]
        );
        assert_eq!(rules[1].formula2_binary.as_ref().unwrap().rgce[0], 0x2d);
    }

    #[test]
    fn a_moved_rule_keeps_the_text_of_its_formulas() {
        let mut edit = Package::new().unwrap().edit_data_validations().unwrap();
        let rule = |range: &str| {
            let mut rule = Validation::new(1, range.to_owned());
            rule.formula1 = Some("$A1+B$2+XFD1048576".to_owned());
            rule.formula2 = Some("SUM(C4:$E6)+$F$7".to_owned());
            rule
        };
        edit.add(0, rule("D5:D9")).unwrap();
        let source = edit.commit().unwrap().into_package();
        for range in ["J20", "A1:B2 D5", "XFD1048576"] {
            let mut edit = source.edit_data_validations().unwrap();
            let before = edit.validations(0).unwrap().remove(0);
            let mut moved = before.clone();
            moved.cell_ranges = range.to_owned();
            assert!(edit.set(0, 0, moved).unwrap());
            let after = edit.commit().unwrap().into_package();
            let mut edit = after.edit_data_validations().unwrap();
            let after = edit.validations(0).unwrap().remove(0);
            assert_eq!(after.cell_ranges, range);
            assert_eq!(after.formula1, before.formula1, "{range}");
            assert_eq!(after.formula2, before.formula2, "{range}");
            // The tokens are the ones the text compiles to at the new place.
            edit.remove(0, 0).unwrap();
            edit.add(0, rule(range)).unwrap();
            let typed = edit.validations(0).unwrap().remove(0);
            assert_eq!(after.formula1_binary, typed.formula1_binary, "{range}");
            assert_eq!(after.formula2_binary, typed.formula2_binary, "{range}");
        }
    }

    #[test]
    fn add_set_remove_replay() {
        let package = Package::new().unwrap();
        let mut edit = package.edit_data_validations().unwrap();
        let mut whole = Validation::new(1, "B2:B5".to_owned());
        whole.operator = 4;
        whole.formula1 = Some("10".to_owned());
        let mut list = Validation::new(3, "A1:A9".to_owned());
        list.formula1 = Some("\"a,b\"".to_owned());
        assert_eq!(edit.add(0, whole).unwrap(), 0);
        assert_eq!(edit.add(0, list).unwrap(), 1);
        let (after, patch) = edit.commit().unwrap().into_parts();
        let read = after
            .edit_data_validations()
            .unwrap()
            .validations(0)
            .unwrap();
        assert_eq!(read.len(), 2);
        assert_eq!(read[0].cell_ranges, "B2:B5");
        assert_eq!(read[0].formula1.as_deref(), Some("10"));
        assert_eq!(read[1].validation_type, 3);
        assert_eq!(
            package
                .apply_data_validations(&patch)
                .map(|commit| commit.into_package())
                .unwrap()
                .to_bytes()
                .unwrap(),
            after.to_bytes().unwrap()
        );
        let workbook = after.workbook().unwrap();
        let grid = workbook.grid(0usize).unwrap().unwrap();
        assert_eq!(grid.worksheet().data_validations().len(), 2);

        let mut edit = after.edit_data_validations().unwrap();
        let mut changed = read[0].clone();
        changed.error_text = Some("too small".to_owned());
        assert!(edit.set(0, 0, changed).unwrap());
        assert!(!edit.set(0, 1, read[1].clone()).unwrap());
        let set = edit.commit().unwrap().into_package();
        let read = set.edit_data_validations().unwrap().validations(0).unwrap();
        assert_eq!(read[0].error_text.as_deref(), Some("too small"));

        let mut edit = set.edit_data_validations().unwrap();
        edit.remove(0, 0).unwrap();
        edit.remove(0, 0).unwrap();
        let removed = edit.commit().unwrap().into_package();
        assert_eq!(removed.to_bytes().unwrap(), package.to_bytes().unwrap());
    }
}
