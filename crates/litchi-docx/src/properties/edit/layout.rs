//! Insert or update selected scalar layout properties. There are no clear,
//! replace-content or whole-container plans on this path.

mod guard;

use super::{
    Change, Children, Kind, Plan, Refusal, SpliceError, TABLE_ORDER, leaf, single_value, splice,
    value,
};
use crate::document::{ElementPath, ElementStep, Error, Snapshot};
use crate::namespace::STRICT_WORDPROCESSINGML_NAMESPACE;
use crate::properties::{
    Margins, Merge, TableJustification, TableLayout, Twips, VerticalJc, Width, parse_cell,
    parse_table,
};

const CELL_ORDER: &[&str] = &[
    "cnfStyle",
    "tcW",
    "gridSpan",
    "hMerge",
    "vMerge",
    "tcBorders",
    "shd",
    "noWrap",
    "tcMar",
    "textDirection",
    "tcFitText",
    "vAlign",
    "hideMark",
    "headers",
    "cellIns",
    "cellDel",
    "cellMerge",
    "tcPrChange",
];

const MARGIN_ORDER: &[&str] = &["top", "start", "left", "bottom", "end", "right"];

/// Direct layout assignments for one main-body table or one of its cells.
///
/// Omitted fields leave authored properties alone. Padding is in signed
/// twips. On a table it sets defaults for the cells. On a
/// cell it sets local overrides. Existing logical sides (`start`, `end`)
/// keep their spelling. New sides use the document's conformance class.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct TableLayoutUpdate {
    /// Horizontal alignment of a table.
    pub justification: Option<TableJustification>,
    /// Column sizing algorithm of a table.
    pub layout: Option<TableLayout>,
    /// Vertical alignment of a cell.
    pub vertical_align: Option<VerticalJc>,
    /// Top padding.
    pub top: Option<Twips>,
    /// Left or leading padding.
    pub left: Option<Twips>,
    /// Bottom padding.
    pub bottom: Option<Twips>,
    /// Right or trailing padding.
    pub right: Option<Twips>,
}

fn assign<T: Copy + Eq>(
    changes: &mut Vec<Change>,
    name: &'static str,
    slot: &mut Option<T>,
    requested: Option<T>,
    plan: impl FnOnce(T) -> Plan,
) {
    if let Some(new) = requested
        && *slot != requested
    {
        changes.push(Change {
            local: name,
            plan: Some(plan(new)),
            holds: None,
        });
        *slot = requested;
    }
}

impl Twips {
    /// CT_TblWidth accepts unqualified integers in Transitional documents.
    /// Strict requires a unit. A twip is exactly five hundredths of a point.
    pub(crate) fn table_width_value(self, strict: bool) -> String {
        if !strict {
            return self.0.to_string();
        }
        let sign = if self.0 < 0 { "-" } else { "" };
        let magnitude = self.0.unsigned_abs();
        format!("{sign}{}.{:02}pt", magnitude / 20, (magnitude % 20) * 5)
    }
}

impl TableLayoutUpdate {
    fn has_padding(&self) -> bool {
        self.top.is_some() || self.bottom.is_some() || self.left.is_some() || self.right.is_some()
    }

    fn padding(
        &self,
        changes: &mut Vec<Change>,
        name: &'static str,
        margins: &mut Option<Margins>,
        strict: bool,
    ) -> Result<(), Refusal> {
        if !self.has_padding() {
            return Ok(());
        }
        let m = margins.get_or_insert_default();
        if strict && (m.left.is_some() || m.right.is_some()) {
            return Err(Refusal::TransitionalValue);
        }
        let mut sides = Vec::new();
        let mut side = |local, slot: &mut Option<Width>, requested: Option<Twips>| {
            if let Some(twips) = requested {
                assign(&mut sides, local, slot, Some(Width::Twips(twips)), |_| {
                    leaf([
                        value("w", Kind::Exact, twips.table_width_value(strict)),
                        value("type", Kind::Exact, "dxa".into()),
                    ])
                });
            }
        };
        side("top", &mut m.top, self.top);
        if strict || m.start.is_some() {
            side("start", &mut m.start, self.left);
        } else {
            side("left", &mut m.left, self.left);
        }
        side("bottom", &mut m.bottom, self.bottom);
        if strict || m.end.is_some() {
            side("end", &mut m.end, self.right);
        } else {
            side("right", &mut m.right, self.right);
        }
        if !sides.is_empty() {
            changes.push(Change {
                local: name,
                plan: Some(Plan {
                    attributes: Default::default(),
                    children: Children::Container {
                        order: MARGIN_ORDER,
                        changes: sides,
                    },
                }),
                holds: None,
            });
        }
        Ok(())
    }

    pub(crate) fn rewrite(
        &self,
        document: &Snapshot,
        path: &ElementPath,
    ) -> crate::document::Result<Option<Vec<u8>>> {
        let operation = if matches!(path.steps().last(), Some(ElementStep::Cell(_))) {
            "cell layout edit"
        } else {
            "table layout edit"
        };
        let refused = |reason: Refusal, message| {
            Error::Document(crate::Error::refused(reason.kind(), operation, message))
        };
        let unsupported = |message| refused(Refusal::ComplexContent, message);
        let splice_error = |error| match error {
            SpliceError::Refused(reason) => {
                refused(reason, "cannot safely splice the selected layout property")
            },
            SpliceError::Document(error) => Error::Document(error),
            SpliceError::Transaction(error) => error,
        };
        let target = guard::resolve(document, path, self)
            .map_err(|guard::Unsupported(message)| unsupported(message))?;
        let xml = &document.xml_bytes()[target.range];
        let scope = &target.scope;
        let strict = document.word_namespace().as_bytes() == STRICT_WORDPROCESSINGML_NAMESPACE;
        let invalid_margins = |reason| {
            refused(
                reason,
                "Strict margins cannot use the Transitional left and right elements",
            )
        };
        let mut changes = Vec::new();
        let output = if target.cell {
            if self.justification.is_some() || self.layout.is_some() {
                return Err(refused(
                    Refusal::UnmodelledProperty,
                    "horizontal alignment and sizing apply only to tables",
                ));
            }
            let mut expected = parse_cell(xml, scope)
                .map_err(|_| unsupported("the direct properties could not be read"))?;
            if expected.invalid_properties().next().is_some() {
                return Err(unsupported("a direct cell property is invalid"));
            }
            if expected.vertical_merge == Some(Merge::Continue)
                || expected.horizontal_merge == Some(Merge::Continue)
            {
                return Err(unsupported(
                    "the cell continues a horizontal or vertical merge",
                ));
            }
            self.padding(&mut changes, "tcMar", &mut expected.margins, strict)
                .map_err(invalid_margins)?;
            assign(
                &mut changes,
                "vAlign",
                &mut expected.vertical_align,
                self.vertical_align,
                |v| single_value(Kind::Exact, v.as_str().into()),
            );
            if changes.is_empty() {
                return Ok(None);
            }
            let bytes = splice(
                xml,
                b"tc",
                "tcPr",
                CELL_ORDER,
                &[b"tcMar"],
                &[],
                &changes,
                scope,
            )
            .map_err(splice_error)?;
            if parse_cell(&bytes, scope).ok() != Some(expected) {
                return Err(unsupported(
                    "the rewritten layout does not match the requested properties",
                ));
            }
            bytes
        } else {
            if self.vertical_align.is_some() {
                return Err(refused(
                    Refusal::UnmodelledProperty,
                    "vertical alignment applies only to cells",
                ));
            }
            if strict
                && matches!(
                    self.justification,
                    Some(TableJustification::Left | TableJustification::Right)
                )
            {
                return Err(refused(
                    Refusal::TransitionalValue,
                    "Strict table alignment requires start, center or end",
                ));
            }
            let mut expected = parse_table(xml, scope)
                .map_err(|_| unsupported("the direct properties could not be read"))?;
            if expected.invalid_properties().next().is_some() {
                return Err(unsupported("a direct table property is invalid"));
            }
            assign(
                &mut changes,
                "jc",
                &mut expected.justification,
                self.justification,
                |v| single_value(Kind::Exact, v.as_str().into()),
            );
            assign(
                &mut changes,
                "tblLayout",
                &mut expected.layout,
                self.layout,
                |v| leaf([value("type", Kind::Exact, v.as_str().into())]),
            );
            self.padding(
                &mut changes,
                "tblCellMar",
                &mut expected.cell_margins,
                strict,
            )
            .map_err(invalid_margins)?;
            if changes.is_empty() {
                return Ok(None);
            }
            let bytes = splice(
                xml,
                b"tbl",
                "tblPr",
                TABLE_ORDER,
                &[b"tblCellMar"],
                &[],
                &changes,
                scope,
            )
            .map_err(splice_error)?;
            if parse_table(&bytes, scope).ok() != Some(expected) {
                return Err(unsupported(
                    "the rewritten layout does not match the requested properties",
                ));
            }
            bytes
        };
        Ok(Some(output))
    }
}

#[cfg(test)]
mod tests;
