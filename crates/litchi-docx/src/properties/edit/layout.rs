//! Splice selected scalar layout properties while retaining the surrounding XML.

mod guard;
mod look;

use super::{
    Change, Children, Kind, Plan, Refusal, SpliceError, TABLE_ORDER, leaf, single_value, splice,
    value,
};
use crate::document::{ElementPath, ElementStep, Error, Snapshot};
use crate::namespace::STRICT_WORDPROCESSINGML_NAMESPACE;
use crate::properties::{
    Margins, Merge, TableJustification, TableLayout, TableLook, TextDirection, Twips, VerticalJc,
    Width, parse_cell, parse_table,
};

pub(super) const CELL_ORDER: &[&str] = &[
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

/// Direct table or cell properties applied together in one edit.
///
/// Unspecified values remain unchanged. Only `text_direction`, `cell_width` and the
/// cell fields of `layout` apply to cells. All other fields apply to tables.
#[derive(Clone, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct TablePropertyUpdate {
    /// Alignment, layout algorithm and padding.
    pub layout: TableLayoutUpdate,
    /// Preferred table width in twips or fiftieths of a percent, or automatic.
    pub width: Option<Width>,
    /// Indent from the leading margin, in twips.
    pub indent: Option<Twips>,
    /// Preserve a matching percentage indent from the reader. Word ignores
    /// percentage indents, so edits cannot introduce a new one.
    pub preserve_indent_percent: Option<i64>,
    /// Space between cells, in twips.
    pub cell_spacing: Option<Twips>,
    /// Rows per band of a banded style.
    pub row_band_size: Option<u32>,
    /// Columns per band of a banded style.
    pub column_band_size: Option<u32>,
    /// Nonempty accessible table caption.
    pub caption: Option<String>,
    /// Nonempty accessible table description.
    pub description: Option<String>,
    /// Preferred width of one cell, independent of the table grid.
    pub cell_width: Option<Width>,
    /// Remove the preferred cell width.
    pub clear_cell_width: bool,
    /// Remove the direct table look.
    pub clear_look: bool,
    /// Set right-to-left visual order or clear it for left-to-right.
    pub bidi_visual: Option<bool>,
    /// Conditional formatting. Supply a complete mask or individual flags.
    pub look: TableLook,
    /// Direction of text flow in a cell.
    pub text_direction: Option<TextDirection>,
}

impl std::fmt::Debug for TablePropertyUpdate {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("TablePropertyUpdate")
            .finish_non_exhaustive()
    }
}

pub(crate) fn cell_scope(
    document: &Snapshot,
    path: &ElementPath,
) -> crate::document::Result<crate::namespace::NamespaceBindings> {
    let target = guard::resolve(document, path, None).map_err(|guard::Unsupported(message)| {
        Error::Document(crate::Error::refused(
            Refusal::ComplexContent.kind(),
            "cell format",
            message,
        ))
    })?;
    if !target.cell {
        return Err(Error::Document(crate::Error::refused(
            Refusal::BlockNotFound.kind(),
            "cell format",
            "expected a cell",
        )));
    }
    Ok(target.scope)
}

impl guard::Target {
    fn assign<T: Copy + Eq>(
        &self,
        changes: &mut Vec<Change>,
        name: &'static str,
        slot: &mut Option<T>,
        requested: Option<T>,
        plan: impl FnOnce(T) -> Plan,
    ) {
        if let Some(new) = requested
            && (*slot != requested || self.rounded.contains(&name))
        {
            changes.push(Change {
                local: name,
                plan: Some(plan(new)),
                holds: None,
            });
            *slot = requested;
        }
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
        target: &guard::Target,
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
                target.assign(
                    &mut sides,
                    local,
                    slot,
                    Some(Width::Twips(twips)),
                    |width| width_plan(width, strict),
                );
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
}

pub(super) fn width_plan(width: Width, strict: bool) -> Plan {
    let (kind, raw) = match width {
        Width::Auto => ("auto", Twips(0).table_width_value(strict)),
        Width::Twips(twips) => ("dxa", twips.table_width_value(strict)),
        Width::Percent(n) if strict => ("pct", format!("{}.{:02}%", n / 50, (n % 50) * 2)),
        Width::Percent(n) => ("pct", n.to_string()),
        Width::Nil => ("nil", Twips(0).table_width_value(strict)),
    };
    leaf([
        value("w", Kind::Exact, raw),
        value("type", Kind::Exact, kind.into()),
    ])
}

impl TablePropertyUpdate {
    /// Check the physical size of a caption or description before writing it.
    ///
    /// # Errors
    /// Returns a block limit error when the escaped attribute is too large.
    pub fn validate_alternative_text_size(value: &str) -> crate::Result<()> {
        super::validate_block_attribute(value, None)
    }

    fn has_table_properties(&self) -> bool {
        self.width.is_some()
            || self.indent.is_some()
            || self.preserve_indent_percent.is_some()
            || self.cell_spacing.is_some()
            || self.row_band_size.is_some()
            || self.column_band_size.is_some()
            || self.caption.is_some()
            || self.description.is_some()
            || self.bidi_visual.is_some()
            || self.clear_look
            || self.look != TableLook::default()
    }

    pub(crate) fn rewrite(
        &self,
        document: &Snapshot,
        path: &ElementPath,
    ) -> crate::document::Result<Option<Vec<u8>>> {
        let layout = &self.layout;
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
        let target = guard::resolve(document, path, Some(self))
            .map_err(|guard::Unsupported(message)| unsupported(message))?;
        let xml = &document.xml_bytes()[target.range.clone()];
        let scope = &target.scope;
        let strict = document.word_namespace().as_bytes() == STRICT_WORDPROCESSINGML_NAMESPACE;
        let invalid_margins = |reason| {
            refused(
                reason,
                "Strict margins cannot use the Transitional left and right elements",
            )
        };
        if self.clear_cell_width && self.cell_width.is_some()
            || self.clear_look && self.look != TableLook::default()
        {
            return Err(refused(
                Refusal::InvalidPropertyValue,
                "cannot clear and set the same property",
            ));
        }
        let mut changes = Vec::new();
        let output = if target.cell {
            if self.has_table_properties()
                || layout.justification.is_some()
                || layout.layout.is_some()
            {
                return Err(refused(
                    Refusal::UnmodelledProperty,
                    "table properties cannot be applied to a cell",
                ));
            }
            let mut expected = parse_cell(xml, scope)
                .map_err(|_| unsupported("the direct properties could not be read"))?;
            if expected.invalid_properties().next().is_some() {
                return Err(unsupported("a direct cell property is invalid"));
            }
            if matches!(
                self.cell_width,
                Some(Width::Twips(Twips(..0)) | Width::Percent(..0))
            ) {
                return Err(unsupported("cell width cannot be negative"));
            }
            if self.clear_cell_width && expected.width.take().is_some() {
                changes.push(Change {
                    local: "tcW",
                    plan: None,
                    holds: Some(&[]),
                });
            }
            target.assign(
                &mut changes,
                "tcW",
                &mut expected.width,
                self.cell_width,
                |w| width_plan(w, strict),
            );
            layout
                .padding(
                    &target,
                    &mut changes,
                    "tcMar",
                    &mut expected.margins,
                    strict,
                )
                .map_err(invalid_margins)?;
            if let Some(direction) = self.text_direction {
                let plan = super::direction_plan(direction, strict).map_err(|reason| {
                    refused(reason, "Strict cell text direction requires a Strict token")
                })?;
                target.assign(
                    &mut changes,
                    "textDirection",
                    &mut expected.text_direction,
                    Some(direction),
                    |_| plan,
                );
            }
            target.assign(
                &mut changes,
                "vAlign",
                &mut expected.vertical_align,
                layout.vertical_align,
                |v| single_value(Kind::Exact, v.as_str().into()),
            );
            if changes.is_empty() {
                return Ok(None);
            }
            if expected.vertical_merge == Some(Merge::Continue)
                || expected.horizontal_merge == Some(Merge::Continue)
            {
                return Err(unsupported(
                    "the cell continues a horizontal or vertical merge",
                ));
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
            if layout.vertical_align.is_some()
                || self.text_direction.is_some()
                || self.cell_width.is_some()
                || self.clear_cell_width
            {
                return Err(refused(
                    Refusal::UnmodelledProperty,
                    "vertical alignment and text direction apply only to cells",
                ));
            }
            if strict
                && matches!(
                    layout.justification,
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
            if matches!(
                self.width,
                Some(Width::Nil | Width::Twips(Twips(..0)) | Width::Percent(..0))
            ) || self.cell_spacing.is_some_and(|v| v.0 < 0)
            {
                return Err(unsupported(
                    "table width and cell spacing must be nonnegative or automatic",
                ));
            }
            if let Some(n) = self.preserve_indent_percent
                && (self.indent.is_some() || expected.indent != Some(Width::Percent(n)))
            {
                return Err(refused(
                    Refusal::InvalidPropertyValue,
                    "a new table indent requires twips",
                ));
            }
            if let Some(bidi) = self.bidi_visual {
                super::toggle(
                    &mut changes,
                    "bidiVisual",
                    expected.bidi_visual,
                    bidi.then_some(true),
                );
                expected.bidi_visual = bidi.then_some(true);
            }
            for (local, slot, requested) in [
                (
                    "tblStyleRowBandSize",
                    &mut expected.row_band_size,
                    self.row_band_size,
                ),
                (
                    "tblStyleColBandSize",
                    &mut expected.column_band_size,
                    self.column_band_size,
                ),
            ] {
                target.assign(&mut changes, local, slot, requested, |n| {
                    single_value(Kind::Integer, n.to_string())
                });
            }
            target.assign(&mut changes, "tblW", &mut expected.width, self.width, |v| {
                width_plan(v, strict)
            });
            target.assign(
                &mut changes,
                "jc",
                &mut expected.justification,
                layout.justification,
                |v| single_value(Kind::Exact, v.as_str().into()),
            );
            for (local, slot, requested) in [
                (
                    "tblCellSpacing",
                    &mut expected.cell_spacing,
                    self.cell_spacing,
                ),
                ("tblInd", &mut expected.indent, self.indent),
            ] {
                target.assign(
                    &mut changes,
                    local,
                    slot,
                    requested.map(Width::Twips),
                    |v| width_plan(v, strict),
                );
            }
            target.assign(
                &mut changes,
                "tblLayout",
                &mut expected.layout,
                layout.layout,
                |v| leaf([value("type", Kind::Exact, v.as_str().into())]),
            );
            layout
                .padding(
                    &target,
                    &mut changes,
                    "tblCellMar",
                    &mut expected.cell_margins,
                    strict,
                )
                .map_err(invalid_margins)?;
            if self.clear_look && expected.look.take().is_some() {
                changes.push(Change {
                    local: "tblLook",
                    plan: None,
                    holds: Some(&[]),
                });
            }
            look::apply(self.look, &mut expected.look, &mut changes, strict)
                .map_err(|reason| refused(reason, "invalid table look for this document"))?;
            for (local, slot, requested) in [
                ("tblCaption", &mut expected.caption, &self.caption),
                (
                    "tblDescription",
                    &mut expected.description,
                    &self.description,
                ),
            ] {
                if let Some(text) = requested {
                    if text.is_empty() {
                        return Err(unsupported("table alternative text cannot be empty"));
                    }
                    if text.chars().any(
                        |c| !matches!(c, '\t' | '\r' | '\n' | ' '..='\u{fffd}' | '\u{10000}'..),
                    ) {
                        return Err(unsupported(
                            "table alternative text contains a character forbidden in XML",
                        ));
                    }
                    if slot != requested {
                        // Check the physical attribute here. The transaction
                        // checks the projection of the finished document.
                        Self::validate_alternative_text_size(text)?;
                        changes.push(Change {
                            local,
                            plan: Some(single_value(Kind::Exact, text.clone())),
                            holds: None,
                        });
                        slot.clone_from(requested);
                    }
                }
            }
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
