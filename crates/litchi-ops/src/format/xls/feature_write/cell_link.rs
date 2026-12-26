//! Cell hyperlink assignments shared by cell insertion and link changes.
use super::super::spec::{CellKey, LINK_TABLE};
use super::{Code, Operation, Props, Result, SemanticLimits, WriteCommit, Xls, error, native};
use litchi_xls::cell_values::Reference;

impl Xls {
    pub(in crate::format::xls) fn apply_cell_link(
        &self,
        sheet: usize,
        at: Reference,
        props: &Props<'_>,
        prior: Option<WriteCommit>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        let mut values = [None, None, None];
        let mut wires = ["link", "tooltip", "display"];
        let mut staged = 0usize;
        let op = if prior.is_some() {
            Operation::Add
        } else {
            Operation::Set
        };
        for (input, value) in props.iter() {
            let key = input.as_str();
            let (slot, entry) = LINK_TABLE.resolve(key)?;
            if values[slot].is_some() {
                return Err(error(
                    Code::InvalidArgument,
                    "a property was assigned more than once",
                )
                .with_property_wire(key));
            }
            let mut text = entry
                .prepare(op, value, |_, v| {
                    Ok(v.map_or_else(String::new, |t| t.to_string()))
                })
                .map_err(|e| e.with_property_wire(key))?;
            if slot == 0 {
                // Match the worksheet hyperlink form Sheet!A1. A path
                // with a fragment still needs a file moniker.
                if text.eq_ignore_ascii_case("none") {
                    text.clear();
                } else if !text.contains(['#', ':', '/', '\\'])
                    && text
                        .rsplit_once('!')
                        .is_some_and(|(s, t)| !s.is_empty() && !t.is_empty())
                {
                    text.insert(0, '#');
                }
            }
            staged = staged.saturating_add(text.len() + size_of::<String>());
            if staged > limits.max_staged_bytes() {
                return Err(super::super::write::staged_limit(
                    staged,
                    limits.max_staged_bytes(),
                ));
            }
            wires[slot] = key;
            values[slot] = Some(text);
        }
        let [target, tooltip, display] = values;
        let remaining = limits
            .max_snapshot_bytes()
            .saturating_sub(prior.as_ref().map_or(0, |c| c.snapshot_bytes));
        let base = prior.as_ref().map_or(self, |c| &c.after);
        let mut edit = base.feature_edit(remaining)?;
        edit.set_cell_hyperlink(
            sheet,
            at,
            target.as_deref(),
            tooltip.as_deref(),
            display.as_deref(),
        )
        .map_err(|e| {
            let field = match &e {
                litchi_xls::sheet_features::edit::Error::Refused(r) => {
                    LINK_TABLE.lookup(r.operation()).map(|(i, _)| i)
                },
                _ => None,
            };
            let index = field.unwrap_or_else(|| {
                if tooltip
                    .as_ref()
                    .is_some_and(|v| v.contains('\0') || v.encode_utf16().count() > 255)
                {
                    1
                } else if target.is_some() {
                    0
                } else if display.is_some() {
                    2
                } else {
                    1
                }
            });
            let e = native(e);
            if matches!(
                e.code(),
                Code::UnsupportedCapability | Code::UnsupportedType | Code::DocumentProtected
            ) {
                return error(Code::UnsupportedProperty, e.message())
                    .with_property_wire(wires[index]);
            }
            e.with_property_wire(wires[index])
        })?;
        if let Some(commit) = prior {
            return commit.with_features(edit, limits);
        }
        self.publish_features(edit.commit().map_err(native)?, limits)
    }
}

/// Compare both representations before staging any other changes. Writing
/// back the formatted cell value must not replace an independent HLink label.
pub(in crate::format::xls) fn visible_label(
    file: &Xls,
    sheet: usize,
    at: Reference,
    props: &mut Props<'_>,
) -> Result<Option<String>> {
    let (key, value) = {
        let mut fields = props
            .iter()
            .filter(|(k, _)| k.eq_ignore_ascii_case("display"));
        let Some((key, value)) = fields.next() else {
            return Ok(None);
        };
        if fields.next().is_some() {
            return Err(error(Code::InvalidArgument, "duplicate hyperlink display")
                .with_property_wire(key.as_str()));
        }
        (key, value)
    };
    let Some(text) = value.as_text() else {
        return Ok(None);
    };
    super::super::write::validate_cell_text(text)?;
    let Some(handle) = super::super::owner::SheetHandle::at(file, sheet)? else {
        return Ok(None);
    };
    let ws = handle.eager_worksheet()?;
    if let Some(cell) = ws.get_cell(at.row().into(), at.column().into()) {
        let node = super::Node::eager_cell(
            file,
            sheet,
            litchi_xls::worksheet::StoredCellView::Cell(cell),
        );
        let original = node.dump_cell()?;
        let value = original.get(CellKey::Display);
        let visible = value.as_ref().and_then(|v| v.as_str()).unwrap_or_default();
        if visible == text {
            let link = original.get(CellKey::Link);
            if !props.iter().any(|(k, v)| {
                LINK_TABLE.lookup(k.as_str()).is_some_and(|(i, _)| i == 0)
                    && link.as_ref().is_none_or(|old| v.as_text() != old.as_str())
            }) {
                props.retain(&mut |key, _| !key.eq_ignore_ascii_case("display"));
            }
            return Ok(None);
        }
        if text.is_empty() {
            return Ok(None);
        }
        if !visible.is_empty()
            && ws.hyperlinks().iter().any(|h| {
                h.range().first_row() == at.row()
                    && h.range().first_column() == at.column()
                    && h.display_name() == Some(text)
            })
        {
            return Ok(None);
        }
        if litchi_core::sheet::Cell::is_formula(cell) {
            return Err(error(
                Code::UnsupportedProperty,
                "display cannot replace a formula",
            )
            .with_property_wire(key.as_str()));
        }
    }
    Ok((!text.is_empty()).then(|| text.to_owned()))
}
