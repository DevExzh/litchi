//! Cell hyperlink assignments shared by cell insertion and link changes.
use super::super::spec::{CellKey, LINK_TABLE};
use super::{
    Code, Operation, Props, Result, SemanticLimits, WriteCommit, Xls, admit, error, native,
};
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
        let mut target = None;
        let mut tooltip = None;
        let mut display = None;
        let mut staged = 0usize;
        let op = if prior.is_some() {
            Operation::Add
        } else {
            Operation::Set
        };
        for (key, _, arg) in admit(&LINK_TABLE, op, props)? {
            let text = arg.text().unwrap_or_default();
            staged = staged.saturating_add(text.len() + size_of::<String>());
            if staged > limits.max_staged_bytes() {
                return Err(super::super::write::staged_limit(
                    staged,
                    limits.max_staged_bytes(),
                ));
            }
            match key {
                CellKey::Link => {
                    target = Some(if text.eq_ignore_ascii_case("none") {
                        String::new()
                    } else {
                        text
                    })
                },
                CellKey::Tooltip => tooltip = Some(text),
                CellKey::Display => display = Some(text),
                _ => unreachable!("only cell link fields are admitted"),
            }
        }
        let wire = |name: &'static str| {
            props
                .iter()
                .find(|(k, _)| {
                    LINK_TABLE
                        .lookup(k.as_str())
                        .is_some_and(|(_, e)| e.spec.name == name)
                })
                .map_or(name, |(k, _)| k.as_str())
        };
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
            let key = match &e {
                litchi_xls::sheet_features::edit::Error::Refused(r)
                    if matches!(r.operation(), "display" | "tooltip" | "link") =>
                {
                    r.operation()
                },
                _ if tooltip
                    .as_ref()
                    .is_some_and(|v| v.contains('\0') || v.encode_utf16().count() > 255) =>
                {
                    "tooltip"
                },
                _ if target.is_some() => "link",
                _ if display.is_some() => "display",
                _ => "tooltip",
            };
            let e = native(e);
            if matches!(
                e.code(),
                Code::UnsupportedCapability | Code::UnsupportedType | Code::DocumentProtected
            ) {
                return error(Code::UnsupportedProperty, e.message()).with_property_wire(wire(key));
            }
            e.with_property_wire(wire(key))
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
    let Some(text) = value.as_text().filter(|s| !s.is_empty()) else {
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
        let visible = original.get(CellKey::Display);
        if visible
            .as_ref()
            .is_some_and(|value| value.to_string() == text)
        {
            let link = original.get(CellKey::Link);
            if !props.iter().any(|(k, v)| {
                LINK_TABLE.lookup(k.as_str()).is_some_and(|(i, _)| i == 0)
                    && link
                        .as_ref()
                        .is_none_or(|old| v.as_text() != Some(old.to_string().as_str()))
            }) {
                *props = std::mem::take(props)
                    .into_iter()
                    .filter(|(k, _)| !k.eq_ignore_ascii_case("display"))
                    .collect();
            }
            return Ok(None);
        }
        if visible.is_some_and(|v| !v.to_string().is_empty())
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
    Ok(Some(text.to_owned()))
}
