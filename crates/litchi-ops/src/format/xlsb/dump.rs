//! Select cell style properties that a fresh XLSB workbook can replay.

use super::{
    Node,
    features::Data,
    node::{CellState, Item},
};
use crate::error::Result;
use crate::node::{Prop, Value};
use crate::{Key, Props};

impl super::Xlsb {
    /// Inspect only the workbook relationships. A dump never copies the project.
    pub(crate) fn dump_omits_vba(&self) -> Result<bool> {
        use super::XlsbOwner;
        let rels = match &self.0.owner {
            XlsbOwner::Eager(p) => p.opc_package().main_document_part()?.rels(),
            XlsbOwner::Source(p) => p
                .workbook()
                .source_backed_package()
                .main_document_part()?
                .rels(),
        };
        Ok(rels
            .iter()
            .any(|rel| rel.reltype() == litchi_opc::constants::relationship_type::VBA_PROJECT))
    }
}

impl Node<'_> {
    pub(crate) fn dump_omits_tables(&self) -> bool {
        let Item::Sheet(sheet) = self.item() else {
            return false;
        };
        sheet.handle.has_tables()
    }

    pub(crate) fn dump_omits_pivots(&self) -> bool {
        use super::node::SheetHandle;
        let Item::Sheet(sheet) = self.item() else {
            return false;
        };
        match &sheet.handle {
            SheetHandle::Source { sheet, .. } => sheet.has_pivot_tables(),
            SheetHandle::Eager { .. } => sheet.handle.eager().is_ok_and(|book| {
                book.pivot_views()
                    .iter()
                    .any(|v| v.sheet_index() == sheet.handle.position().get())
            }),
        }
    }

    pub(crate) fn omit_dump_property(
        &self,
        prop: &Prop<'_>,
        props: &Props<'_>,
        dropped: &mut Vec<&'static str>,
        omitted_default_lock: &mut bool,
        omitted_number_format: &mut bool,
    ) -> Result<bool> {
        let key = prop.key();
        // Repeating the workbook defaults on each value would split a
        // scalar batch into a separate workbook edit for every cell.
        match (key, prop.value()) {
            ("alignment.horizontal", Value::Token("general"))
            | ("alignment.vertical", Value::Token("bottom"))
            | ("protection.locked", Value::Bool(false)) => return Ok(true),
            ("protection.locked", _) => {
                // The format iterator has already checked the source and
                // pinned this cell. Read its header from the same grid.
                let Item::Cell(cell) = self.item() else {
                    return Ok(false);
                };
                let default_xf =
                    matches!(cell.state()?, CellState::Stored(record) if record.style_id() == 0);
                *omitted_default_lock |= default_xf;
                return Ok(default_xf);
            },
            ("numberformat", Value::Text(code))
                if litchi_xlsb::cell_values::validate_number_format(code).is_err() =>
            {
                *omitted_number_format = true;
                return Ok(true);
            },
            // A partial source style may lack a writable line or pattern.
            ("border.diagonalUp" | "border.diagonalDown", _)
                if props.get(Key::wire("border.diagonal")).is_none() => {},
            ("fillBg", _) if props.get(Key::wire("fillPattern")).is_none() => {},
            _ => return Ok(false),
        }
        dropped.push(key);
        Ok(true)
    }

    /// The merged ranges of this sheet as `merge` values, each small enough
    /// for one command.
    pub(crate) fn dump_merges(&self) -> Result<Vec<String>> {
        let Item::Sheet(sheet) = self.item() else {
            return Ok(Vec::new());
        };
        if !sheet.handle.is_grid() {
            return Ok(Vec::new());
        }
        let ranges = super::features::merges(&sheet.handle)?;
        let limit = crate::transaction::SemanticLimits::default().max_expanded_targets();
        Ok(ranges
            .chunks(limit)
            .map(|ranges| {
                let mut list = String::new();
                for range in ranges {
                    if !list.is_empty() {
                        list.push(',');
                    }
                    list.push_str(super::features::merge_label(range).as_str());
                }
                list
            })
            .collect())
    }

    /// The `runs` value that writes the formatted text of this cell again.
    pub(crate) fn dump_runs(&self) -> Result<Option<String>> {
        if super::runs::count(self)? == 0 {
            return Ok(None);
        }
        let mut runs = Vec::new();
        for feature in super::runs::list(self)? {
            let Data::Run(run) = &feature.data else {
                continue;
            };
            let mut object = serde_json::Map::new();
            for (index, prop) in super::runs::PROPS.iter().enumerate() {
                let Some(value) = run.value(index) else {
                    continue;
                };
                let Ok(value) = value.serialize_typed(Some(prop.ty), serde_json::value::Serializer)
                else {
                    return Ok(None);
                };
                object.insert(prop.name.to_owned(), value);
            }
            object.sort_keys();
            runs.push(serde_json::Value::Object(object));
        }
        Ok((!runs.is_empty()).then(|| serde_json::Value::Array(runs).to_string()))
    }
}
