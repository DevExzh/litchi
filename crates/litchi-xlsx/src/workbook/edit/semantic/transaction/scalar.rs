//! Existing scalar cells in a compact worksheet can be edited one row at a time.

use super::*;
use crate::raw::worksheet::scalar::RowIndex as Offsets;
use crate::workbook::model::SheetData;

pub(super) struct Replacement {
    pub(super) part: PartChange,
    pub(super) change: Change,
    pub(super) recalculate: bool,
    pub(super) index: Offsets,
}

pub(super) fn replace(
    base: &Workbook,
    data: &Arc<SheetData>,
    cells: &BTreeMap<Address, Action>,
) -> Result<Option<Replacement>> {
    let Some((
        &address,
        Action::Update {
            payload: Some(Payload::Set(Content::Value(_))),
            style: None,
        },
    )) = cells.first_key_value()
    else {
        return Ok(None);
    };
    if data.kind != WorksheetKind::Worksheet {
        return Ok(None);
    }
    let before = base.inner.package.get_part(&data.part_uri)?.blob_arc();
    // Small sheets keep the complete validated-store handoff. Bound the
    // optional row cache by the same byte ceiling used for that handoff.
    if before.len() < 16 * 1024 {
        return Ok(None);
    }
    let sheet = Worksheet {
        owner: Arc::clone(&base.inner),
        data: Arc::clone(data),
        policy: None,
    };
    let store = sheet.store_for_cell(address)?;
    if data.scalar_rows.get().is_none()
        && store.stored_cell_count() <= MAX_VALIDATED_STORE_HANDOFF_CELLS
    {
        return Ok(None);
    }
    let Some(stored) = store.entry(address) else {
        return Ok(None);
    };
    let Some(index) = data.scalar_rows.get_or_init(|| Offsets::build(&before)) else {
        return Ok(None);
    };
    let Some(range) = index.range(address.row()) else {
        return Ok(None);
    };
    if range.len() > MAX_VALIDATED_STORE_HANDOFF_BYTES {
        return Ok(None);
    }

    // Both envelopes have the same default namespace. Reuse the ordinary
    // writer and independently parse its output. Only an existing scalar
    // replacement can preserve the global coordinate and dimension proof.
    let row = Offsets::row_document(&before[range.clone()]);
    let rewritten = raw::worksheet::edit::rewrite(&row, &data.name, cells.clone())?;
    let compact = raw::compact::changed_worksheet(&rewritten, "compact changed worksheet row")?;
    let (document, _) = compact.into_bytes_and_web()?;
    let Some(row) = Offsets::row_bytes(&document) else {
        return Ok(None);
    };
    let Some(row_index) = Offsets::build(&document) else {
        return Ok(None);
    };
    if row_index
        .range(address.row())
        .is_none_or(|only| only.len() != row.len())
    {
        return Ok(None);
    }
    let length = before.len() - range.len() + row.len();
    if length > raw::web::MAX_XML_BYTES {
        return Ok(None);
    }

    let parsed = raw::worksheet::parse_refusing_repairs(&document, || base.inner.shared_strings())?;
    let original = State::read(Some(stored), base);
    let expected = State::after(Some(stored), &cells[&address], base);
    if State::read(parsed.entry(address), base) != expected {
        return Err(invalid(format!(
            "worksheet edit verification failed at {}!{address}",
            data.name
        )));
    }
    let Some(index) = index.replaced(range.clone(), row.len()) else {
        return Ok(None);
    };
    let mut bytes = Vec::new();
    bytes
        .try_reserve_exact(length)
        .map_err(|source| allocation("edited worksheet", source))?;
    bytes.extend_from_slice(&before[..range.start]);
    bytes.extend_from_slice(row);
    bytes.extend_from_slice(&before[range.end..]);
    Ok(Some(Replacement {
        part: PartChange {
            uri: data.part_uri.clone(),
            before,
            after: Arc::new(bytes),
            before_source: None,
            after_source: None,
        },
        recalculate: State::calculation_content(&original) != State::calculation_content(&expected),
        change: Change::Cell {
            sheet: data.name.as_str().into(),
            address,
            before: original,
            after: expected,
        },
        index,
    }))
}
