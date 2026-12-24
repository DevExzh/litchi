use super::{
    Budget, DecodeError, DecodeOptions, FieldSpan, HiddenStatesOwnerSnapshot, ReferenceSnapshot,
    TABLE_INFO_HIDDEN_STATES_UUID_FIELD, TABLE_INFO_MODEL_FIELD, TABLE_INFO_SUPER_FIELD,
    TABLE_INFO_VIEW_UIDS_FIELD, TABLE_MODEL_BASE_COLUMN_ROW_UIDS_FIELD,
    TABLE_MODEL_BASE_DATA_STORE_FIELD, TABLE_MODEL_BODY_CELL_STYLE_FIELD,
    TABLE_MODEL_BODY_TEXT_STYLE_FIELD, TABLE_MODEL_COLUMN_FORMULA_OWNER_FIELD,
    TABLE_MODEL_COLUMNS_FIELD, TABLE_MODEL_DEFAULT_COLUMN_WIDTH_FIELD,
    TABLE_MODEL_DEFAULT_ROW_HEIGHT_FIELD, TABLE_MODEL_FILTERED_ROWS_FIELD,
    TABLE_MODEL_FOOTER_ROW_STYLE_FIELD, TABLE_MODEL_FOOTER_ROW_TEXT_STYLE_FIELD,
    TABLE_MODEL_HEADER_COLUMN_STYLE_FIELD, TABLE_MODEL_HEADER_COLUMN_TEXT_STYLE_FIELD,
    TABLE_MODEL_HEADER_ROW_STYLE_FIELD, TABLE_MODEL_HEADER_ROW_TEXT_STYLE_FIELD,
    TABLE_MODEL_HIDDEN_COLUMNS_FIELD, TABLE_MODEL_HIDDEN_ROWS_FIELD,
    TABLE_MODEL_HIDDEN_STATES_OWNER_FIELD, TABLE_MODEL_ROW_FORMULA_OWNER_FIELD,
    TABLE_MODEL_ROWS_FIELD, TABLE_MODEL_TABLE_ID_FIELD, TABLE_MODEL_TABLE_NAME_FIELD,
    TABLE_MODEL_TABLE_STYLE_FIELD, TABLE_MODEL_USER_HIDDEN_COLUMNS_FIELD,
    TABLE_MODEL_USER_HIDDEN_ROWS_FIELD, UuidSnapshot, charge_owner_clone, cross_check_reference,
    cross_check_uuid, field_bytes, field_f64, field_string, field_varint, fmt, parse_owner,
    parse_reference, parse_uuid, scan_fields, singular,
};
use litchi_iwa_protos::buffa_pages_hidden_state_generated::LitchiIwaPagesHiddenStateProjection as projection;

/// Presence-preserving projection of `TST.TableInfoArchive` fields relevant to
/// hidden axes. Unselected table-info fields remain source-owned.
#[derive(Clone, PartialEq, Eq)]
pub struct TableInfoSnapshot {
    pub(super) table_model: ReferenceSnapshot,
    pub(super) view_column_row_uids: Option<ReferenceSnapshot>,
    pub(super) hidden_states_uuid: Option<UuidSnapshot>,
}

impl fmt::Debug for TableInfoSnapshot {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("TableInfoSnapshot")
            .field(
                "has_view_column_row_uids",
                &self.view_column_row_uids.is_some(),
            )
            .field("has_hidden_states_uuid", &self.hidden_states_uuid.is_some())
            .finish()
    }
}

impl TableInfoSnapshot {
    #[must_use]
    pub const fn new(table_model: ReferenceSnapshot) -> Self {
        Self {
            table_model,
            view_column_row_uids: None,
            hidden_states_uuid: None,
        }
    }

    #[must_use]
    pub const fn with_view_column_row_uids(mut self, value: Option<ReferenceSnapshot>) -> Self {
        self.view_column_row_uids = value;
        self
    }

    #[must_use]
    pub const fn with_hidden_states_uuid(mut self, value: Option<UuidSnapshot>) -> Self {
        self.hidden_states_uuid = value;
        self
    }

    #[must_use]
    pub const fn table_model(&self) -> ReferenceSnapshot {
        self.table_model
    }

    #[must_use]
    pub const fn view_column_row_uids(&self) -> Option<ReferenceSnapshot> {
        self.view_column_row_uids
    }

    #[must_use]
    pub const fn hidden_states_uuid(&self) -> Option<UuidSnapshot> {
        self.hidden_states_uuid
    }
}

/// Presence-preserving projection of the table-model fields used by hidden
/// axes. Required model fields are validated but remain opaque.
#[derive(Clone, PartialEq, Eq)]
pub struct TableModelSnapshot {
    pub(super) number_of_rows: u32,
    pub(super) number_of_columns: u32,
    pub(super) number_of_filtered_rows: Option<u32>,
    pub(super) number_of_hidden_rows: Option<u32>,
    pub(super) number_of_hidden_columns: Option<u32>,
    pub(super) number_of_user_hidden_rows: Option<u32>,
    pub(super) number_of_user_hidden_columns: Option<u32>,
    pub(super) hidden_state_formula_owner_for_columns: Option<ReferenceSnapshot>,
    pub(super) hidden_state_formula_owner_for_rows: Option<ReferenceSnapshot>,
    pub(super) base_column_row_uids: Option<ReferenceSnapshot>,
    pub(super) hidden_states_owner: Option<HiddenStatesOwnerSnapshot>,
}

impl fmt::Debug for TableModelSnapshot {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("TableModelSnapshot")
            .field("has_filtered_rows", &self.number_of_filtered_rows.is_some())
            .field("has_hidden_rows", &self.number_of_hidden_rows.is_some())
            .field(
                "has_hidden_columns",
                &self.number_of_hidden_columns.is_some(),
            )
            .field(
                "has_user_hidden_rows",
                &self.number_of_user_hidden_rows.is_some(),
            )
            .field(
                "has_user_hidden_columns",
                &self.number_of_user_hidden_columns.is_some(),
            )
            .field(
                "has_hidden_states_owner",
                &self.hidden_states_owner.is_some(),
            )
            .finish()
    }
}

impl TableModelSnapshot {
    #[must_use]
    pub const fn new(number_of_rows: u32, number_of_columns: u32) -> Self {
        Self {
            number_of_rows,
            number_of_columns,
            number_of_filtered_rows: None,
            number_of_hidden_rows: None,
            number_of_hidden_columns: None,
            number_of_user_hidden_rows: None,
            number_of_user_hidden_columns: None,
            hidden_state_formula_owner_for_columns: None,
            hidden_state_formula_owner_for_rows: None,
            base_column_row_uids: None,
            hidden_states_owner: None,
        }
    }

    #[must_use]
    pub const fn with_number_of_filtered_rows(mut self, value: Option<u32>) -> Self {
        self.number_of_filtered_rows = value;
        self
    }

    #[must_use]
    pub const fn with_number_of_hidden_rows(mut self, value: Option<u32>) -> Self {
        self.number_of_hidden_rows = value;
        self
    }

    #[must_use]
    pub const fn with_number_of_hidden_columns(mut self, value: Option<u32>) -> Self {
        self.number_of_hidden_columns = value;
        self
    }

    #[must_use]
    pub const fn with_number_of_user_hidden_rows(mut self, value: Option<u32>) -> Self {
        self.number_of_user_hidden_rows = value;
        self
    }

    #[must_use]
    pub const fn with_number_of_user_hidden_columns(mut self, value: Option<u32>) -> Self {
        self.number_of_user_hidden_columns = value;
        self
    }

    #[must_use]
    pub const fn with_hidden_state_formula_owner_for_columns(
        mut self,
        value: Option<ReferenceSnapshot>,
    ) -> Self {
        self.hidden_state_formula_owner_for_columns = value;
        self
    }

    #[must_use]
    pub const fn with_hidden_state_formula_owner_for_rows(
        mut self,
        value: Option<ReferenceSnapshot>,
    ) -> Self {
        self.hidden_state_formula_owner_for_rows = value;
        self
    }

    #[must_use]
    pub const fn with_base_column_row_uids(mut self, value: Option<ReferenceSnapshot>) -> Self {
        self.base_column_row_uids = value;
        self
    }

    #[must_use]
    pub fn with_hidden_states_owner(mut self, value: Option<HiddenStatesOwnerSnapshot>) -> Self {
        self.hidden_states_owner = value;
        self
    }

    #[must_use]
    pub const fn number_of_rows(&self) -> u32 {
        self.number_of_rows
    }

    #[must_use]
    pub const fn number_of_columns(&self) -> u32 {
        self.number_of_columns
    }

    #[must_use]
    pub const fn number_of_filtered_rows(&self) -> Option<u32> {
        self.number_of_filtered_rows
    }

    #[must_use]
    pub const fn number_of_hidden_rows(&self) -> Option<u32> {
        self.number_of_hidden_rows
    }

    #[must_use]
    pub const fn number_of_hidden_columns(&self) -> Option<u32> {
        self.number_of_hidden_columns
    }

    #[must_use]
    pub const fn number_of_user_hidden_rows(&self) -> Option<u32> {
        self.number_of_user_hidden_rows
    }

    #[must_use]
    pub const fn number_of_user_hidden_columns(&self) -> Option<u32> {
        self.number_of_user_hidden_columns
    }

    #[must_use]
    pub const fn hidden_state_formula_owner_for_columns(&self) -> Option<ReferenceSnapshot> {
        self.hidden_state_formula_owner_for_columns
    }

    #[must_use]
    pub const fn hidden_state_formula_owner_for_rows(&self) -> Option<ReferenceSnapshot> {
        self.hidden_state_formula_owner_for_rows
    }

    #[must_use]
    pub const fn base_column_row_uids(&self) -> Option<ReferenceSnapshot> {
        self.base_column_row_uids
    }

    #[must_use]
    pub const fn hidden_states_owner(&self) -> Option<&HiddenStatesOwnerSnapshot> {
        self.hidden_states_owner.as_ref()
    }
}

#[derive(Debug)]
pub(super) struct ParsedTableInfo<'source> {
    pub(super) snapshot: TableInfoSnapshot,
    pub(super) _source: core::marker::PhantomData<&'source [u8]>,
}

#[derive(Debug)]
pub(super) struct ParsedTableModel<'source> {
    pub(super) snapshot: TableModelSnapshot,
    pub(super) _source: core::marker::PhantomData<&'source [u8]>,
}

pub(super) fn parse_table_info<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ParsedTableInfo<'source>, DecodeError> {
    let fields = scan_fields(source, options, budget, 1)?;
    let super_field = singular(
        source,
        &fields,
        TABLE_INFO_SUPER_FIELD,
        2,
        "TST.TableInfoArchive.super",
    )?
    .ok_or_else(|| DecodeError::missing("TST.TableInfoArchive.super"))?;
    let _ = field_bytes(source, super_field)?;
    let model_field = singular(
        source,
        &fields,
        TABLE_INFO_MODEL_FIELD,
        2,
        "TST.TableInfoArchive.tableModel",
    )?
    .ok_or_else(|| DecodeError::missing("TST.TableInfoArchive.tableModel"))?;
    let model_bytes = field_bytes(source, model_field)?;
    budget.retain(model_bytes.len())?;
    let table_model = parse_reference(model_bytes, options, budget, 2)?;
    let view_column_row_uids = singular(
        source,
        &fields,
        TABLE_INFO_VIEW_UIDS_FIELD,
        2,
        "TST.TableInfoArchive.view_column_row_uids",
    )?
    .map(|field| field_bytes(source, field))
    .transpose()?
    .map(|bytes| parse_reference(bytes, options, budget, 2))
    .transpose()?;
    let hidden_states_uuid = singular(
        source,
        &fields,
        TABLE_INFO_HIDDEN_STATES_UUID_FIELD,
        2,
        "TST.TableInfoArchive.hidden_states_uuid",
    )?
    .map(|field| field_bytes(source, field))
    .transpose()?
    .map(|bytes| parse_uuid(bytes, options, budget, 2))
    .transpose()?;
    Ok(ParsedTableInfo {
        snapshot: TableInfoSnapshot {
            table_model,
            view_column_row_uids,
            hidden_states_uuid,
        },
        _source: core::marker::PhantomData,
    })
}

pub(super) fn cross_check_table_info(
    source: &[u8],
    parsed: &ParsedTableInfo<'_>,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let view: projection::TableInfoArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    let model = view.table_model.ok_or_else(DecodeError::projection)?;
    cross_check_reference(model, parsed.snapshot.table_model, options)?;
    if let Some(reference) = parsed.snapshot.view_column_row_uids {
        let bytes = view
            .view_column_row_uids
            .ok_or_else(DecodeError::projection)?;
        cross_check_reference(bytes, reference, options)?;
    }
    if let Some(uuid) = parsed.snapshot.hidden_states_uuid {
        let bytes = view
            .hidden_states_uuid
            .ok_or_else(DecodeError::projection)?;
        cross_check_uuid(bytes, uuid, options)?;
    }
    Ok(())
}

pub(super) fn parse_table_model<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ParsedTableModel<'source>, DecodeError> {
    let fields = scan_fields(source, options, budget, 1)?;
    validate_model_required(source, &fields)?;
    let rows = required_u32(
        source,
        &fields,
        TABLE_MODEL_ROWS_FIELD,
        "TST.TableModelArchive.number_of_rows",
    )?;
    let columns = required_u32(
        source,
        &fields,
        TABLE_MODEL_COLUMNS_FIELD,
        "TST.TableModelArchive.number_of_columns",
    )?;
    let hidden_rows = optional_u32(
        source,
        &fields,
        TABLE_MODEL_HIDDEN_ROWS_FIELD,
        "TST.TableModelArchive.number_of_hidden_rows",
    )?;
    let hidden_columns = optional_u32(
        source,
        &fields,
        TABLE_MODEL_HIDDEN_COLUMNS_FIELD,
        "TST.TableModelArchive.number_of_hidden_columns",
    )?;
    let filtered_rows = optional_u32(
        source,
        &fields,
        TABLE_MODEL_FILTERED_ROWS_FIELD,
        "TST.TableModelArchive.number_of_filtered_rows",
    )?;
    let user_hidden_rows = optional_u32(
        source,
        &fields,
        TABLE_MODEL_USER_HIDDEN_ROWS_FIELD,
        "TST.TableModelArchive.number_of_user_hidden_rows",
    )?;
    let user_hidden_columns = optional_u32(
        source,
        &fields,
        TABLE_MODEL_USER_HIDDEN_COLUMNS_FIELD,
        "TST.TableModelArchive.number_of_user_hidden_columns",
    )?;
    let column_formula = optional_reference(
        source,
        &fields,
        TABLE_MODEL_COLUMN_FORMULA_OWNER_FIELD,
        options,
        budget,
    )?;
    let row_formula = optional_reference(
        source,
        &fields,
        TABLE_MODEL_ROW_FORMULA_OWNER_FIELD,
        options,
        budget,
    )?;
    let base_column_row_uids = optional_reference(
        source,
        &fields,
        TABLE_MODEL_BASE_COLUMN_ROW_UIDS_FIELD,
        options,
        budget,
    )?;
    let hidden_owner = singular(
        source,
        &fields,
        TABLE_MODEL_HIDDEN_STATES_OWNER_FIELD,
        2,
        "TST.TableModelArchive.hidden_states_owner",
    )?
    .map(|field| field_bytes(source, field))
    .transpose()?
    .map(|bytes| parse_owner(bytes, options, budget, 2))
    .transpose()?;
    let snapshot = TableModelSnapshot {
        number_of_rows: rows,
        number_of_columns: columns,
        number_of_filtered_rows: filtered_rows,
        number_of_hidden_rows: hidden_rows,
        number_of_hidden_columns: hidden_columns,
        number_of_user_hidden_rows: user_hidden_rows,
        number_of_user_hidden_columns: user_hidden_columns,
        hidden_state_formula_owner_for_columns: column_formula,
        hidden_state_formula_owner_for_rows: row_formula,
        base_column_row_uids,
        hidden_states_owner: hidden_owner.as_ref().map(|parsed| parsed.snapshot.clone()),
    };
    if let Some(owner) = snapshot.hidden_states_owner.as_ref() {
        charge_owner_clone(owner, budget)?;
    }
    Ok(ParsedTableModel {
        snapshot,
        _source: core::marker::PhantomData,
    })
}

pub(super) fn cross_check_table_model(
    source: &[u8],
    parsed: &ParsedTableModel<'_>,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let view: projection::TableModelArchiveLazyView<'_> =
        options.buffa().decode_lazy_view(source)?;
    if view.number_of_rows != Some(parsed.snapshot.number_of_rows)
        || view.number_of_columns != Some(parsed.snapshot.number_of_columns)
        || view.number_of_filtered_rows != parsed.snapshot.number_of_filtered_rows
        || view.number_of_hidden_rows != parsed.snapshot.number_of_hidden_rows
        || view.number_of_hidden_columns != parsed.snapshot.number_of_hidden_columns
        || view.number_of_user_hidden_rows != parsed.snapshot.number_of_user_hidden_rows
        || view.number_of_user_hidden_columns != parsed.snapshot.number_of_user_hidden_columns
    {
        return Err(DecodeError::projection());
    }
    for (bytes, reference) in [
        (
            view.hidden_state_formula_owner_for_columns,
            parsed.snapshot.hidden_state_formula_owner_for_columns,
        ),
        (
            view.hidden_state_formula_owner_for_rows,
            parsed.snapshot.hidden_state_formula_owner_for_rows,
        ),
        (
            view.base_column_row_uids,
            parsed.snapshot.base_column_row_uids,
        ),
    ] {
        match (bytes, reference) {
            (Some(bytes), Some(reference)) => cross_check_reference(bytes, reference, options)?,
            (None, None) => {},
            _ => return Err(DecodeError::projection()),
        }
    }
    if let Some(owner) = &parsed.snapshot.hidden_states_owner {
        let bytes = view
            .hidden_states_owner
            .ok_or_else(DecodeError::projection)?;
        let owner_view: projection::HiddenStatesOwnerArchiveLazyView<'_> =
            options.buffa().decode_lazy_view(bytes)?;
        let uid = owner_view.owner_uid;
        cross_check_uuid(uid, owner.owner_uid, options)?;
    }
    Ok(())
}

fn validate_model_required(source: &[u8], fields: &[FieldSpan]) -> Result<(), DecodeError> {
    for (number, wire, name) in [
        (
            TABLE_MODEL_TABLE_ID_FIELD,
            2,
            "TST.TableModelArchive.table_id",
        ),
        (
            TABLE_MODEL_TABLE_STYLE_FIELD,
            2,
            "TST.TableModelArchive.table_style",
        ),
        (
            TABLE_MODEL_BASE_DATA_STORE_FIELD,
            2,
            "TST.TableModelArchive.base_data_store",
        ),
        (
            TABLE_MODEL_ROWS_FIELD,
            0,
            "TST.TableModelArchive.number_of_rows",
        ),
        (
            TABLE_MODEL_COLUMNS_FIELD,
            0,
            "TST.TableModelArchive.number_of_columns",
        ),
        (
            TABLE_MODEL_TABLE_NAME_FIELD,
            2,
            "TST.TableModelArchive.table_name",
        ),
        (
            TABLE_MODEL_DEFAULT_ROW_HEIGHT_FIELD,
            1,
            "TST.TableModelArchive.default_row_height",
        ),
        (
            TABLE_MODEL_DEFAULT_COLUMN_WIDTH_FIELD,
            1,
            "TST.TableModelArchive.default_column_width",
        ),
        (
            TABLE_MODEL_BODY_CELL_STYLE_FIELD,
            2,
            "TST.TableModelArchive.body_cell_style",
        ),
        (
            TABLE_MODEL_HEADER_ROW_STYLE_FIELD,
            2,
            "TST.TableModelArchive.header_row_style",
        ),
        (
            TABLE_MODEL_HEADER_COLUMN_STYLE_FIELD,
            2,
            "TST.TableModelArchive.header_column_style",
        ),
        (
            TABLE_MODEL_FOOTER_ROW_STYLE_FIELD,
            2,
            "TST.TableModelArchive.footer_row_style",
        ),
        (
            TABLE_MODEL_BODY_TEXT_STYLE_FIELD,
            2,
            "TST.TableModelArchive.body_text_style",
        ),
        (
            TABLE_MODEL_HEADER_ROW_TEXT_STYLE_FIELD,
            2,
            "TST.TableModelArchive.header_row_text_style",
        ),
        (
            TABLE_MODEL_HEADER_COLUMN_TEXT_STYLE_FIELD,
            2,
            "TST.TableModelArchive.header_column_text_style",
        ),
        (
            TABLE_MODEL_FOOTER_ROW_TEXT_STYLE_FIELD,
            2,
            "TST.TableModelArchive.footer_row_text_style",
        ),
    ] {
        let field = singular(source, fields, number, wire, name)?
            .ok_or_else(|| DecodeError::missing(name))?;
        match wire {
            0 => {
                let _ = field_varint(source, field)?;
            },
            1 => field_f64(source, field)?,
            2 => {
                let _ = field_bytes(source, field)?;
                if number == TABLE_MODEL_TABLE_ID_FIELD || number == TABLE_MODEL_TABLE_NAME_FIELD {
                    field_string(source, field)?;
                }
            },
            _ => unreachable!("fixed schema wire kind"),
        }
    }
    Ok(())
}

fn required_u32(
    source: &[u8],
    fields: &[FieldSpan],
    number: u32,
    name: &'static str,
) -> Result<u32, DecodeError> {
    let field =
        singular(source, fields, number, 0, name)?.ok_or_else(|| DecodeError::missing(name))?;
    let value = field_varint(source, field)?;
    u32::try_from(value).map_err(|_| DecodeError::invalid("uint32 scalar is out of range"))
}

fn optional_u32(
    source: &[u8],
    fields: &[FieldSpan],
    number: u32,
    name: &'static str,
) -> Result<Option<u32>, DecodeError> {
    singular(source, fields, number, 0, name)?
        .map(|field| {
            let value = field_varint(source, field)?;
            u32::try_from(value).map_err(|_| DecodeError::invalid("uint32 scalar is out of range"))
        })
        .transpose()
}

fn optional_reference(
    source: &[u8],
    fields: &[FieldSpan],
    number: u32,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<Option<ReferenceSnapshot>, DecodeError> {
    singular(
        source,
        fields,
        number,
        2,
        match number {
            TABLE_MODEL_COLUMN_FORMULA_OWNER_FIELD => {
                "TST.TableModelArchive.hidden_state_formula_owner_for_columns"
            },
            TABLE_MODEL_ROW_FORMULA_OWNER_FIELD => {
                "TST.TableModelArchive.hidden_state_formula_owner_for_rows"
            },
            _ => "TST.TableModelArchive.reference",
        },
    )?
    .map(|field| field_bytes(source, field))
    .transpose()?
    .map(|bytes| {
        let reference = parse_reference(bytes, options, budget, 2)?;
        budget.retain(bytes.len())?;
        Ok(reference)
    })
    .transpose()
}
