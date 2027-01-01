//! Layered BIFF8 worksheet-table owner.
//!
//! Semantic table values and validation live in `model`, BIFF payload codecs
//! live in `codec`, worksheet record-sequence assembly lives in `package`, and
//! focused regression coverage lives in `tests`. Unsupported table and future
//! records remain bounded and opaque so they can be written back losslessly.

mod codec;
mod copy;
pub(crate) use copy::copy_tables;
mod model;
mod package;
mod table_metadata;

#[cfg(test)]
mod tests;

pub(crate) const FEAT_HDR11_RECORD_TYPE: u16 = 0x0871;
pub(crate) const FEATURE11_RECORD_TYPE: u16 = 0x0872;
pub(crate) const CONTINUE_FRT11_RECORD_TYPE: u16 = 0x0875;
pub(crate) const LIST12_RECORD_TYPE: u16 = 0x0877;
pub(crate) const FEATURE12_RECORD_TYPE: u16 = 0x0878;
pub(crate) const AUTO_FILTER12_RECORD_TYPE: u16 = 0x087e;

pub(crate) const ISF_LIST: u16 = 5;
pub(super) const MAX_PAYLOAD: usize = 8_224;
pub(super) const MAX_CONTINUE_RGB: usize = 8_212;
pub(super) const MAX_FEATURE_BYTES: usize = 1_048_576;

pub(super) fn invalid(rt: u16, message: impl Into<String>) -> crate::Error {
    crate::Error::InvalidRecord {
        record_type: rt,
        message: message.into(),
    }
}

pub use model::{
    CachedDiskHeader, ExternalTableField, ExternalTableMetadata, ExternalTableVersion,
    ListColumnId, ListObject, ListObjectColumn, ListObjectFeatureVersion, ListObjectId,
    ListObjectRange, ListObjectSourceMetadata, ListObjectStyleOptions, ListTotalAggregation,
    OpaqueListObjectFeature, OpaqueListObjectFutureRecord, WebColumnType, WebDefaultValue,
    WebEditMode, WebFieldInfo, WebInvalidCell, WebReadingOrder, WebTableField, WebTableMetadata,
    XmlColumnMapping, XmlDataType, XmlTableField, XmlTableMetadata,
};
#[allow(unreachable_pub, reason = "public within this staged feature module")]
pub use table_metadata::TableFlags;

pub(crate) use package::{ListObjectCollector, feature_header_record};

/// Read the name from the fixed prefix before any column continuations.
pub(crate) fn feature_name(payload: &[u8], kind: u16) -> crate::Result<String> {
    codec::parse_string(payload, 99, kind, "table name").map(|(name, _)| name)
}

/// A movable range has no linked columns, saved filter criteria or total formulas.
pub(crate) fn simple_range(payload: &[u8], kind: u16) -> bool {
    let mut fields = Vec::new();
    payload.get(35..39) == Some(&[0; 4])
        && ListObject::parse_fields(payload, kind, Some(&mut fields)).is_ok_and(|table| {
            table
                .columns()
                .iter()
                .all(|c| c.total_aggregation() == ListTotalAggregation::None)
                && fields.iter().all(|f| f[4] - f[3] <= 6)
        })
}

/// Visit the differential formats without treating column names, formulas
/// or filter criteria as formatting. Return false for opaque table layouts.
pub(crate) fn visit_column_formats(
    payload: &[u8],
    kind: u16,
    visit: &mut dyn FnMut(&[u8]),
) -> bool {
    let mut fields = Vec::new();
    if payload.get(35..39) != Some(&[0; 4])
        || ListObject::parse_fields(payload, kind, Some(&mut fields)).is_err()
    {
        return false;
    }
    for [_, _, caption_end, filter, _, cache, end] in fields {
        // Aggregate and insert-row formats precede the column filter.
        visit(&payload[caption_end..filter]);
        if kind == FEATURE12_RECORD_TYPE && payload[43] == 0 && cache < end {
            let header = &payload[cache..end];
            let Ok(len) = codec::u32_at(header, 0, kind, "cached header size") else {
                return false;
            };
            let Some(format) = header[4..].get(..len as usize) else {
                return false;
            };
            visit(format);
        }
    }
    true
}

/// Token arrays of custom totals in ordinary, self-contained table records.
/// The ordinary codec records the offset before each length-prefixed total.
pub(crate) fn total_tokens(payload: &[u8], kind: u16) -> Vec<std::ops::Range<usize>> {
    let mut ranges = Vec::new();
    if kind == FEATURE12_RECORD_TYPE && payload.get(35..39) == Some(&[0; 4]) {
        let mut fields = Vec::new();
        if let Ok(table) = ListObject::parse_fields(payload, kind, Some(&mut fields)) {
            for (column, field) in table.columns().iter().zip(fields) {
                if let Some(tokens) = column.total_formula_tokens() {
                    let start = field[4] + 2;
                    ranges.push(start..start + tokens.len());
                }
            }
        }
    }
    ranges
}
