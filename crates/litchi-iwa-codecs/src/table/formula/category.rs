use super::{
    DecodeError, FormulaWriteNode, FormulaWriteOwnerUid, checked, length_delimited_field_len,
    malformed, varint_field_len, zigzag_encode_32,
};

/// One absolute pivot-category aggregate reference (`CATEGORY_REF_NODE`),
/// resolved by the caller against the workbook's group-by model.
///
/// The node is written exactly as the iWork host compiler writes it: the
/// group-by, column and absolute group UUIDs, the aggregate code and group
/// level, preserve flags `(false, true, false, false)` and aggregate index
/// level `u16::MAX`. Its two precedents are the group-by's grouping-columns
/// cell and the category's aggregate cell, both in the group-by's formula
/// owner. A formula holding one carries the host's translation flags.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormulaWriteCategoryReference {
    group_by: FormulaWriteOwnerUid,
    column: FormulaWriteOwnerUid,
    group: FormulaWriteOwnerUid,
    aggregate_type: u32,
    group_level: i32,
    pub(super) internal_owner: u32,
    pub(super) grouping: (u32, u32),
    pub(super) aggregate: (u32, u32),
}

impl FormulaWriteCategoryReference {
    /// A category of the group-by `group_by`, aggregated column `column`
    /// and group node `group`, whose formula owner is `internal_owner`;
    /// `grouping` and `aggregate` are `(row, column)` cells of that owner.
    #[must_use]
    pub const fn new(
        group_by: FormulaWriteOwnerUid,
        column: FormulaWriteOwnerUid,
        group: FormulaWriteOwnerUid,
        aggregate_type: u32,
        group_level: i32,
        internal_owner: u32,
        grouping: (u32, u32),
        aggregate: (u32, u32),
    ) -> Self {
        Self {
            group_by,
            column,
            group,
            aggregate_type,
            group_level,
            internal_owner,
            grouping,
            aggregate,
        }
    }
}

/// The host's `FormulaTranslationFlagsArchive` for a formula holding a
/// category reference, as root field 6: every flag explicit, only
/// `returns_percent_formatted` set.
pub(super) const CATEGORY_TRANSLATION_FLAGS: [u8; 12] = [
    0x32, 0x0a, 0x08, 0x00, 0x10, 0x00, 0x18, 0x00, 0x20, 0x00, 0x28, 0x01,
];

/// The most bytes one encoded `AST_category_ref` payload (field 39) needs.
const CATEGORY_PAYLOAD_CAPACITY: usize = 128;

/// One encoded `ASTCategoryReferenceArchive`, built without allocation.
pub(super) struct CategoryPayload {
    bytes: [u8; CATEGORY_PAYLOAD_CAPACITY],
    length: usize,
}

impl CategoryPayload {
    pub(super) fn as_bytes(&self) -> &[u8] {
        &self.bytes[..self.length]
    }
}

struct FixedWriter<'buffer> {
    bytes: &'buffer mut [u8],
    length: usize,
}

impl FixedWriter<'_> {
    fn byte(&mut self, value: u8) -> Result<(), DecodeError> {
        let slot = self.bytes.get_mut(self.length).ok_or_else(malformed)?;
        *slot = value;
        self.length += 1;
        Ok(())
    }

    fn varint(&mut self, mut value: u64) -> Result<(), DecodeError> {
        loop {
            if value < 0x80 {
                return self.byte(value as u8);
            }
            self.byte((value as u8 & 0x7f) | 0x80)?;
            value >>= 7;
        }
    }

    fn varint_field(&mut self, field: u32, value: u64) -> Result<(), DecodeError> {
        self.varint(u64::from(field) << 3)?;
        self.varint(value)
    }

    fn header(&mut self, field: u32, length: usize) -> Result<(), DecodeError> {
        self.varint((u64::from(field) << 3) | 2)?;
        self.varint(u64::try_from(length).map_err(|_error| malformed())?)
    }

    fn uuid_field(&mut self, field: u32, uid: FormulaWriteOwnerUid) -> Result<(), DecodeError> {
        self.header(field, uuid_message_len(uid)?)?;
        self.varint_field(1, uid.lower)?;
        self.varint_field(2, uid.upper)
    }
}

fn uuid_message_len(uid: FormulaWriteOwnerUid) -> Result<usize, DecodeError> {
    checked(
        varint_field_len(1, uid.lower)?,
        varint_field_len(2, uid.upper)?,
    )
}

/// `PreserveColumnRowFlagsArchive { false, true, Some(false), Some(false) }`.
const CATEGORY_PRESERVE_FLAGS: [u8; 8] = [0x08, 0x00, 0x10, 0x01, 0x18, 0x00, 0x20, 0x00];
const CATEGORY_AGG_INDEX_LEVEL: u64 = u16::MAX as u64;

pub(super) fn category_archive_len(
    reference: FormulaWriteCategoryReference,
) -> Result<usize, DecodeError> {
    let mut length = length_delimited_field_len(1, uuid_message_len(reference.group_by)?)?;
    length = checked(
        length,
        length_delimited_field_len(2, uuid_message_len(reference.column)?)?,
    )?;
    length = checked(
        length,
        varint_field_len(3, u64::from(reference.aggregate_type))?,
    )?;
    length = checked(
        length,
        varint_field_len(4, u64::from(zigzag_encode_32(reference.group_level)))?,
    )?;
    length = checked(
        length,
        length_delimited_field_len(7, CATEGORY_PRESERVE_FLAGS.len())?,
    )?;
    length = checked(
        length,
        length_delimited_field_len(10, uuid_message_len(reference.group)?)?,
    )?;
    checked(length, varint_field_len(13, CATEGORY_AGG_INDEX_LEVEL)?)
}

/// The `AST_category_ref` payload: `ASTCategoryReferenceArchive { 1:
/// CategoryReferenceArchive }`, fields in the order Buffa writes them.
pub(super) fn category_payload(
    reference: FormulaWriteCategoryReference,
) -> Result<CategoryPayload, DecodeError> {
    let inner = category_archive_len(reference)?;
    let mut bytes = [0_u8; CATEGORY_PAYLOAD_CAPACITY];
    let mut writer = FixedWriter {
        bytes: &mut bytes,
        length: 0,
    };
    writer.header(1, inner)?;
    writer.uuid_field(1, reference.group_by)?;
    writer.uuid_field(2, reference.column)?;
    writer.varint_field(3, u64::from(reference.aggregate_type))?;
    writer.varint_field(4, u64::from(zigzag_encode_32(reference.group_level)))?;
    writer.header(7, CATEGORY_PRESERVE_FLAGS.len())?;
    for byte in CATEGORY_PRESERVE_FLAGS {
        writer.byte(byte)?;
    }
    writer.uuid_field(10, reference.group)?;
    writer.varint_field(13, CATEGORY_AGG_INDEX_LEVEL)?;
    let length = writer.length;
    if length != length_delimited_field_len(1, inner)? {
        return Err(malformed());
    }
    Ok(CategoryPayload { bytes, length })
}

pub(super) fn contains_category(nodes: &[FormulaWriteNode<'_>]) -> bool {
    nodes
        .iter()
        .any(|node| matches!(node, FormulaWriteNode::CategoryReference(_)))
}
