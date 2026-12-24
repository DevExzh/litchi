//! Row and column header storage shared with the table cell reader.

pub use super::cells::storage::{
    DataStoreSnapshot, DecodeError, DecodeLimit, DecodeOptions, DecodeReport,
    DecodeResourceUpperBound, HeaderRecord, HeaderSizeEdit, HeaderSizeRewritePlan,
    HeaderSizeRewriteReport, HeaderSizeRewriteRequirements, HeaderSnapshot,
    HeaderStorageBucketSnapshot, HeaderStorageSnapshot, ReferenceRecord, ReferenceSnapshot,
    StorageVisitor, TableModelSnapshot, decode_data_store, decode_data_store_with_report,
    decode_data_store_with_visitor, decode_header, decode_header_storage,
    decode_header_storage_bucket, decode_header_storage_bucket_with_report,
    decode_header_storage_bucket_with_visitor, decode_header_storage_with_report,
    decode_header_storage_with_visitor, decode_header_with_report, decode_table_model,
    decode_table_model_with_report, decode_table_model_with_visitor,
    execute_header_storage_bucket_size_plan, plan_header_storage_bucket_sizes,
    rewrite_header_storage_bucket_sizes,
};
