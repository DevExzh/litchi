//! Transactional ODS construction.

mod builder;

pub use builder::Builder;

pub(crate) use builder::{
    ValidateHandler, content_limits, is_office_namespace, validate_content_xml, validate_remaining,
    validate_size,
};
