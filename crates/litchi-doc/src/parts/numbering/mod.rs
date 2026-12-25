//! Typed, layered DOC list-numbering owner.
//!
//! The facade keeps the public list model concise while the binary table
//! codecs, wire-value validation, and regression tests remain contextualized
//! below this module.

mod codec;
mod labels;
mod model;
mod records;
mod validation;

#[cfg(test)]
mod tests;

pub use labels::{LabeledElement, ListLabel, ListLabelError, ListLabelKind, ListLabelResolver};
pub use model::*;
pub(crate) use records::{
    ListChanges, ListRecord, ListRecords, NewList, default_bullet, level_template,
};
