//! Table codecs shared by Pages, Numbers and Keynote.

mod varint;

#[doc(hidden)]
pub mod cells;

#[doc(hidden)]
pub mod dimension;

#[doc(hidden)]
pub mod appearance;

#[doc(hidden)]
pub mod group_node_category;

#[doc(hidden)]
pub mod header_settings;

#[doc(hidden)]
pub mod hidden_state;

#[doc(hidden)]
pub mod info;

#[doc(hidden)]
pub mod merge_formula;

#[doc(hidden)]
pub mod model_discovery;

#[doc(hidden)]
pub mod physical_sort;

#[doc(hidden)]
pub mod sort_order;

#[doc(hidden)]
pub mod title;

#[doc(hidden)]
pub mod formula;
