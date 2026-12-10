//! Layered PPT OfficeArt/Escher encoding and inspection.
//!
//! Each record family owns one responsibility:
//!
//! - [`wire`] contains the shared record builder and the zero-copy inspection
//!   view;
//! - [`drawing`] assembles drawing-group and drawing containers;
//! - [`shapes`] emits shape containers and host anchors;
//! - [`group`] emits the bounded nested-group grammar from [MS-ODRAW];
//! - [`properties`] owns the PPT shape property vocabulary;
//! - [`client_data`] and [`text`] own host-specific child records;
//! - [`validation`] keeps topology and resource checks out of encoders.

mod client_data;
mod drawing;
mod group;
mod properties;
mod shapes;
mod text;
mod validation;
pub(crate) mod wire;

#[cfg(test)]
pub(crate) use client_data::build_client_data_with_hyperlink;
#[cfg(test)]
pub(crate) use client_data::build_client_data_with_placeholder;
#[cfg(test)]
pub(crate) use drawing::create_dg_container_with_tables;
#[cfg(test)]
pub(crate) use drawing::create_dgg_container;
pub(crate) use drawing::{
    append_dg_container_with_charts_and_groups, create_blank_dg_container,
    create_dg_container_with_shapes, create_dgg_container_with_master_shape_counts,
    create_dgg_container_with_master_shape_counts_and_blips,
};
pub(crate) use group::create_group_member_container;
#[cfg(test)]
pub(crate) use group::{create_dg_container_with_group, create_group_shape_container};
#[cfg(test)]
pub(crate) use properties::build_shape_properties;
#[cfg(test)]
pub(crate) use shapes::create_user_shape_container;
#[cfg(test)]
pub(crate) use text::build_client_textbox_with_interactions;
pub(crate) use text::{build_client_textbox, build_client_textbox_formatted};
pub(crate) use wire::EscherBuilder;

pub(crate) use shapes::append_user_shape_container;
