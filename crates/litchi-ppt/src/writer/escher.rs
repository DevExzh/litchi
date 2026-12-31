//! PPT-specific Escher (Office Drawing) writer facade.
//!
//! The facade keeps the historical `crate::writer::escher` paths stable while
//! layering PPT semantic inputs over the shared `litchi-odraw` wire substrate.
//!
//! - `model` owns PPT property vocabulary and typed shape data.
//! - `codec` owns PPT-specific record assembly.
//! - `tests` exercises the facade and its byte-level contracts.

/// PPT-specific record types embedded in Escher.
pub(crate) mod ppt_record_type {
    /// `OEPlaceholderAtom`.
    pub(crate) const OE_PLACEHOLDER_ATOM: u16 = 0x0BC3;
}

mod codec;
mod model;
mod semantic;
#[cfg(test)]
mod tests;

// Shared OfficeArt wire vocabulary. The record grammar itself remains owned by
// the format-neutral OfficeArt substrate. The aliases are PPT-internal facade
// names retained only for the other PPT writer modules.
pub(crate) use litchi_odraw::shape::Flags as ShapeFlags;
pub(crate) use litchi_odraw::write::{
    COMPLEX as PROPERTY_FLAG_COMPLEX, Property as EscherProperty, Sp as EscherSpData, record_type,
    shape_type,
};

pub use model::FreeformGeometry;

pub(crate) use model::{
    BG_SHAPE_PROPERTIES, ChildAnchor, DGG_DEFAULT_PROPERTIES, EscherDgData, EscherDggHeader,
    EscherHeader, EscherSpgrData, FileIdCluster, SplitMenuColors, UserShapeData, header_version,
    ppt_prop_value, prop_id,
};

pub(crate) use codec::{
    EscherBuilder, append_background, append_dg_container_with_charts_and_groups,
    build_client_textbox, build_client_textbox_formatted_with_interactions, build_dgg_container,
    create_blank_dg_container, create_dg_container_with_shapes, create_group_member_container,
    interaction_data,
};

pub(crate) use semantic::{GroupChild, GroupShape};

#[cfg(test)]
pub(crate) use codec::wire::Drawing as EscherDrawing;
#[cfg(test)]
pub(crate) use codec::{
    build_client_data_with_hyperlink, build_client_data_with_placeholder,
    build_client_textbox_formatted, build_client_textbox_with_interactions, build_shape_properties,
    create_dg_container_with_group, create_dg_container_with_tables, create_dgg_container,
    create_group_shape_container, create_user_shape_container,
};

/// Error type for PPT operations.
pub(crate) type Error = std::io::Error;

pub(crate) use codec::{append_user_shape_container, frame_properties};
