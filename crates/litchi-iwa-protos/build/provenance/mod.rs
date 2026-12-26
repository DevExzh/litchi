mod archive;
mod cells;
mod charts;
mod drawables;
mod formats;
mod hidden_state;
mod inventory;
mod media;
mod pages;
mod pages_routes;
mod proto;
mod rust;
mod slides;
mod tables;
mod text;

use std::{error::Error, path::Path};

use super::{BUFFA_PROJECTION_DIRECTORY, PROTO_DIRECTORY};

/// Check that the schemas, their projections and the handwritten codecs and
/// consumers still belong together. Needs no generated output.
pub(crate) fn enforce_source_rules() -> Result<(), Box<dyn Error>> {
    let proto_directory = Path::new(PROTO_DIRECTORY);
    let buffa_projection_directory = Path::new(BUFFA_PROJECTION_DIRECTORY);
    inventory::enforce_projection_schema_ratchets(buffa_projection_directory)?;
    inventory::enforce_production_ingress_ratchets()?;
    text::enforce_text_projection_provenance(proto_directory, buffa_projection_directory)?;
    tables::enforce_group_node_category_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    slides::enforce_keynote_document_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    charts::enforce_keynote_chart_caption_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    media::enforce_keynote_movie_caption_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    media::enforce_movie_playback_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    media::enforce_image_adjustments_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    media::enforce_keynote_movie_geometry_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    media::enforce_keynote_media_properties_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    charts::enforce_keynote_chart_title_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    charts::enforce_keynote_chart_legend_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    charts::enforce_chart_arrangement_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    charts::enforce_chart_metadata_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    charts::enforce_chart_data_projection_provenance(proto_directory, buffa_projection_directory)?;
    charts::enforce_keynote_chart_axis_title_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    charts::enforce_keynote_chart_axis_value_settings_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    slides::enforce_keynote_show_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    slides::enforce_keynote_theme_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    slides::enforce_theme_projection_provenance(proto_directory, buffa_projection_directory)?;
    slides::enforce_keynote_placeholder_text_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    slides::enforce_keynote_speaker_notes_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    slides::enforce_keynote_slide_drawables_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    slides::enforce_keynote_slide_number_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    text::enforce_number_attachment_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    slides::enforce_keynote_soundtrack_settings_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    slides::enforce_keynote_slide_transition_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    slides::enforce_keynote_slide_background_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    text::enforce_comment_storage_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    tables::enforce_numbers_names_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    tables::enforce_numbers_sheet_order_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    pages::enforce_pages_drawable_order_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    tables::enforce_table_header_settings_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    tables::enforce_table_title_projection_provenance(proto_directory, buffa_projection_directory)?;
    tables::enforce_numbers_table_sort_order_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    cells::enforce_table_cell_projection_provenance(proto_directory, buffa_projection_directory)?;
    tables::enforce_table_physical_sort_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    cells::enforce_numbers_table_data_list_provenance(proto_directory, buffa_projection_directory)?;
    formats::enforce_numbers_table_cell_pop_up_menu_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    formats::enforce_numbers_table_cell_control_codec_provenance(proto_directory)?;
    formats::enforce_numbers_table_cell_text_format_codec_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    formats::enforce_numbers_table_cell_date_time_format_codec_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    formats::enforce_numbers_table_cell_custom_format_codec_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    formats::enforce_numbers_table_cell_duration_format_codec_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    archive::enforce_package_metadata_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    cells::enforce_formula_projection_provenance(proto_directory, buffa_projection_directory)?;
    pages_routes::enforce_pages_native_message_provenance(proto_directory)?;
    pages::enforce_pages_body_projection_provenance(proto_directory, buffa_projection_directory)?;
    hidden_state::enforce_pages_hidden_state_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    pages::enforce_pages_media_projection_provenance(proto_directory, buffa_projection_directory)?;
    drawables::enforce_drawable_parent_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    drawables::enforce_drawable_container_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    media::enforce_keynote_media_creation_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    media::enforce_keynote_build_creation_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    pages::enforce_pages_movie_caption_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    pages::enforce_pages_footnote_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    pages::enforce_pages_footnote_marker_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    pages::enforce_pages_section_background_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    pages::enforce_pages_section_projection_provenance(
        proto_directory,
        buffa_projection_directory,
    )?;
    tables::enforce_table_info_projection_provenance(proto_directory, buffa_projection_directory)?;
    Ok(())
}
