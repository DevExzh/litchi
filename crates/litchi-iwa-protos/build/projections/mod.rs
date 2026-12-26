mod archive;
mod budget;
mod cells;
mod charts;
mod creation;
mod drawables;
mod fragments;
mod media;
mod pages;
mod slides;
mod tables;
mod text;

use std::{
    env,
    error::Error,
    path::{Path, PathBuf},
};

use super::native;

/// Write every generated source, unless `restored` says that `OUT_DIR` holds
/// them already, and check all of them in both cases.
pub(super) fn generate(
    proto_directory: &Path,
    buffa_projection_directory: &Path,
    proto_files: &[PathBuf],
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    if !restored {
        native::generate(proto_directory, proto_files)?;
    }

    archive::headers(buffa_projection_directory, restored)?;
    text::storage(buffa_projection_directory, restored)?;
    tables::categories(buffa_projection_directory, restored)?;
    slides::document(buffa_projection_directory, restored)?;
    charts::caption(buffa_projection_directory, restored)?;
    media::generate(buffa_projection_directory, restored)?;
    charts::settings(buffa_projection_directory, restored)?;
    tables::structure(buffa_projection_directory, restored)?;
    drawables::generate(buffa_projection_directory, restored)?;
    tables::settings(buffa_projection_directory, restored)?;
    cells::generate(buffa_projection_directory, restored)?;
    archive::metadata(buffa_projection_directory, restored)?;
    creation::generate(buffa_projection_directory, restored)?;
    tables::formula(buffa_projection_directory, restored)?;
    slides::presentation(buffa_projection_directory, restored)?;
    pages::generate(buffa_projection_directory, restored)?;
    text::attachments(buffa_projection_directory, restored)?;
    fragments::enforce_lazy_view_fragment_charges(&PathBuf::from(env::var("OUT_DIR")?))?;

    Ok(())
}
