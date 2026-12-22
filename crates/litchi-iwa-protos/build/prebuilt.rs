//! Use the generated sources that a published crate carries.
//!
//! `tools/publish_crates.py` stages the checked generator output in
//! `prebuilt/` while Cargo packages this crate, so that its users need no
//! `protoc`.

use std::{fs, io, path::Path};

const DIRECTORY: &str = "prebuilt";

/// The packaged sources. Only a Cargo package carries `Cargo.toml.orig`:
/// checkouts always run the generator, also during release staging.
pub(super) fn directory() -> Option<&'static Path> {
    let directory = Path::new(DIRECTORY);
    (Path::new("Cargo.toml.orig").is_file() && directory.is_dir()).then_some(directory)
}

pub(super) fn copy(source: &Path, destination: &Path) -> io::Result<()> {
    fs::create_dir_all(destination)?;
    for entry in fs::read_dir(source)? {
        let entry = entry?;
        let target = destination.join(entry.file_name());
        if entry.file_type()?.is_dir() {
            copy(&entry.path(), &target)?;
        } else {
            fs::copy(entry.path(), target)?;
        }
    }
    Ok(())
}
