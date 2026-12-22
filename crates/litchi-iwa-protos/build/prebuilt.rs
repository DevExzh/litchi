//! Use the generated sources that a published crate carries.
//!
//! `tools/publish_crates.py` stages the checked generator output in
//! `prebuilt/` while Cargo packages this crate, so that its users need no
//! `protoc`. The staged sources carry a digest of the schemas they were
//! generated from, so that they are never used with different schemas.

use std::{
    error::Error,
    fs, io,
    path::{Path, PathBuf},
};

use sha2::{Digest, Sha256};

const DIRECTORY: &str = "prebuilt";

/// Lies next to the generated sources. `tools/publish_crates.py` reads it too.
const SCHEMA_DIGEST_FILE: &str = "schemas.sha256";

/// The packaged sources. Only a Cargo package carries `Cargo.toml.orig`:
/// checkouts always run the generator, also during release staging.
pub(super) fn directory() -> Option<&'static Path> {
    let directory = Path::new(DIRECTORY);
    (Path::new("Cargo.toml.orig").is_file() && directory.is_dir()).then_some(directory)
}

/// The digest of every `.proto` file under `directories`, in name order.
/// File times, path separators and CRLF line endings do not change it.
///
/// `schema_digest` in `tools/publish_crates.py` computes the same value.
pub(super) fn schema_digest(directories: &[&Path]) -> io::Result<String> {
    fn visit(directory: &Path, name: &str, files: &mut Vec<(String, PathBuf)>) -> io::Result<()> {
        for entry in fs::read_dir(directory)? {
            let path = entry?.path();
            let part = path.file_name().unwrap_or_default().to_string_lossy();
            let name = format!("{name}/{part}");
            if path.is_dir() {
                visit(&path, &name, files)?;
            } else if path
                .extension()
                .is_some_and(|extension| extension == "proto")
            {
                files.push((name, path));
            }
        }
        Ok(())
    }
    let mut files = Vec::new();
    for directory in directories {
        let name = directory.file_name().unwrap_or_default().to_string_lossy();
        visit(directory, &name, &mut files)?;
    }
    files.sort_unstable();
    let mut digest = Sha256::new();
    for (name, path) in files {
        // A name holds no NUL and a digest has a fixed length, so adjacent
        // values cannot run into each other.
        digest.update(name.as_bytes());
        digest.update([0]);
        digest.update(Sha256::digest(with_unix_line_endings(fs::read(path)?)));
    }
    let digest = digest.finalize();
    Ok(digest.iter().map(|byte| format!("{byte:02x}")).collect())
}

fn with_unix_line_endings(content: Vec<u8>) -> Vec<u8> {
    let mut unix = Vec::with_capacity(content.len());
    let mut bytes = content.into_iter().peekable();
    while let Some(byte) = bytes.next() {
        if byte != b'\r' || bytes.peek() != Some(&b'\n') {
            unix.push(byte);
        }
    }
    unix
}

/// Note which schemas the sources in `directory` were generated from.
pub(super) fn record(directory: &Path, schemas: &str) -> io::Result<()> {
    fs::write(directory.join(SCHEMA_DIGEST_FILE), format!("{schemas}\n"))
}

/// Refuse sources that were generated from other schemas than `schemas`.
pub(super) fn check(directory: &Path, schemas: &str) -> Result<(), Box<dyn Error>> {
    let path = directory.join(SCHEMA_DIGEST_FILE);
    let recorded = fs::read_to_string(&path)
        .map_err(|error| format!("cannot read {}: {error}", path.display()))?;
    if recorded.trim_end() == schemas {
        return Ok(());
    }
    Err(format!(
        "the schemas of this package do not match the Rust sources in `{DIRECTORY}`, which were \
         generated from other `.proto` files. If you changed a schema, delete the `{DIRECTORY}` \
         directory and install `protoc` to generate the sources again; otherwise restore the \
         original package"
    )
    .into())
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
