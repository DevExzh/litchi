//! Reuse generated sources between target directories and worktrees.
//!
//! Generation takes several seconds and depends only on the schemas and on
//! this build script. An entry is one file named after the digest of every
//! input. It carries the digest of its own content, so a truncated or damaged
//! entry is never used, and it appears under its name in one step, so
//! parallel builds never see half of one. Any failure here means a cache miss,
//! never a failed build.

use std::{
    env,
    error::Error,
    fs,
    path::{Component, Path, PathBuf},
    process::{self, Command},
    time::{Duration, SystemTime},
};

use sha2::{Digest, Sha256};

/// The cache directory. An empty value or `off` turns the cache off.
pub(super) const DIRECTORY_VARIABLE: &str = "LITCHI_IWA_PROTOS_CACHE";

const MAGIC: &[u8; 16] = b"litchi-iwa-gen 1";
const DIGEST_LENGTH: usize = 32;
const MAX_ENTRIES: usize = 8;
const ABANDONED: Duration = Duration::from_secs(3600);

pub(super) struct Entry {
    path: PathBuf,
}

/// The entry for these inputs, or `None` when the cache is off or an input
/// cannot be identified. `variables` are the environment variables the
/// generator reads.
pub(super) fn entry(inputs: &[&Path], variables: &[&str]) -> Option<Entry> {
    let directory = directory()?;
    let mut digest = Sha256::new();
    digest.update(MAGIC);
    // The executable contains this script and the exact generator crates.
    add(&mut digest, &fs::read(env::current_exe().ok()?).ok()?);
    let protoc = env::var_os("PROTOC").unwrap_or_else(|| "protoc".into());
    let version = Command::new(protoc).arg("--version").output().ok()?;
    if !version.status.success() {
        return None;
    }
    add(&mut digest, &version.stdout);
    for variable in variables {
        match env::var_os(variable) {
            Some(value) => add(&mut digest, value.as_encoded_bytes()),
            None => digest.update([0]),
        }
    }
    for input in inputs {
        for (name, content) in read_tree(input)? {
            add(&mut digest, name.as_bytes());
            add(&mut digest, &content);
        }
        digest.update([0]);
    }
    let name: String = digest
        .finalize()
        .iter()
        .map(|b| format!("{b:02x}"))
        .collect();
    Some(Entry {
        path: directory.join(name),
    })
}

/// Length-prefixed, so that adjacent values cannot run into each other.
fn add(digest: &mut Sha256, value: &[u8]) {
    digest.update([1]);
    digest.update((value.len() as u64).to_le_bytes());
    digest.update(value);
}

/// The chosen directory, or by default the user's cache directory when the
/// crate is built from this repository. A published crate writes nothing
/// outside its target directory unless asked to.
fn directory() -> Option<PathBuf> {
    if let Some(chosen) = env::var_os(DIRECTORY_VARIABLE) {
        let chosen = PathBuf::from(chosen);
        return (chosen.is_absolute()).then_some(chosen);
    }
    if Path::new("Cargo.toml.orig").exists() || !Path::new("../../Cargo.toml").is_file() {
        return None;
    }
    let absolute = |name| {
        env::var_os(name)
            .map(PathBuf::from)
            .filter(|p| p.is_absolute())
    };
    let base = absolute("XDG_CACHE_HOME")
        .or_else(|| absolute("LOCALAPPDATA"))
        .or_else(|| Some(absolute("HOME")?.join(".cache")))?;
    Some(base.join("litchi").join("iwa-protos"))
}

impl Entry {
    pub(super) fn is(&self, other: &Self) -> bool {
        self.path == other.path
    }

    /// Write the entry's files into `out`, or return `false` when there is no
    /// intact entry.
    pub(super) fn restore(&self, out: &Path) -> bool {
        let Ok(bytes) = fs::read(&self.path) else {
            return false;
        };
        let Some(files) = unpack(&bytes) else {
            self.discard();
            return false;
        };
        let written = files.iter().all(|(name, content)| {
            let path = out.join(name);
            path.parent().is_some_and(|p| fs::create_dir_all(p).is_ok())
                && fs::write(path, content).is_ok()
        });
        if written {
            // The oldest entries are pruned first; this one was just used.
            let _ = fs::File::options()
                .append(true)
                .open(&self.path)
                .and_then(|file| file.set_modified(SystemTime::now()));
        }
        written
    }

    pub(super) fn discard(&self) {
        let _ = fs::remove_file(&self.path);
    }

    /// Publish the files under `out` in one step.
    pub(super) fn store(&self, out: &Path) {
        let (Some(files), Some(directory)) = (read_tree(out), self.path.parent()) else {
            return;
        };
        let temporary = self.path.with_extension(format!("{}.tmp", process::id()));
        let stored = fs::create_dir_all(directory)
            .and_then(|()| fs::write(&temporary, pack(&files)))
            .and_then(|()| fs::rename(&temporary, &self.path));
        if stored.is_err() {
            let _ = fs::remove_file(&temporary);
        }
        prune(directory);
    }
}

fn pack(files: &[(String, Vec<u8>)]) -> Vec<u8> {
    let mut body = Vec::new();
    for (name, content) in files {
        for value in [name.as_bytes(), content] {
            body.extend_from_slice(&(value.len() as u64).to_le_bytes());
            body.extend_from_slice(value);
        }
    }
    let mut packed = MAGIC.to_vec();
    packed.extend_from_slice(&Sha256::digest(&body));
    packed.extend_from_slice(&body);
    packed
}

fn unpack(bytes: &[u8]) -> Option<Vec<(&str, &[u8])>> {
    let (expected, mut body) = bytes.strip_prefix(MAGIC)?.split_at_checked(DIGEST_LENGTH)?;
    if Sha256::digest(body)[..] != *expected {
        return None;
    }
    let mut files = Vec::new();
    while !body.is_empty() {
        let name = std::str::from_utf8(take(&mut body)?).ok()?;
        let inside = Path::new(name)
            .components()
            .all(|part| matches!(part, Component::Normal(_)));
        if name.is_empty() || !inside {
            return None;
        }
        files.push((name, take(&mut body)?));
    }
    (!files.is_empty()).then_some(files)
}

fn take<'a>(body: &mut &'a [u8]) -> Option<&'a [u8]> {
    let (length, rest) = body.split_first_chunk()?;
    let length = usize::try_from(u64::from_le_bytes(*length)).ok()?;
    let (value, rest) = rest.split_at_checked(length)?;
    *body = rest;
    Some(value)
}

/// Every file under `root`, or `root` itself, in name order.
fn read_tree(root: &Path) -> Option<Vec<(String, Vec<u8>)>> {
    fn visit(path: &Path, name: String, files: &mut Vec<(String, Vec<u8>)>) -> Option<()> {
        if !path.is_dir() {
            files.push((name, fs::read(path).ok()?));
            return Some(());
        }
        for entry in fs::read_dir(path).ok()? {
            let entry = entry.ok()?;
            let part = entry.file_name().into_string().ok()?;
            let name = if name.is_empty() {
                part
            } else {
                format!("{name}/{part}")
            };
            visit(&entry.path(), name, files)?;
        }
        Some(())
    }
    let mut files = Vec::new();
    visit(root, String::new(), &mut files)?;
    files.sort_unstable();
    Some(files)
}

/// Whether a file name is one this module gives: a digest, and `.<pid>.tmp`
/// while the file is being written.
fn is_own(name: &str) -> bool {
    let digest = name.split('.').next().unwrap_or_default();
    digest.len() == 2 * DIGEST_LENGTH && digest.bytes().all(|byte| byte.is_ascii_hexdigit())
}

/// Keep the most recently used entries, and drop what stopped builds left.
fn prune(directory: &Path) {
    let Ok(found) = fs::read_dir(directory) else {
        return;
    };
    let mut entries = Vec::new();
    for file in found.flatten() {
        let Ok(used) = file.metadata().and_then(|metadata| metadata.modified()) else {
            continue;
        };
        if !file.file_name().to_str().is_some_and(is_own) {
            continue;
        }
        let path = file.path();
        if path.extension().is_none() {
            entries.push((used, path));
        } else if used.elapsed().is_ok_and(|age| age > ABANDONED) {
            let _ = fs::remove_file(path);
        }
    }
    entries.sort_unstable();
    let surplus = entries.len().saturating_sub(MAX_ENTRIES);
    for (_, path) in &entries[..surplus] {
        let _ = fs::remove_file(path);
    }
}

/// A generator run that is skipped when its output was restored.
pub(super) struct Generation(Option<buffa_build::Config>);

impl Generation {
    pub(super) fn compile(self) -> Result<(), Box<dyn Error>> {
        self.0.map_or(Ok(()), buffa_build::Config::compile)
    }
}

pub(super) trait Unless {
    /// Skip the generation when `restored` says its output is already there.
    fn unless(self, restored: bool) -> Generation;
}

impl Unless for buffa_build::Config {
    fn unless(self, restored: bool) -> Generation {
        Generation((!restored).then_some(self))
    }
}
