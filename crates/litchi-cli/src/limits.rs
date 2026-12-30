//! The resource limits the global options raise: the XLS external-link
//! bounds every open applies, and the XML attribute bound of XLSX saves.

use std::path::Path;
use std::sync::OnceLock;

use litchi_ops::{Code, Error, ExternalLinkLimits, File, OpenOptions, Result, SaveOptions};

/// The limits of this run, set once from the command line.
struct Limits {
    open: OpenOptions,
    xml_attribute_limit: Option<usize>,
    password_env: Option<String>,
}

static LIMITS: OnceLock<Limits> = OnceLock::new();

/// Record the limits the global options select, refusing a value outside
/// its bound as an invalid argument.
pub(crate) fn install(
    xls_max_external_sheets: Option<usize>,
    xls_max_cached_cells: Option<usize>,
    xml_attribute_limit: Option<usize>,
    password_env: Option<String>,
) -> Result<()> {
    let invalid = |flag: &str, maximum: usize| {
        Error::new(
            Code::InvalidArgument,
            format!("{flag} must be between 1 and {maximum}"),
        )
    };
    let mut external = ExternalLinkLimits::new();
    if let Some(value) = xls_max_external_sheets {
        external = external.with_max_external_sheets(value).map_err(|_| {
            invalid(
                "--xls-max-external-sheets",
                ExternalLinkLimits::MAX_EXTERNAL_SHEETS,
            )
        })?;
    }
    if let Some(value) = xls_max_cached_cells {
        external = external.with_max_cached_cells(value).map_err(|_| {
            invalid(
                "--xls-max-cached-cells",
                ExternalLinkLimits::MAX_CACHED_CELLS,
            )
        })?;
    }
    if let Some(value) = xml_attribute_limit
        && (value == 0 || value > SaveOptions::MAX_XLSX_XML_ATTRIBUTE_LIMIT)
    {
        return Err(invalid(
            "--xml-attribute-limit",
            SaveOptions::MAX_XLSX_XML_ATTRIBUTE_LIMIT,
        ));
    }
    let _ = LIMITS.set(Limits {
        open: OpenOptions::new().xls_external_link_limits(external),
        xml_attribute_limit,
        password_env,
    });
    Ok(())
}

/// Open `path` under the limits of this run, for a command that saves once.
pub(crate) fn open(path: impl AsRef<Path>) -> Result<File> {
    let path = path.as_ref();
    unlock(litchi_ops::open_with(
        path,
        &open_options().for_one_shot(path),
    )?)
}

/// Open `path` for a command that saves several times. An earlier save may
/// replace `path` itself, so the file keeps what later saves need.
pub(crate) fn open_for_saves(path: impl AsRef<Path>) -> Result<File> {
    unlock(litchi_ops::open_with(path, &open_options())?)
}

pub(crate) fn password(name: &str) -> Result<litchi_ops::Password> {
    std::env::var(name)
        .map(litchi_ops::Password::new)
        .map_err(|_| {
            Error::new(
                Code::InvalidArgument,
                "the password environment variable is missing or is not valid UTF-8",
            )
        })
}

fn unlock(file: File) -> Result<File> {
    let Some(name) = LIMITS
        .get()
        .and_then(|limits| limits.password_env.as_deref())
    else {
        return Ok(file);
    };
    let File::Locked(locked) = file else {
        return Err(Error::new(
            Code::InvalidArgument,
            "--password-env requires a locked input",
        ));
    };
    locked.unlock(password(name)?)
}

fn open_options() -> OpenOptions {
    LIMITS
        .get()
        .map(|limits| limits.open.clone())
        .unwrap_or_default()
}

/// The save options of this run: the defaults, with the XML attribute bound
/// of XLSX saves when `--xml-attribute-limit` raised it.
pub(crate) fn save_options() -> SaveOptions {
    match LIMITS.get().and_then(|limits| limits.xml_attribute_limit) {
        Some(attributes) => SaveOptions::new().xlsx_xml_attribute_limit(attributes),
        None => SaveOptions::new(),
    }
}

pub(crate) fn read_input(path: &Path, description: &str) -> Result<Vec<u8>> {
    litchi_core::source::open_input_file(path)
        .and_then(|mut file| {
            let mut bytes = Vec::new();
            std::io::Read::read_to_end(&mut file, &mut bytes)?;
            Ok(bytes)
        })
        .map_err(|error| {
            let code = if error.kind() == std::io::ErrorKind::NotFound {
                Code::FileNotFound
            } else {
                Code::IoError
            };
            Error::new(code, format!("reading the {description} failed: {error}"))
        })
}
