//! Parameters retained for OOXML publication.
use super::{Error, Limits, Mode, Result, agile, malformed, standard, validate_password};

/// The original content cipher and hash, password wrapper and iteration count.
/// Contains no key material. Re-encryption generates fresh salts and keys.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Profile {
    pub(super) mode: Mode,
    pub(super) wrapper: Mode,
    pub(super) spin_count: u32,
}

impl Profile {
    pub(super) fn new(mode: Mode) -> Self {
        Self {
            mode,
            wrapper: mode,
            spin_count: if mode.is_standard() {
                standard::SPIN_COUNT
            } else {
                agile::SPIN_COUNT
            },
        }
    }

    /// Encrypt a replacement OPC package with the parameters returned by
    /// [`super::Opened::profile`].
    ///
    /// # Errors
    ///
    /// Returns the same policy and output errors as [`super::encrypt`].
    pub fn encrypt(self, bytes: Vec<u8>, password: &str, limits: &Limits) -> Result<Vec<u8>> {
        let validated = limits.validate()?;
        if bytes.is_empty() {
            return Err(malformed("cannot encrypt an empty OPC package"));
        }
        if password.is_empty() {
            return Err(Error::PasswordRequired);
        }
        Limits::bytes("plaintext", bytes.len(), validated.max_plaintext_bytes)?;
        validate_password(password, &validated)?;

        match self.mode {
            Mode::Standard | Mode::StandardAes192 | Mode::StandardAes256 => {
                standard::encrypt(bytes, password, self.mode, &validated)
            },
            _ => agile::encrypt(bytes, password, self, &validated),
        }
    }
}
