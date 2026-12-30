//! Parameters retained for OOXML publication.
use super::{
    Error, Limits, Mode, Result, agile, container, malformed, standard, validate_password,
};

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

    /// Encrypt an OPC package in a new container with the parameters returned by
    /// [`super::Opened::profile`].
    ///
    /// # Errors
    ///
    /// Returns the same policy and output errors as [`super::encrypt`].
    pub fn encrypt(self, bytes: Vec<u8>, password: &str, limits: &Limits) -> Result<Vec<u8>> {
        self.encrypt_inner(bytes, password, limits, None)
    }

    /// Encrypt a replacement OPC package while preserving the other streams,
    /// storages and directory metadata of its original encrypted container.
    /// Supply the same container passed to [`super::open_encrypted`].
    ///
    /// # Errors
    ///
    /// Returns the policy and output errors of [`Self::encrypt`], or an error
    /// identifying an outer entry that cannot be preserved.
    pub fn encrypt_preserving(
        self,
        bytes: Vec<u8>,
        password: &str,
        limits: &Limits,
        original: &[u8],
    ) -> Result<Vec<u8>> {
        self.encrypt_inner(bytes, password, limits, Some(original))
    }

    fn encrypt_inner(
        self,
        bytes: Vec<u8>,
        password: &str,
        limits: &Limits,
        original: Option<&[u8]>,
    ) -> Result<Vec<u8>> {
        let validated = limits.validate()?;
        if bytes.is_empty() {
            return Err(malformed("cannot encrypt an empty OPC package"));
        }
        if password.is_empty() {
            return Err(Error::PasswordRequired);
        }
        Limits::bytes("plaintext", bytes.len(), validated.max_plaintext_bytes)?;
        validate_password(password, &validated)?;

        let (info, encrypted) = match self.mode {
            Mode::Standard | Mode::StandardAes192 | Mode::StandardAes256 => {
                standard::encrypt(bytes, password, self.mode, &validated)
            },
            _ => agile::encrypt(bytes, password, self, &validated),
        }?;
        container::wrap(&info, encrypted, &validated, original)
    }
}
