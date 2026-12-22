use crate::error::ENCRYPTED_OPEN;
use litchi_core::{
    Error, Result,
    edit::{Refusal, RefusalKind},
};
use std::num::NonZeroU32;

#[cfg(feature = "encryption")]
mod crypto;
#[cfg(feature = "encryption")]
pub(crate) use crypto::{decrypt_entry, encrypt_entry, validate_plaintext_size};

pub(super) const ENCRYPTED_WRITE: Refusal = Refusal::new(
    RefusalKind::UnsupportedOperation,
    "ODF package encryption",
    ENCRYPTED_OPEN.reason(),
);

pub(super) fn require_support(refusal: Refusal) -> Result<()> {
    if cfg!(feature = "encryption") {
        Ok(())
    } else {
        Err(Error::Refused(refusal))
    }
}

#[cfg(not(feature = "encryption"))]
pub(super) fn encrypt_entry(
    _: &[u8],
    _: &str,
    _: Profile,
) -> Result<(Vec<u8>, super::manifest::ManifestEncryption)> {
    Err(Error::Refused(ENCRYPTED_WRITE))
}

#[cfg(not(feature = "encryption"))]
pub(super) fn decrypt_entry(
    _: &[u8],
    _: &str,
    _: &super::manifest::ManifestEncryption,
    _: u64,
) -> Result<Vec<u8>> {
    Err(Error::Refused(ENCRYPTED_OPEN))
}

#[cfg(not(feature = "encryption"))]
pub(super) fn validate_plaintext_size(_: u64) -> Result<()> {
    Err(Error::Refused(ENCRYPTED_OPEN))
}

/// Cipher used to encrypt ODF package payload entries.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Cipher {
    Aes128Cbc,
    Aes192Cbc,
    Aes256Cbc,
    Aes128Gcm,
    Aes192Gcm,
    Aes256Gcm,
    /// Legacy Blowfish CFB8 with a key size in bytes from 4 through 56.
    BlowfishCfb8 {
        key_size: u16,
    },
}

impl Cipher {
    fn key_size(self) -> u16 {
        match self {
            Self::Aes128Cbc | Self::Aes128Gcm => 16,
            Self::Aes192Cbc | Self::Aes192Gcm => 24,
            Self::Aes256Cbc | Self::Aes256Gcm => 32,
            Self::BlowfishCfb8 { key_size } => key_size,
        }
    }
}

/// Digest used to turn the password into KDF input.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum StartKey {
    Sha1,
    Sha256,
}

/// Password-based key derivation settings.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Kdf {
    Pbkdf2 {
        iterations: NonZeroU32,
    },
    Argon2id {
        iterations: NonZeroU32,
        memory_kib: NonZeroU32,
        lanes: NonZeroU32,
    },
}

/// Validated encryption settings for ODF package authoring.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Profile {
    cipher: Cipher,
    start_key: StartKey,
    kdf: Kdf,
}

impl Profile {
    /// Build and validate a custom encryption profile.
    ///
    /// # Errors
    ///
    /// Returns an error when the cipher key size or KDF parameters exceed the
    /// supported ODF encryption limits.
    pub fn new(cipher: Cipher, start_key: StartKey, kdf: Kdf) -> Result<Self> {
        let profile = Self {
            cipher,
            start_key,
            kdf,
        };
        profile.validate()?;
        Ok(profile)
    }

    /// AES-256-CBC with SHA-256 and PBKDF2 for broad ODF compatibility.
    #[must_use]
    pub fn compatible() -> Self {
        Self {
            cipher: Cipher::Aes256Cbc,
            start_key: StartKey::Sha256,
            kdf: Kdf::Pbkdf2 {
                iterations: NonZeroU32::new(100_000).unwrap_or(NonZeroU32::MIN),
            },
        }
    }

    /// AES-256-GCM with SHA-256 and Argon2id for authenticated encryption.
    #[must_use]
    pub fn authenticated() -> Self {
        Self {
            cipher: Cipher::Aes256Gcm,
            start_key: StartKey::Sha256,
            kdf: Kdf::Argon2id {
                iterations: NonZeroU32::new(3).unwrap_or(NonZeroU32::MIN),
                memory_kib: NonZeroU32::new(65_536).unwrap_or(NonZeroU32::MIN),
                lanes: NonZeroU32::MIN,
            },
        }
    }

    #[must_use]
    pub fn cipher(self) -> Cipher {
        self.cipher
    }

    #[must_use]
    pub fn start_key(self) -> StartKey {
        self.start_key
    }

    #[must_use]
    pub fn kdf(self) -> Kdf {
        self.kdf
    }

    fn validate(self) -> Result<()> {
        let key_size = self.cipher.key_size();
        if !(4..=56).contains(&key_size) {
            return Err(Error::InvalidFormat(format!(
                "Blowfish key size {key_size} is outside the supported range of 4 through 56 bytes"
            )));
        }
        match self.kdf {
            Kdf::Pbkdf2 { iterations }
                if iterations.get() > super::manifest::MAX_PBKDF2_ITERATIONS =>
            {
                Err(Error::InvalidFormat(
                    "PBKDF2 iteration count exceeds the supported limit".to_string(),
                ))
            },
            Kdf::Argon2id {
                iterations,
                memory_kib,
                lanes,
            } if iterations.get() > super::manifest::MAX_ARGON2_ITERATIONS
                || memory_kib.get() > super::manifest::MAX_ARGON2_MEMORY_KIB
                || lanes.get() > super::manifest::MAX_ARGON2_LANES
                || memory_kib.get() < 8 * lanes.get()
                || u64::from(memory_kib.get()) * u64::from(iterations.get())
                    > super::manifest::MAX_ARGON2_WORK_KIB_PASSES =>
            {
                Err(Error::InvalidFormat(
                    "Argon2id parameters exceed supported resource limits".to_string(),
                ))
            },
            Kdf::Argon2id { .. } if !matches!(key_size, 16 | 24 | 32) => Err(Error::InvalidFormat(
                "Argon2id derived key size must be 16, 24, or 32 bytes".to_string(),
            )),
            Kdf::Pbkdf2 { .. } | Kdf::Argon2id { .. } => Ok(()),
        }
    }
}
