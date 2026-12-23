//! Typed, namespace-aware parsing of `META-INF/manifest.xml`.

use crate::XmlStreamLimits;
use crate::package as common_package;
use base64::Engine as _;
use base64::engine::general_purpose::STANDARD as BASE64_STANDARD;
use litchi_core::{Error, Result};
use std::collections::HashMap;
use std::num::NonZeroU32;

pub(crate) const MAX_PBKDF2_ITERATIONS: u32 = 10_000_000;
const MAX_SALT_BYTES: usize = 1_024;
pub(crate) const MAX_ARGON2_ITERATIONS: u32 = 10;
pub(crate) const MAX_ARGON2_MEMORY_KIB: u32 = 262_144;
pub(crate) const MAX_ARGON2_LANES: u32 = 16;
pub(crate) const MAX_ARGON2_WORK_KIB_PASSES: u64 = 1_048_576;

fn try_copy_bytes(value: &[u8], resource: &'static str) -> Result<Vec<u8>> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(value.len())
        .map_err(|source| Error::Allocation { resource, source })?;
    output.extend_from_slice(value);
    Ok(output)
}

fn try_copy_string(value: &str, resource: &'static str) -> Result<String> {
    let mut output = String::new();
    output
        .try_reserve_exact(value.len())
        .map_err(|source| Error::Allocation { resource, source })?;
    output.push_str(value);
    Ok(output)
}

/// ODF manifest (`META-INF/manifest.xml`).
#[derive(Debug, Clone)]
pub struct Manifest {
    pub mimetype: String,
    pub entries: HashMap<String, ManifestEntry>,
}

/// One file entry in the ODF manifest.
#[derive(Debug, Clone)]
pub struct ManifestEntry {
    pub media_type: String,
    pub size: Option<u64>,
    pub encryption: Option<ManifestEncryption>,
}

/// Complete password-encryption descriptor for one package entry.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ManifestEncryption {
    pub checksum: Option<ManifestChecksum>,
    pub algorithm: ManifestEncryptionAlgorithm,
    pub start_key: ManifestStartKeyGeneration,
    pub key_derivation: ManifestKeyDerivation,
}

/// Integrity checksum over the first 1024 decrypted compressed bytes.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ManifestChecksum {
    pub algorithm: ManifestChecksumAlgorithm,
    pub value: Vec<u8>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ManifestChecksumAlgorithm {
    Sha1First1024,
    Sha256First1024,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ManifestEncryptionAlgorithm {
    Aes128Cbc { iv: [u8; 16] },
    Aes192Cbc { iv: [u8; 16] },
    Aes256Cbc { iv: [u8; 16] },
    Aes128Gcm { iv: [u8; 12] },
    Aes192Gcm { iv: [u8; 12] },
    Aes256Gcm { iv: [u8; 12] },
    BlowfishCfb8 { iv: [u8; 8] },
}

impl ManifestEncryptionAlgorithm {
    pub(crate) const fn accepts_key_size(&self, key_size: u16) -> bool {
        match self {
            Self::Aes128Cbc { .. } | Self::Aes128Gcm { .. } => key_size == 16,
            Self::Aes192Cbc { .. } | Self::Aes192Gcm { .. } => key_size == 24,
            Self::Aes256Cbc { .. } | Self::Aes256Gcm { .. } => key_size == 32,
            Self::BlowfishCfb8 { .. } => key_size >= 4 && key_size <= 56,
        }
    }

    const fn key_size_description(&self) -> &'static str {
        match self {
            Self::Aes128Cbc { .. } | Self::Aes128Gcm { .. } => "16",
            Self::Aes192Cbc { .. } | Self::Aes192Gcm { .. } => "24",
            Self::Aes256Cbc { .. } | Self::Aes256Gcm { .. } => "32",
            Self::BlowfishCfb8 { .. } => "4 through 56",
        }
    }

    pub(crate) const fn is_aead(&self) -> bool {
        matches!(
            self,
            Self::Aes128Gcm { .. } | Self::Aes192Gcm { .. } | Self::Aes256Gcm { .. }
        )
    }

    pub(crate) const fn fixed_key_size(&self) -> Option<u16> {
        match self {
            Self::Aes128Cbc { .. } | Self::Aes128Gcm { .. } => Some(16),
            Self::Aes192Cbc { .. } | Self::Aes192Gcm { .. } => Some(24),
            Self::Aes256Cbc { .. } | Self::Aes256Gcm { .. } => Some(32),
            Self::BlowfishCfb8 { .. } => None,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ManifestStartKeyGeneration {
    Sha1,
    Sha256,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ManifestKeyDerivation {
    Pbkdf2 {
        salt: Vec<u8>,
        iterations: NonZeroU32,
        key_size: u16,
    },
    Argon2id {
        salt: Vec<u8>,
        iterations: NonZeroU32,
        memory_kib: NonZeroU32,
        lanes: NonZeroU32,
        key_size: Option<u16>,
    },
}

#[derive(Default)]
struct PartialEncryption {
    checksum: Option<ManifestChecksum>,
    algorithm: Option<ManifestEncryptionAlgorithm>,
    start_key: Option<ManifestStartKeyGeneration>,
    key_derivation: Option<ManifestKeyDerivation>,
}

/// Where the observer is inside one `manifest:file-entry`.
///
/// ```text
/// Idle       --Start(FileEntry)-->      Entry
/// Entry      --Start(EncryptionData)--> Encrypting
/// Encrypting --End(EncryptionData)-->   Encrypted
/// Encrypted  --Start(EncryptionData)--> Encrypting  (a repeated element replaces the descriptor)
/// Entry      --End(FileEntry)-->        Idle
/// Encrypted  --End(FileEntry)-->        Idle        (the descriptor is recorded for the path)
/// Idle       --End(FileEntry)-->        Idle
/// ```
///
/// Algorithm, start-key and key-derivation children are accepted only while
/// `Encrypting`. Every other structural event is an error. An error is
/// terminal: the manifest scanner delivers no further events to an observer
/// that has failed, so the state left behind by a failed event is not read.
#[derive(Default)]
enum EntryState {
    /// Outside every file entry.
    #[default]
    Idle,
    /// Inside a file entry that has no encryption data so far.
    Entry { path: String, size: Option<u64> },
    /// Inside the file entry's open `manifest:encryption-data` element.
    Encrypting {
        path: String,
        size: Option<u64>,
        partial: PartialEncryption,
    },
    /// After a complete `manifest:encryption-data` element.
    Encrypted {
        path: String,
        size: Option<u64>,
        descriptor: ManifestEncryption,
    },
}

#[derive(Default)]
struct TypedManifestObserver {
    #[cfg(not(feature = "encryption"))]
    opening_package: bool,
    entry: EntryState,
    encrypted_entries: HashMap<String, ManifestEncryption>,
}

impl TypedManifestObserver {
    fn partial_encryption(&mut self) -> Result<&mut PartialEncryption> {
        match &mut self.entry {
            EntryState::Encrypting { partial, .. } => Ok(partial),
            EntryState::Idle | EntryState::Entry { .. } | EntryState::Encrypted { .. } => {
                Err(Error::InvalidFormat(
                    "Encryption child appears outside encryption-data".to_string(),
                ))
            },
        }
    }

    /// Leaves the file entry for its `manifest:encryption-data` element and
    /// returns the entry's path and size.
    fn enter_encryption_data(&mut self) -> Result<(String, Option<u64>)> {
        match std::mem::take(&mut self.entry) {
            EntryState::Entry { path, size } | EntryState::Encrypted { path, size, .. } => {
                // An encrypted attachment does not prevent reading clear content.
                #[cfg(not(feature = "encryption"))]
                if self.opening_package
                    && matches!(
                        path.as_str(),
                        crate::constants::ODF_CONTENT | crate::error::ENCRYPTED_PACKAGE
                    )
                {
                    return Err(Error::Refused(crate::error::ENCRYPTED_OPEN));
                }
                Ok((path, size))
            },
            EntryState::Idle | EntryState::Encrypting { .. } => Err(Error::InvalidFormat(
                "Misplaced or duplicate manifest encryption data".to_string(),
            )),
        }
    }
}

impl common_package::ManifestScanObserver for TypedManifestObserver {
    fn wants_attributes(&self) -> bool {
        true
    }

    fn event(
        &mut self,
        event: common_package::ManifestScanEvent,
        attributes: Option<common_package::ManifestScanAttributes>,
        file_entry_path: Option<&str>,
        file_entry_size: Option<u64>,
    ) -> Result<()> {
        use common_package::{ManifestScanElement, ManifestScanEvent};

        match event {
            ManifestScanEvent::Start(ManifestScanElement::FileEntry) => {
                if !matches!(self.entry, EntryState::Idle) {
                    return Err(Error::InvalidFormat(
                        "Nested manifest file entries are invalid".to_string(),
                    ));
                }
                let path = file_entry_path.ok_or_else(|| {
                    Error::InvalidFormat("Manifest file entry has no full path".to_string())
                })?;
                self.entry = EntryState::Entry {
                    path: try_copy_string(path, "ODF encrypted manifest path")?,
                    size: file_entry_size,
                };
            },
            ManifestScanEvent::Empty(ManifestScanElement::FileEntry) => {
                // Neutral file-entry validation and indexing are owned by
                // litchi-odf-common. There is no encryption subtree to
                // inspect on an empty element.
            },
            ManifestScanEvent::Start(ManifestScanElement::EncryptionData) => {
                let (path, size) = self.enter_encryption_data()?;
                self.entry = EntryState::Encrypting {
                    path,
                    size,
                    partial: PartialEncryption {
                        checksum: parse_encryption_checksum(required_attributes(attributes)?)?,
                        ..PartialEncryption::default()
                    },
                };
            },
            ManifestScanEvent::Empty(ManifestScanElement::EncryptionData) => {
                self.enter_encryption_data()?;
                parse_encryption_checksum(required_attributes(attributes)?)?;
                return Err(Error::InvalidFormat(
                    "ODF package has encrypted entries with incomplete encryption metadata"
                        .to_string(),
                ));
            },
            ManifestScanEvent::Start(ManifestScanElement::Algorithm)
            | ManifestScanEvent::Empty(ManifestScanElement::Algorithm) => {
                let encryption = self.partial_encryption()?;
                let algorithm = parse_algorithm(required_attributes(attributes)?)?;
                set_once(&mut encryption.algorithm, algorithm, "algorithm")?;
            },
            ManifestScanEvent::Start(ManifestScanElement::StartKeyGeneration)
            | ManifestScanEvent::Empty(ManifestScanElement::StartKeyGeneration) => {
                let encryption = self.partial_encryption()?;
                let start_key = parse_start_key(required_attributes(attributes)?)?;
                set_once(&mut encryption.start_key, start_key, "start-key-generation")?;
            },
            ManifestScanEvent::Start(ManifestScanElement::KeyDerivation)
            | ManifestScanEvent::Empty(ManifestScanElement::KeyDerivation) => {
                let encryption = self.partial_encryption()?;
                let key_derivation = parse_key_derivation(required_attributes(attributes)?)?;
                set_once(
                    &mut encryption.key_derivation,
                    key_derivation,
                    "key-derivation",
                )?;
            },
            ManifestScanEvent::End(ManifestScanElement::EncryptionData) => {
                match std::mem::take(&mut self.entry) {
                    EntryState::Idle => {
                        return Err(Error::InvalidFormat(
                            "Encryption data has no file entry".to_string(),
                        ));
                    },
                    EntryState::Entry { .. } | EntryState::Encrypted { .. } => {
                        return Err(Error::InvalidFormat(
                            "Unexpected encryption-data end".to_string(),
                        ));
                    },
                    EntryState::Encrypting {
                        path,
                        size,
                        partial,
                    } => {
                        let descriptor = finish_encryption(partial)?;
                        if size.is_none() {
                            return Err(Error::InvalidFormat(format!(
                                "Encrypted manifest entry '{path}' has no plaintext size"
                            )));
                        }
                        self.entry = EntryState::Encrypted {
                            path,
                            size,
                            descriptor,
                        };
                    },
                }
            },
            ManifestScanEvent::End(ManifestScanElement::FileEntry) => {
                match std::mem::take(&mut self.entry) {
                    EntryState::Encrypting { .. } => {
                        return Err(Error::InvalidFormat(
                            "Unterminated manifest encryption data".to_string(),
                        ));
                    },
                    EntryState::Encrypted {
                        path, descriptor, ..
                    } => {
                        self.encrypted_entries.try_reserve(1).map_err(|source| {
                            Error::Allocation {
                                resource: "ODF typed encrypted manifest entries",
                                source,
                            }
                        })?;
                        self.encrypted_entries.insert(path, descriptor);
                    },
                    EntryState::Idle | EntryState::Entry { .. } => {},
                }
            },
            ManifestScanEvent::Eof => {
                if !matches!(self.entry, EntryState::Idle) {
                    return Err(Error::InvalidFormat(
                        "Incomplete manifest file entry".to_string(),
                    ));
                }
            },
            ManifestScanEvent::Start(ManifestScanElement::Other)
            | ManifestScanEvent::Empty(ManifestScanElement::Other)
            | ManifestScanEvent::End(ManifestScanElement::Other)
            | ManifestScanEvent::End(ManifestScanElement::Algorithm)
            | ManifestScanEvent::End(ManifestScanElement::StartKeyGeneration)
            | ManifestScanEvent::End(ManifestScanElement::KeyDerivation)
            | ManifestScanEvent::Other => {},
        }
        Ok(())
    }
}

impl Manifest {
    /// Parse a `META-INF/manifest.xml` document.
    ///
    /// # Errors
    ///
    /// Returns an error when the XML is malformed or its ODF manifest and
    /// encryption descriptors are invalid.
    pub fn parse(xml: &str, limits: XmlStreamLimits) -> Result<Self> {
        Self::parse_with_observer(xml, limits, TypedManifestObserver::default())
    }

    // Standalone manifest inspection can still decode encryption descriptors.
    pub(super) fn for_package(xml: &str, has_password: bool) -> Result<Self> {
        let observer = TypedManifestObserver {
            #[cfg(not(feature = "encryption"))]
            opening_package: true,
            ..TypedManifestObserver::default()
        };
        let manifest =
            Self::parse_with_observer(xml, XmlStreamLimits::owner_default_value(), observer)?;
        // A single encrypted package contains the inner document, including content.xml.
        if manifest
            .get_entry(crate::error::ENCRYPTED_PACKAGE)
            .is_some_and(|e| e.encryption.is_some())
            && !manifest.has_path(crate::constants::ODF_CONTENT)
        {
            return Err(Error::Refused(if has_password {
                crate::error::UNSUPPORTED_ENCRYPTED_PACKAGE
            } else {
                crate::error::password_required(crate::error::ENCRYPTED_PACKAGE)
            }));
        }
        Ok(manifest)
    }

    fn parse_with_observer(
        xml: &str,
        limits: XmlStreamLimits,
        mut observer: TypedManifestObserver,
    ) -> Result<Self> {
        let (
            common_package::Manifest {
                mimetype,
                entries: neutral_entries,
            },
            observer_error,
        ) = common_package::parse_manifest_with_observer(xml, &mut observer, limits)?;
        if let Some(error) = observer_error {
            return Err(error);
        }
        let mut entries: HashMap<String, ManifestEntry> = HashMap::new();
        entries
            .try_reserve(neutral_entries.len())
            .map_err(|source| Error::Allocation {
                resource: "ODF typed manifest entries",
                source,
            })?;
        for (path, entry) in neutral_entries {
            let encryption = observer.encrypted_entries.remove(&path);
            entries.insert(
                path,
                ManifestEntry {
                    media_type: entry.media_type,
                    size: entry.size,
                    encryption,
                },
            );
        }
        Ok(Self { mimetype, entries })
    }

    #[must_use]
    pub fn get_media_type(&self, path: &str) -> Option<&str> {
        self.entries
            .get(path)
            .map(|entry| entry.media_type.as_str())
    }

    #[must_use]
    pub fn has_path(&self, path: &str) -> bool {
        self.entries.contains_key(path)
    }

    pub fn paths(&self) -> impl Iterator<Item = &str> {
        self.entries.keys().map(String::as_str)
    }

    #[must_use]
    pub fn get_entry(&self, path: &str) -> Option<&ManifestEntry> {
        self.entries.get(path)
    }

    #[must_use]
    pub fn has_encrypted_entries(&self) -> bool {
        self.entries
            .values()
            .any(|entry| entry.encryption.is_some())
    }
}

fn required_attributes(
    attributes: Option<common_package::ManifestScanAttributes>,
) -> Result<common_package::ManifestScanAttributes> {
    attributes
        .ok_or_else(|| Error::InvalidFormat("Manifest scan did not provide attributes".to_string()))
}

fn take_manifest_attributes(
    attributes: common_package::ManifestScanAttributes,
) -> Result<HashMap<Vec<u8>, String>> {
    match attributes {
        common_package::ManifestScanAttributes::Manifest(attributes) => attributes,
        common_package::ManifestScanAttributes::ManifestAndLoext(_) => Err(Error::InvalidFormat(
            "Manifest scan attributes have an unexpected shape".to_string(),
        )),
    }
}

fn take_manifest_and_loext_attributes(
    attributes: common_package::ManifestScanAttributes,
) -> Result<(HashMap<Vec<u8>, String>, HashMap<Vec<u8>, String>)> {
    match attributes {
        common_package::ManifestScanAttributes::Manifest(_) => Err(Error::InvalidFormat(
            "Manifest scan attributes have an unexpected shape".to_string(),
        )),
        common_package::ManifestScanAttributes::ManifestAndLoext(attributes) => attributes,
    }
}

fn required<'a>(attributes: &'a HashMap<Vec<u8>, String>, name: &[u8]) -> Result<&'a str> {
    attributes.get(name).map(String::as_str).ok_or_else(|| {
        Error::InvalidFormat(format!(
            "Missing manifest attribute '{}'",
            String::from_utf8_lossy(name)
        ))
    })
}

fn decode_base64(value: &str, field: &str) -> Result<Vec<u8>> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(base64::decoded_len_estimate(value.len()))
        .map_err(|source| Error::Allocation {
            resource: "ODF manifest Base64 value",
            source,
        })?;
    BASE64_STANDARD
        .decode_vec(value, &mut output)
        .map_err(|error| {
            Error::InvalidFormat(format!("Invalid Base64 in manifest {field}: {error}"))
        })?;
    Ok(output)
}

fn parse_checksum(attributes: &HashMap<Vec<u8>, String>) -> Result<ManifestChecksum> {
    let algorithm = match required(attributes, b"checksum-type")? {
        "SHA1/1K" | "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0#sha1-1k" => {
            ManifestChecksumAlgorithm::Sha1First1024
        },
        "SHA256/1K" | "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0#sha256-1k" => {
            ManifestChecksumAlgorithm::Sha256First1024
        },
        value => {
            return Err(Error::InvalidFormat(format!(
                "Unsupported ODF checksum algorithm '{value}'"
            )));
        },
    };
    let value = decode_base64(required(attributes, b"checksum")?, "checksum")?;
    let expected = match algorithm {
        ManifestChecksumAlgorithm::Sha1First1024 => 20,
        ManifestChecksumAlgorithm::Sha256First1024 => 32,
    };
    if value.len() != expected {
        return Err(Error::InvalidFormat(format!(
            "ODF checksum has length {}, expected {expected}",
            value.len()
        )));
    }
    Ok(ManifestChecksum { algorithm, value })
}

fn parse_encryption_checksum(
    attributes: common_package::ManifestScanAttributes,
) -> Result<Option<ManifestChecksum>> {
    let attributes = take_manifest_attributes(attributes)?;
    let has_type = attributes.contains_key(b"checksum-type".as_slice());
    let has_value = attributes.contains_key(b"checksum".as_slice());
    if has_type != has_value {
        return Err(Error::InvalidFormat(
            "ODF encryption metadata must contain both checksum attributes or neither".to_string(),
        ));
    }
    if !has_type {
        return Ok(None);
    }
    parse_checksum(&attributes).map(Some).map_err(|error| {
        Error::InvalidFormat(format!(
            "ODF package has encrypted entries with invalid metadata: {error}"
        ))
    })
}

fn parse_algorithm(
    attributes: common_package::ManifestScanAttributes,
) -> Result<ManifestEncryptionAlgorithm> {
    let attributes = take_manifest_attributes(attributes)?;
    let name = required(&attributes, b"algorithm-name")?;
    let iv = decode_base64(
        required(&attributes, b"initialisation-vector")?,
        "initialisation-vector",
    )?;
    match name {
        "http://www.w3.org/2001/04/xmlenc#aes128-cbc" => {
            Ok(ManifestEncryptionAlgorithm::Aes128Cbc {
                iv: fixed_iv(iv, 16, "AES-CBC")?,
            })
        },
        "http://www.w3.org/2001/04/xmlenc#aes192-cbc" => {
            Ok(ManifestEncryptionAlgorithm::Aes192Cbc {
                iv: fixed_iv(iv, 16, "AES-CBC")?,
            })
        },
        "http://www.w3.org/2001/04/xmlenc#aes256-cbc" => {
            Ok(ManifestEncryptionAlgorithm::Aes256Cbc {
                iv: fixed_iv(iv, 16, "AES-CBC")?,
            })
        },
        "http://www.w3.org/2009/xmlenc11#aes128-gcm" => {
            Ok(ManifestEncryptionAlgorithm::Aes128Gcm {
                iv: fixed_iv(iv, 12, "AES-GCM")?,
            })
        },
        "http://www.w3.org/2009/xmlenc11#aes192-gcm" => {
            Ok(ManifestEncryptionAlgorithm::Aes192Gcm {
                iv: fixed_iv(iv, 12, "AES-GCM")?,
            })
        },
        "http://www.w3.org/2009/xmlenc11#aes256-gcm" => {
            Ok(ManifestEncryptionAlgorithm::Aes256Gcm {
                iv: fixed_iv(iv, 12, "AES-GCM")?,
            })
        },
        "Blowfish CFB" | "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0#blowfish" => {
            Ok(ManifestEncryptionAlgorithm::BlowfishCfb8 {
                iv: fixed_iv(iv, 8, "Blowfish CFB")?,
            })
        },
        _ => Err(Error::InvalidFormat(format!(
            "Unsupported ODF encryption algorithm '{name}'"
        ))),
    }
}

fn fixed_iv<const N: usize>(
    decoded_iv: Vec<u8>,
    expected: usize,
    algorithm: &str,
) -> Result<[u8; N]> {
    decoded_iv.try_into().map_err(|invalid_iv: Vec<u8>| {
        Error::InvalidFormat(format!(
            "{algorithm} IV has length {}, expected {expected}",
            invalid_iv.len()
        ))
    })
}

fn parse_start_key(
    attributes: common_package::ManifestScanAttributes,
) -> Result<ManifestStartKeyGeneration> {
    let attributes = take_manifest_attributes(attributes)?;
    let (algorithm, expected_size) = match required(&attributes, b"start-key-generation-name")? {
        "SHA1" | "http://www.w3.org/2000/09/xmldsig#sha1" => (ManifestStartKeyGeneration::Sha1, 20),
        "http://www.w3.org/2001/04/xmlenc#sha256" | "http://www.w3.org/2000/09/xmldsig#sha256" => {
            (ManifestStartKeyGeneration::Sha256, 32)
        },
        value => {
            return Err(Error::InvalidFormat(format!(
                "Unsupported ODF start-key algorithm '{value}'"
            )));
        },
    };
    let key_size = required(&attributes, b"key-size")?
        .parse::<usize>()
        .map_err(|error| Error::InvalidFormat(format!("Invalid start-key size: {error}")))?;
    if key_size != expected_size {
        return Err(Error::InvalidFormat(format!(
            "Start-key size {key_size} does not match its digest"
        )));
    }
    Ok(algorithm)
}

fn parse_key_derivation(
    attributes: common_package::ManifestScanAttributes,
) -> Result<ManifestKeyDerivation> {
    let (attributes, loext_attributes) = take_manifest_and_loext_attributes(attributes)?;
    let name = required(&attributes, b"key-derivation-name")?;
    let salt = decode_base64(required(&attributes, b"salt")?, "salt")?;
    match name {
        "PBKDF2" | "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0#pbkdf2" => {
            if salt.is_empty() || salt.len() > MAX_SALT_BYTES {
                return Err(Error::InvalidFormat(format!(
                    "ODF PBKDF2 salt length {} is outside supported limits",
                    salt.len()
                )));
            }
            let iterations = parse_nonzero_u32(
                required(&attributes, b"iteration-count")?,
                "PBKDF2 iteration count",
            )?;
            if iterations.get() > MAX_PBKDF2_ITERATIONS {
                return Err(Error::InvalidFormat(format!(
                    "PBKDF2 iteration count {} exceeds the supported limit",
                    iterations.get()
                )));
            }
            let key_size = parse_optional_key_size(&attributes)?.unwrap_or(16);
            if !(4..=56).contains(&key_size) {
                return Err(Error::InvalidFormat(format!(
                    "Unsupported PBKDF2 derived key size {key_size}"
                )));
            }
            Ok(ManifestKeyDerivation::Pbkdf2 {
                salt,
                iterations,
                key_size,
            })
        },
        "urn:oasis:names:tc:opendocument:xmlns:manifest:1.5#argon2id" => {
            if has_argon2_parameters(&loext_attributes) {
                return Err(Error::InvalidFormat(
                    "Standard Argon2id metadata mixes LibreOffice extension attributes".to_string(),
                ));
            }
            parse_argon2id(&attributes, salt)
        },
        "urn:org:documentfoundation:names:experimental:office:manifest:argon2id" => {
            if has_argon2_parameters(&attributes) {
                return Err(Error::InvalidFormat(
                    "Experimental Argon2id metadata mixes standard manifest attributes".to_string(),
                ));
            }
            let mut parameters = loext_attributes;
            if let Some(key_size) = attributes.get(b"key-size".as_slice()) {
                parameters
                    .try_reserve(1)
                    .map_err(|source| Error::Allocation {
                        resource: "ODF Argon2id parameters",
                        source,
                    })?;
                parameters.insert(
                    try_copy_bytes(b"key-size", "ODF Argon2id parameter name")?,
                    try_copy_string(key_size, "ODF Argon2id key size")?,
                );
            }
            parse_argon2id(&parameters, salt)
        },
        _ => Err(Error::InvalidFormat(format!(
            "Unsupported ODF key derivation '{name}'"
        ))),
    }
}

fn parse_optional_key_size(attributes: &HashMap<Vec<u8>, String>) -> Result<Option<u16>> {
    attributes
        .get(b"key-size".as_slice())
        .map(|value| {
            value
                .parse::<u16>()
                .map_err(|error| Error::InvalidFormat(format!("Invalid derived key size: {error}")))
        })
        .transpose()
}

fn parse_nonzero_u32(value: &str, field: &str) -> Result<NonZeroU32> {
    let parsed = value
        .parse::<u32>()
        .map_err(|error| Error::InvalidFormat(format!("Invalid {field}: {error}")))?;
    NonZeroU32::new(parsed).ok_or_else(|| Error::InvalidFormat(format!("Invalid {field}: zero")))
}

fn has_argon2_parameters(attributes: &HashMap<Vec<u8>, String>) -> bool {
    [
        b"argon2-iterations".as_slice(),
        b"argon2-memory".as_slice(),
        b"argon2-lanes".as_slice(),
    ]
    .iter()
    .any(|name| attributes.contains_key(*name))
}

fn parse_argon2id(
    parameters: &HashMap<Vec<u8>, String>,
    salt: Vec<u8>,
) -> Result<ManifestKeyDerivation> {
    if !(8..=64).contains(&salt.len()) {
        return Err(Error::InvalidFormat(format!(
            "ODF Argon2id salt length {} is outside supported limits",
            salt.len()
        )));
    }
    let iterations = parse_nonzero_u32(
        required(parameters, b"argon2-iterations")?,
        "Argon2id iteration count",
    )?;
    let memory_kib = parse_nonzero_u32(
        required(parameters, b"argon2-memory")?,
        "Argon2id memory cost",
    )?;
    let lanes = parse_nonzero_u32(
        required(parameters, b"argon2-lanes")?,
        "Argon2id lane count",
    )?;
    if iterations.get() > MAX_ARGON2_ITERATIONS
        || memory_kib.get() > MAX_ARGON2_MEMORY_KIB
        || lanes.get() > MAX_ARGON2_LANES
        || memory_kib.get() < 8 * lanes.get()
        || u64::from(memory_kib.get()) * u64::from(iterations.get()) > MAX_ARGON2_WORK_KIB_PASSES
    {
        return Err(Error::InvalidFormat(
            "ODF Argon2id parameters exceed supported resource limits".to_string(),
        ));
    }
    let key_size = parse_optional_key_size(parameters)?;
    if key_size.is_some_and(|size| !matches!(size, 16 | 24 | 32)) {
        return Err(Error::InvalidFormat(
            "ODF Argon2id derived key size must be 16, 24, or 32 bytes".to_string(),
        ));
    }
    Ok(ManifestKeyDerivation::Argon2id {
        salt,
        iterations,
        memory_kib,
        lanes,
        key_size,
    })
}

fn set_once<T>(slot: &mut Option<T>, value: T, name: &str) -> Result<()> {
    if slot.replace(value).is_some() {
        return Err(Error::InvalidFormat(format!(
            "Duplicate manifest {name} element"
        )));
    }
    Ok(())
}

fn finish_encryption(partial: PartialEncryption) -> Result<ManifestEncryption> {
    let algorithm = partial
        .algorithm
        .ok_or_else(|| Error::InvalidFormat("Missing encryption algorithm".to_string()))?;
    let key_derivation = partial
        .key_derivation
        .ok_or_else(|| Error::InvalidFormat("Missing key derivation".to_string()))?;
    let derived_key_size = match &key_derivation {
        ManifestKeyDerivation::Pbkdf2 { key_size, .. } => *key_size,
        ManifestKeyDerivation::Argon2id { key_size, .. } => {
            (*key_size).or(algorithm.fixed_key_size()).ok_or_else(|| {
                Error::InvalidFormat(
                    "Argon2id key size cannot be inferred for this cipher".to_string(),
                )
            })?
        },
    };
    if !algorithm.accepts_key_size(derived_key_size) {
        return Err(Error::InvalidFormat(format!(
            "Encryption algorithm requires a derived key size of {} bytes, found {derived_key_size}",
            algorithm.key_size_description()
        )));
    }
    let checksum = partial.checksum;
    if checksum.is_none() && !algorithm.is_aead() {
        return Err(Error::InvalidFormat(
            "CBC and Blowfish encryption require checksum metadata".to_string(),
        ));
    }
    Ok(ManifestEncryption {
        checksum,
        algorithm,
        start_key: partial
            .start_key
            .ok_or_else(|| Error::InvalidFormat("Missing start-key generation".to_string()))?,
        key_derivation,
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::fmt::Write as _;

    fn manifest_with_entry_count(count: usize) -> String {
        let mut xml = String::with_capacity(
            count.saturating_mul(48)
                + b"<m:manifest xmlns:m=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\"></m:manifest>"
                    .len(),
        );
        xml.push_str(
            r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">"#,
        );
        for index in 0..count {
            write!(&mut xml, r#"<m:file-entry m:full-path="p{index}"/>"#).unwrap();
        }
        xml.push_str("</m:manifest>");
        xml
    }

    #[test]
    fn parses_typed_encryption_with_an_arbitrary_prefix() {
        let xml = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
          <m:file-entry m:full-path="/" m:media-type="application/vnd.oasis.opendocument.text"/>
          <m:file-entry m:full-path="content.xml" m:media-type="text/xml" m:size="12">
            <m:encryption-data m:checksum-type="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0#sha256-1k" m:checksum="AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA=">
              <m:algorithm m:algorithm-name="http://www.w3.org/2001/04/xmlenc#aes256-cbc" m:initialisation-vector="AAAAAAAAAAAAAAAAAAAAAA=="/>
              <m:start-key-generation m:start-key-generation-name="http://www.w3.org/2000/09/xmldsig#sha256" m:key-size="32"/>
              <m:key-derivation m:key-derivation-name="PBKDF2" m:salt="AQIDBA==" m:iteration-count="100000" m:key-size="32"/>
            </m:encryption-data>
          </m:file-entry>
        </m:manifest>"#;
        let manifest = Manifest::parse(xml, XmlStreamLimits::default()).unwrap();
        let encryption = manifest.entries["content.xml"].encryption.as_ref().unwrap();
        assert_eq!(encryption.start_key, ManifestStartKeyGeneration::Sha256);
        assert!(encryption.checksum.is_some());
        assert!(matches!(
            encryption.algorithm,
            ManifestEncryptionAlgorithm::Aes256Cbc { iv } if iv == [0; 16]
        ));
    }

    #[test]
    fn rejects_incomplete_and_excessive_encryption_metadata() {
        let incomplete = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="content.xml" m:size="1"><m:encryption-data m:checksum-type="SHA1/1K" m:checksum="AAAAAAAAAAAAAAAAAAAAAAAAAAA="/></m:file-entry></m:manifest>"#;
        assert!(Manifest::parse(incomplete, XmlStreamLimits::default()).is_err());

        let excessive = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="content.xml" m:size="1"><m:encryption-data m:checksum-type="SHA1/1K" m:checksum="AAAAAAAAAAAAAAAAAAAAAAAAAAA="><m:algorithm m:algorithm-name="http://www.w3.org/2001/04/xmlenc#aes256-cbc" m:initialisation-vector="AAAAAAAAAAAAAAAAAAAAAA=="/><m:start-key-generation m:start-key-generation-name="SHA1" m:key-size="20"/><m:key-derivation m:key-derivation-name="PBKDF2" m:salt="AQ==" m:iteration-count="10000001" m:key-size="32"/></m:encryption-data></m:file-entry></m:manifest>"#;
        assert!(Manifest::parse(excessive, XmlStreamLimits::default()).is_err());
    }

    #[test]
    fn rejects_cipher_and_derived_key_size_mismatch() {
        let xml = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="content.xml" m:size="1"><m:encryption-data m:checksum-type="SHA1/1K" m:checksum="AAAAAAAAAAAAAAAAAAAAAAAAAAA="><m:algorithm m:algorithm-name="http://www.w3.org/2001/04/xmlenc#aes128-cbc" m:initialisation-vector="AAAAAAAAAAAAAAAAAAAAAA=="/><m:start-key-generation m:start-key-generation-name="SHA1" m:key-size="20"/><m:key-derivation m:key-derivation-name="PBKDF2" m:salt="AQ==" m:iteration-count="1000" m:key-size="32"/></m:encryption-data></m:file-entry></m:manifest>"#;
        assert!(Manifest::parse(xml, XmlStreamLimits::default()).is_err());
    }

    #[test]
    fn accepts_checksumless_gcm_but_not_checksumless_cbc() {
        let gcm = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="content.xml" m:size="1"><m:encryption-data><m:algorithm m:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" m:initialisation-vector="AAAAAAAAAAAAAAAA"/><m:start-key-generation m:start-key-generation-name="SHA1" m:key-size="20"/><m:key-derivation m:key-derivation-name="PBKDF2" m:salt="AQ==" m:iteration-count="1000" m:key-size="32"/></m:encryption-data></m:file-entry></m:manifest>"#;
        let parsed = Manifest::parse(gcm, XmlStreamLimits::default()).unwrap();
        assert!(
            parsed.entries["content.xml"]
                .encryption
                .as_ref()
                .unwrap()
                .checksum
                .is_none()
        );

        let cbc = gcm
            .replace(
                "http://www.w3.org/2009/xmlenc11#aes256-gcm",
                "http://www.w3.org/2001/04/xmlenc#aes256-cbc",
            )
            .replace("AAAAAAAAAAAAAAAA", "AAAAAAAAAAAAAAAAAAAAAA==");
        assert!(Manifest::parse(&cbc, XmlStreamLimits::default()).is_err());
    }

    #[test]
    fn validates_standard_argon2id_parameters_and_resource_limits() {
        let xml = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"><m:file-entry m:full-path="content.xml" m:size="1"><m:encryption-data><m:algorithm m:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" m:initialisation-vector="AAAAAAAAAAAAAAAA"/><m:start-key-generation m:start-key-generation-name="http://www.w3.org/2001/04/xmlenc#sha256" m:key-size="32"/><m:key-derivation m:key-derivation-name="urn:oasis:names:tc:opendocument:xmlns:manifest:1.5#argon2id" m:salt="AAAAAAAAAAAAAAAAAAAAAA==" m:argon2-iterations="1" m:argon2-memory="1024" m:argon2-lanes="1"/></m:encryption-data></m:file-entry></m:manifest>"#;
        let parsed = Manifest::parse(xml, XmlStreamLimits::default()).unwrap();
        assert!(matches!(
            parsed.entries["content.xml"]
                .encryption
                .as_ref()
                .unwrap()
                .key_derivation,
            ManifestKeyDerivation::Argon2id {
                iterations,
                memory_kib,
                lanes,
                key_size: None,
                ..
            } if iterations.get() == 1 && memory_kib.get() == 1024 && lanes.get() == 1
        ));

        let excessive = xml.replace("m:argon2-memory=\"1024\"", "m:argon2-memory=\"262145\"");
        assert!(Manifest::parse(&excessive, XmlStreamLimits::default()).is_err());
        let incomplete = xml.replace(" m:argon2-lanes=\"1\"", "");
        assert!(Manifest::parse(&incomplete, XmlStreamLimits::default()).is_err());
        let mixed = xml.replace(
            "m:argon2-lanes=\"1\"",
            "m:argon2-lanes=\"1\" loext:argon2-lanes=\"1\"",
        );
        assert!(Manifest::parse(&mixed, XmlStreamLimits::default()).is_err());
    }

    #[test]
    fn fused_scan_matches_neutral_index_and_typed_projection() {
        let xml = r#"<p:manifest xmlns:p="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
          <p:file-entry p:full-path="/" p:media-type="application/vnd.oasis.opendocument.text"/>
          <p:file-entry p:full-path="content.xml" p:media-type="text/xml" p:size="12">
            <p:encryption-data p:checksum-type="SHA256/1K" p:checksum="AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA=">
              <p:algorithm p:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" p:initialisation-vector="AAAAAAAAAAAAAAAA"/>
              <p:start-key-generation p:start-key-generation-name="SHA1" p:key-size="20"/>
              <p:key-derivation p:key-derivation-name="PBKDF2" p:salt="AQIDBA==" p:iteration-count="1000" p:key-size="32"/>
            </p:encryption-data>
          </p:file-entry>
        </p:manifest>"#;
        let neutral = crate::package::parse_manifest(xml, XmlStreamLimits::default()).unwrap();
        let typed = Manifest::parse(xml, XmlStreamLimits::default()).unwrap();

        assert_eq!(typed.mimetype, neutral.mimetype);
        for (path, neutral_entry) in &neutral.entries {
            let typed_entry = typed.entries.get(path).unwrap();
            assert_eq!(typed_entry.media_type, neutral_entry.media_type);
            assert_eq!(typed_entry.size, neutral_entry.size);
        }
        assert!(typed.entries["content.xml"].encryption.is_some());
    }

    #[test]
    fn enforces_the_shared_manifest_entry_ceiling() {
        assert_eq!(
            crate::validation::DEFAULT_ODF_VALIDATION_LIMITS.max_manifest_entries(),
            crate::package::MAX_MANIFEST_ENTRIES
        );

        let within_limit = manifest_with_entry_count(crate::package::MAX_MANIFEST_ENTRIES);
        let parsed = Manifest::parse(&within_limit, XmlStreamLimits::default()).unwrap();
        assert_eq!(parsed.entries.len(), crate::package::MAX_MANIFEST_ENTRIES);

        let over_limit = manifest_with_entry_count(crate::package::MAX_MANIFEST_ENTRIES + 1);
        assert_eq!(
            Manifest::parse(&over_limit, XmlStreamLimits::default())
                .unwrap_err()
                .to_string(),
            "Invalid format: manifest file entries exceed the configured ODF ceiling"
        );
    }

    #[test]
    fn accepts_default_namespace_and_nested_manifest_prefix_scopes() {
        let xml = r#"<manifest xmlns="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
          <file-entry m:full-path="content.xml" m:media-type="text/xml" m:size="1">
            <encryption-data xmlns:a="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
              <a:algorithm m:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" m:initialisation-vector="AAAAAAAAAAAAAAAA"/>
              <start-key-generation m:start-key-generation-name="SHA1" m:key-size="20"/>
              <key-derivation m:key-derivation-name="PBKDF2" m:salt="AQ==" m:iteration-count="1000" m:key-size="32"/>
            </encryption-data>
          </file-entry>
        </manifest>"#;
        let manifest = Manifest::parse(xml, XmlStreamLimits::default()).unwrap();
        assert!(manifest.entries["content.xml"].encryption.is_some());
    }

    #[test]
    fn preserves_exact_encryption_error_precedence_and_messages() {
        let misplaced = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:algorithm m:algorithm-name="vendor" m:initialisation-vector="not-base64"/></m:manifest>"#;
        assert_eq!(
            Manifest::parse(misplaced, XmlStreamLimits::default())
                .unwrap_err()
                .to_string(),
            "Invalid format: Encryption child appears outside encryption-data"
        );

        let missing = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="content.xml" m:size="1"><m:encryption-data><m:algorithm m:initialisation-vector="AAAAAAAAAAAAAAAAAAAAAA=="/></m:encryption-data></m:file-entry></m:manifest>"#;
        assert_eq!(
            Manifest::parse(missing, XmlStreamLimits::default())
                .unwrap_err()
                .to_string(),
            "Invalid format: Missing manifest attribute 'algorithm-name'"
        );

        let empty = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="content.xml" m:size="1"><m:encryption-data/></m:file-entry></m:manifest>"#;
        assert_eq!(
            Manifest::parse(empty, XmlStreamLimits::default())
                .unwrap_err()
                .to_string(),
            "Invalid format: ODF package has encrypted entries with incomplete encryption metadata"
        );

        let duplicate_algorithm = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="content.xml" m:size="1"><m:encryption-data><m:algorithm m:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" m:initialisation-vector="AAAAAAAAAAAAAAAA"/><m:algorithm m:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" m:initialisation-vector="AAAAAAAAAAAAAAAA"/></m:encryption-data></m:file-entry></m:manifest>"#;
        assert_eq!(
            Manifest::parse(duplicate_algorithm, XmlStreamLimits::default())
                .unwrap_err()
                .to_string(),
            "Invalid format: Duplicate manifest algorithm element"
        );
    }

    #[test]
    fn rejects_encrypted_entries_without_plaintext_size() {
        let xml = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="content.xml"><m:encryption-data><m:algorithm m:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" m:initialisation-vector="AAAAAAAAAAAAAAAA"/><m:start-key-generation m:start-key-generation-name="SHA1" m:key-size="20"/><m:key-derivation m:key-derivation-name="PBKDF2" m:salt="AQ==" m:iteration-count="1000" m:key-size="32"/></m:encryption-data></m:file-entry></m:manifest>"#;
        assert_eq!(
            Manifest::parse(xml, XmlStreamLimits::default())
                .unwrap_err()
                .to_string(),
            "Invalid format: Encrypted manifest entry 'content.xml' has no plaintext size"
        );
    }

    /// The first error (or `ok`) of each structural event delivered to an
    /// observer that is outside every file entry, inside a file entry, or
    /// inside that entry's open `manifest:encryption-data` element.
    #[test]
    fn structural_events_report_the_same_error_from_each_position() {
        use crate::package::{ManifestScanAttributes, ManifestScanElement, ManifestScanEvent};

        #[derive(Clone, Copy, Debug)]
        enum Position {
            Outside,
            InEntry,
            InEncryptionData,
        }

        fn deliver(
            observer: &mut TypedManifestObserver,
            event: ManifestScanEvent,
            path: Option<&str>,
        ) -> String {
            let attributes = match event {
                ManifestScanEvent::Start(
                    ManifestScanElement::EncryptionData | ManifestScanElement::Algorithm,
                )
                | ManifestScanEvent::Empty(
                    ManifestScanElement::EncryptionData | ManifestScanElement::Algorithm,
                ) => Some(ManifestScanAttributes::Manifest(Ok(HashMap::new()))),
                _ => None,
            };
            match common_package::ManifestScanObserver::event(
                observer,
                event,
                attributes,
                path,
                path.map(|_| 1),
            ) {
                Ok(()) => "ok".to_string(),
                Err(error) => error.to_string(),
            }
        }

        fn observer_at(position: Position) -> TypedManifestObserver {
            let mut observer = TypedManifestObserver::default();
            if matches!(position, Position::InEntry | Position::InEncryptionData) {
                assert_eq!(
                    deliver(
                        &mut observer,
                        ManifestScanEvent::Start(ManifestScanElement::FileEntry),
                        Some("content.xml"),
                    ),
                    "ok"
                );
            }
            if matches!(position, Position::InEncryptionData) {
                assert_eq!(
                    deliver(
                        &mut observer,
                        ManifestScanEvent::Start(ManifestScanElement::EncryptionData),
                        None,
                    ),
                    "ok"
                );
            }
            observer
        }

        const NESTED: &str = "Invalid format: Nested manifest file entries are invalid";
        const MISPLACED: &str = "Invalid format: Misplaced or duplicate manifest encryption data";
        const OUTSIDE: &str = "Invalid format: Encryption child appears outside encryption-data";
        const INCOMPLETE: &str = "Invalid format: Incomplete manifest file entry";
        let start_entry = ManifestScanEvent::Start(ManifestScanElement::FileEntry);
        let start_data = ManifestScanEvent::Start(ManifestScanElement::EncryptionData);
        let empty_data = ManifestScanEvent::Empty(ManifestScanElement::EncryptionData);
        let algorithm = ManifestScanEvent::Empty(ManifestScanElement::Algorithm);
        let end_data = ManifestScanEvent::End(ManifestScanElement::EncryptionData);
        let end_entry = ManifestScanEvent::End(ManifestScanElement::FileEntry);
        let cases = [
            (Position::Outside, start_entry, Some("a.xml"), "ok"),
            (
                Position::Outside,
                start_entry,
                None,
                "Invalid format: Manifest file entry has no full path",
            ),
            (Position::Outside, start_data, None, MISPLACED),
            (Position::Outside, empty_data, None, MISPLACED),
            (Position::Outside, algorithm, None, OUTSIDE),
            (
                Position::Outside,
                end_data,
                None,
                "Invalid format: Encryption data has no file entry",
            ),
            (Position::Outside, end_entry, None, "ok"),
            (Position::Outside, ManifestScanEvent::Eof, None, "ok"),
            (Position::InEntry, start_entry, Some("a.xml"), NESTED),
            (Position::InEntry, start_data, None, "ok"),
            (
                Position::InEntry,
                empty_data,
                None,
                "Invalid format: ODF package has encrypted entries with incomplete encryption metadata",
            ),
            (Position::InEntry, algorithm, None, OUTSIDE),
            (
                Position::InEntry,
                end_data,
                None,
                "Invalid format: Unexpected encryption-data end",
            ),
            (Position::InEntry, end_entry, None, "ok"),
            (Position::InEntry, ManifestScanEvent::Eof, None, INCOMPLETE),
            (
                Position::InEncryptionData,
                start_entry,
                Some("a.xml"),
                NESTED,
            ),
            (Position::InEncryptionData, start_data, None, MISPLACED),
            (Position::InEncryptionData, empty_data, None, MISPLACED),
            (
                Position::InEncryptionData,
                end_data,
                None,
                "Invalid format: Missing encryption algorithm",
            ),
            (
                Position::InEncryptionData,
                end_entry,
                None,
                "Invalid format: Unterminated manifest encryption data",
            ),
            (
                Position::InEncryptionData,
                ManifestScanEvent::Eof,
                None,
                INCOMPLETE,
            ),
        ];
        for (case, (position, event, path, expected)) in cases.into_iter().enumerate() {
            let mut observer = observer_at(position);
            assert_eq!(
                deliver(&mut observer, event, path),
                expected,
                "case {case} from {position:?}"
            );
            assert!(observer.encrypted_entries.is_empty());
        }

        // Leaving an entry returns the observer to the outside position.
        let mut observer = observer_at(Position::InEntry);
        assert_eq!(deliver(&mut observer, end_entry, None), "ok");
        assert_eq!(deliver(&mut observer, start_entry, Some("b.xml")), "ok");
        assert_eq!(deliver(&mut observer, end_entry, None), "ok");
        assert_eq!(deliver(&mut observer, ManifestScanEvent::Eof, None), "ok");
    }

    #[test]
    fn preserves_unterminated_encryption_and_duplicate_data_behavior() {
        use crate::package::{ManifestScanAttributes, ManifestScanElement, ManifestScanEvent};

        let mut observer = TypedManifestObserver::default();
        common_package::ManifestScanObserver::event(
            &mut observer,
            ManifestScanEvent::Start(ManifestScanElement::FileEntry),
            None,
            Some("content.xml"),
            Some(1),
        )
        .unwrap();
        common_package::ManifestScanObserver::event(
            &mut observer,
            ManifestScanEvent::Start(ManifestScanElement::EncryptionData),
            Some(ManifestScanAttributes::Manifest(Ok(HashMap::new()))),
            None,
            None,
        )
        .unwrap();
        let error = common_package::ManifestScanObserver::event(
            &mut observer,
            ManifestScanEvent::End(ManifestScanElement::FileEntry),
            None,
            None,
            None,
        )
        .unwrap_err()
        .to_string();
        assert_eq!(
            error,
            "Invalid format: Unterminated manifest encryption data"
        );

        let malformed = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="content.xml" m:size="1"><m:encryption-data><m:algorithm m:algorithm-name="vendor" m:initialisation-vector="AQ=="/></m:file-entry></m:manifest>"#;
        let error = Manifest::parse(malformed, XmlStreamLimits::default())
            .unwrap_err()
            .to_string();
        assert!(error.starts_with("Invalid format: Invalid manifest XML:"));

        let xml = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="content.xml" m:size="1"><m:encryption-data><m:algorithm m:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" m:initialisation-vector="AAAAAAAAAAAAAAAA"/><m:start-key-generation m:start-key-generation-name="SHA1" m:key-size="20"/><m:key-derivation m:key-derivation-name="PBKDF2" m:salt="AQ==" m:iteration-count="1000" m:key-size="32"/></m:encryption-data><m:encryption-data><m:algorithm m:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" m:initialisation-vector="AQEBAQEBAQEBAQEB"/><m:start-key-generation m:start-key-generation-name="SHA1" m:key-size="20"/><m:key-derivation m:key-derivation-name="PBKDF2" m:salt="AQ==" m:iteration-count="1000" m:key-size="32"/></m:encryption-data></m:file-entry></m:manifest>"#;
        let manifest = Manifest::parse(xml, XmlStreamLimits::default()).unwrap();
        assert!(matches!(
            manifest.entries["content.xml"].encryption.as_ref().unwrap().algorithm,
            ManifestEncryptionAlgorithm::Aes256Gcm { iv } if iv == [1; 12]
        ));
    }

    #[test]
    fn typed_manifest_truncation_and_mutation_never_panics() {
        let valid = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="/" m:media-type="application/vnd.oasis.opendocument.text"/><m:file-entry m:full-path="content.xml" m:media-type="text/xml"/></m:manifest>"#;
        for length in 0..=valid.len() {
            let truncated = &valid[..length];
            let outcome =
                std::panic::catch_unwind(|| Manifest::parse(truncated, XmlStreamLimits::default()));
            assert!(outcome.is_ok(), "truncation at byte {length} panicked");
        }
        for offset in (0..valid.len()).step_by(5) {
            let mut mutated = valid.as_bytes().to_vec();
            mutated[offset] = b'X';
            let mutated = String::from_utf8(mutated).unwrap();
            let outcome =
                std::panic::catch_unwind(|| Manifest::parse(&mutated, XmlStreamLimits::default()));
            assert!(outcome.is_ok(), "mutation at byte {offset} panicked");
        }
    }

    #[test]
    fn ignores_wrong_namespace_encryption_children() {
        let xml = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="content.xml" m:size="1"><m:encryption-data><x:algorithm xmlns:x="urn:example:not-an-odf-namespace" x:algorithm-name="vendor" x:initialisation-vector="AQ=="/></m:encryption-data></m:file-entry></m:manifest>"#;
        assert_eq!(
            Manifest::parse(xml, XmlStreamLimits::default())
                .unwrap_err()
                .to_string(),
            "Invalid format: Missing encryption algorithm"
        );
    }

    #[test]
    fn keeps_neutral_xml_errors_ahead_of_observer_errors() {
        let xml = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><m:file-entry m:full-path="content.xml" m:size="1"><m:encryption-data><m:algorithm m:algorithm-name="vendor" m:initialisation-vector="AQ=="/></m:encryption-data></m:file-entry><m:broken"#;
        let error = Manifest::parse(xml, XmlStreamLimits::default())
            .unwrap_err()
            .to_string();
        assert!(error.starts_with("Invalid format: Invalid manifest XML:"));
    }

    #[test]
    fn neutral_errors_keep_precedence_over_earlier_encryption_errors() {
        let duplicate_after_bad_encryption = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
          <m:file-entry m:full-path="content.xml" m:media-type="text/xml" m:size="1">
            <m:encryption-data>
              <m:algorithm m:algorithm-name="vendor-cipher" m:initialisation-vector="AQ=="/>
            </m:encryption-data>
          </m:file-entry>
          <m:file-entry m:full-path="content.xml" m:media-type="text/xml"/>
        </m:manifest>"#;
        let error = Manifest::parse(duplicate_after_bad_encryption, XmlStreamLimits::default())
            .unwrap_err()
            .to_string();
        assert_eq!(
            error,
            "Invalid format: Duplicate manifest file entry 'content.xml'"
        );

        let malformed_size_before_encryption = r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
          <m:file-entry m:full-path="content.xml" m:media-type="text/xml" m:size="not-a-number">
            <m:encryption-data><m:algorithm m:algorithm-name="vendor-cipher" m:initialisation-vector="AQ=="/></m:encryption-data>
          </m:file-entry>
        </m:manifest>"#;
        let error = Manifest::parse(malformed_size_before_encryption, XmlStreamLimits::default())
            .unwrap_err()
            .to_string();
        assert!(error.contains("Invalid manifest size for 'content.xml'"));
    }

    #[test]
    fn file_entry_rejects_aliased_duplicate_known_and_extension_attributes() {
        let namespace = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0";
        for name in ["media-type", "size", "vendor"] {
            let xml = format!(
                r#"<m:manifest xmlns:m="{namespace}" xmlns:a="{namespace}"><m:file-entry m:full-path="content.xml" m:{name}="1" a:{name}="2"/></m:manifest>"#
            );
            let error = Manifest::parse(&xml, XmlStreamLimits::default()).unwrap_err();
            assert_eq!(
                error.to_string(),
                "Invalid format: Duplicate manifest attribute"
            );
        }
    }

    #[test]
    fn duplicate_entries_with_alternate_prefix_are_rejected_once() {
        let xml = r#"<alt:manifest xmlns:alt="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
          <alt:file-entry alt:full-path="/" alt:media-type="application/vnd.oasis.opendocument.text"/>
          <alt:file-entry alt:full-path="content.xml" alt:media-type="text/xml"/>
          <alt:file-entry alt:full-path="content.xml" alt:media-type="text/xml"/>
        </alt:manifest>"#;
        let error = Manifest::parse(xml, XmlStreamLimits::default())
            .unwrap_err()
            .to_string();
        assert_eq!(
            error,
            "Invalid format: Duplicate manifest file entry 'content.xml'"
        );
    }
}
