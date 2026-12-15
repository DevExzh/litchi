//! Password-bearing Office managed packages around a BIFF12 OPC archive.

use super::{Package, PackageError, Result};
use crate::{OpenOptions, encryption};
use litchi_ooxml_common::package_encryption::{PackageEncryption, PolicyError};
use litchi_opc::{OpcPackage, PackageWriter};
use std::io::{Read, Write};
use std::path::Path;

#[derive(Debug, Clone, Copy, Default)]
pub(crate) struct State {
    pub(crate) provenance: PackageEncryption,
    pub(crate) limits: encryption::Limits,
}

impl From<encryption::Error> for PackageError {
    fn from(value: encryption::Error) -> Self {
        Self::Encryption(value)
    }
}

impl From<PolicyError> for PackageError {
    fn from(value: PolicyError) -> Self {
        Self::EncryptionPolicy(value)
    }
}

impl Package {
    /// Open an ordinary or password-encrypted XLSB workbook.
    pub fn open_with_password(path: impl AsRef<Path>, password: &str) -> Result<Self> {
        Self::open_with_password_and_options(path, password, OpenOptions::new())
    }

    /// Open an XLSB path under explicit outer encryption and inner OPC limits.
    pub fn open_with_password_and_options(
        path: impl AsRef<Path>,
        password: &str,
        options: OpenOptions,
    ) -> Result<Self> {
        options.check_owning()?;
        Self::from_reader_with_password_and_options(
            litchi_core::source::open_regular_file(path)?,
            password,
            options,
        )
    }

    /// Open ordinary or encrypted XLSB bytes with a password.
    pub fn from_bytes_with_password(bytes: &[u8], password: &str) -> Result<Self> {
        Self::from_reader_with_password(bytes, password)
    }

    /// Open XLSB bytes with a password and explicit ingress limits.
    pub fn from_bytes_with_password_and_options(
        bytes: &[u8],
        password: &str,
        options: OpenOptions,
    ) -> Result<Self> {
        Self::from_reader_with_password_and_options(bytes, password, options)
    }

    /// Read an ordinary or encrypted XLSB workbook from a sequential reader.
    pub fn from_reader_with_password(reader: impl Read, password: &str) -> Result<Self> {
        Self::from_reader_with_password_and_options(reader, password, OpenOptions::new())
    }

    /// Read an XLSB workbook with independent container and clear-package limits.
    pub fn from_reader_with_password_and_options(
        reader: impl Read,
        password: &str,
        options: OpenOptions,
    ) -> Result<Self> {
        options.check_owning()?;
        let opened = encryption::load(reader, password, &options.encryption.limits)?;
        Self::from_decrypted(opened, options)
    }

    /// Adopt the plaintext and encryption profile from one managed-package open.
    pub fn from_decrypted(opened: encryption::Opened, mut options: OpenOptions) -> Result<Self> {
        options.check_owning()?;
        options.encryption.provenance = opened
            .mode()
            .map_or_else(PackageEncryption::plain, PackageEncryption::encrypted);
        let package = OpcPackage::from_vec(opened.into_bytes(), options.source_limits)?;
        Self::from_opc_with_options(package, options)
    }

    /// The Office encryption profile retained from the input.
    #[must_use]
    pub fn encryption(&self) -> Option<encryption::Mode> {
        self.8.provenance.mode()
    }

    /// Explicitly serialize clear workbook bytes, including from an encrypted input.
    pub fn to_plain_bytes(&self) -> Result<Vec<u8>> {
        Ok(PackageWriter::to_bytes(self.opc_package())?)
    }

    /// Serialize the workbook using the selected Office encryption profile.
    pub fn to_encrypted(&self, password: &str, mode: encryption::Mode) -> Result<Vec<u8>> {
        Ok(encryption::encrypt(
            self.to_plain_bytes()?,
            password,
            mode,
            &self.8.limits,
        )?)
    }

    /// Encrypt the workbook using the input's retained profile and limits.
    pub fn to_reencrypted(&self, password: &str) -> Result<Vec<u8>> {
        self.to_encrypted(password, self.8.provenance.require_retained_mode()?)
    }

    /// Atomically publish an encrypted workbook using the selected profile.
    pub fn save_encrypted(
        &self,
        path: impl AsRef<Path>,
        password: &str,
        mode: encryption::Mode,
    ) -> Result<()> {
        let output = self.to_encrypted(password, mode)?;
        litchi_opc::atomic::replace_with(path.as_ref(), |sink| Ok(sink.write_all(&output)?))
    }

    /// Atomically publish an encrypted workbook using the input's retained profile.
    pub fn save_reencrypted(&self, path: impl AsRef<Path>, password: &str) -> Result<()> {
        self.save_encrypted(path, password, self.8.provenance.require_retained_mode()?)
    }
}
