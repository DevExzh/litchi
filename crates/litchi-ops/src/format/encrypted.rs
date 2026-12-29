//! Password-to-open protection belongs to the outer compound file. The inner
//! OPC package uses the same readers, editors and history as a plain input.

use std::borrow::Cow;
use std::io::Write;
use std::path::Path;
use std::sync::{Arc, OnceLock};

use litchi_crypto::ooxml::{self, Limits, Profile};
use litchi_opc::atomic;

use crate::{Code, Error, File, OpenOptions, Overwrite, Password, Result, SaveOptions};

struct Policy {
    profile: Profile,
    limits: Limits,
    password: Password,
    source: Vec<u8>,
    // The path belongs to the compound file. Giving the in-memory ZIP a
    // filesystem origin would let an editor spool it as a recovery copy.
    origin: Option<Arc<Path>>,
    #[cfg(any(feature = "docx", feature = "pptx"))]
    revision: Option<Arc<crate::options::one_shot::Revision>>,
}

/// Each immutable snapshot publishes stable ciphertext, so a reopened copy can
/// prove its identity to an inverse patch. A changed package gets a fresh slot.
#[derive(Clone)]
pub(crate) struct Protection {
    policy: Arc<Policy>,
    ciphertext: Option<Arc<OnceLock<Vec<u8>>>>,
}

impl Protection {
    pub(crate) fn open(
        bytes: Vec<u8>,
        password: Password,
        options: &OpenOptions,
        origin: Option<Arc<Path>>,
    ) -> Result<File> {
        let limits = options.ooxml_encryption_limits;
        let opened = ooxml::open_encrypted(&bytes, password.as_str(), &limits)?;
        let profile = opened.profile().ok_or(ooxml::Error::NotEncrypted)?;
        let inner = crate::open::bytes::ooxml(
            opened.into_bytes(),
            options,
            &options.detection_limits(),
            None,
        )?
        .map_err(|_| Error::unsupported_format(None))?;
        let original = options.retain_source && bytes.len() <= limits.max_output_bytes;
        let protection = Self {
            policy: Arc::new(Policy {
                profile,
                password,
                source: bytes,
                limits,
                #[cfg(any(feature = "docx", feature = "pptx"))]
                revision: options.one_shot.clone(),
                origin,
            }),
            ciphertext: (!original).then(Arc::default),
        };
        inner.protect(protection)
    }

    pub(crate) fn origin(&self) -> Option<&Path> {
        self.policy.origin.as_deref()
    }

    pub(crate) fn edited(&self) -> Self {
        Self {
            policy: self.policy.clone(),
            ciphertext: Some(Arc::default()),
        }
    }

    pub(crate) fn output(&self, file: &File, options: &SaveOptions) -> Result<Cow<'_, [u8]>> {
        let policy = &self.policy;
        let ordinary = !options.remove_password
            && options.reencrypt.is_none()
            && options.xlsx_xml_attribute_limit.is_none();
        if ordinary {
            let Some(cache) = &self.ciphertext else {
                return Ok(Cow::Borrowed(&policy.source));
            };
            if let Some(bytes) = cache.get() {
                return Ok(Cow::Borrowed(bytes));
            }
        }
        let password = options.reencrypt.as_ref().unwrap_or(&policy.password);
        #[cfg(feature = "xlsx")]
        let package = if let File::Xlsx(workbook) = file
            && let Some(limit) = options.xlsx_xml_attribute_limit
        {
            let mut bytes = Vec::new();
            workbook.write_to_with_xml_attribute_limit(&mut bytes, limit)?;
            bytes
        } else {
            file.package_bytes()?
        };
        #[cfg(not(feature = "xlsx"))]
        let package = file.package_bytes()?;
        if options.remove_password {
            return Ok(Cow::Owned(package));
        }
        let encrypted = policy.profile.encrypt_preserving(
            package,
            password.as_str(),
            &policy.limits,
            &policy.source,
        )?;
        if ordinary && let Some(cache) = &self.ciphertext {
            return Ok(Cow::Borrowed(cache.get_or_init(|| encrypted)));
        }
        Ok(Cow::Owned(encrypted))
    }

    pub(crate) fn save(&self, file: &File, path: &Path, options: &SaveOptions) -> Result<u64> {
        let bytes = self.output(file, options)?;
        let write = |sink: &mut atomic::AtomicSink<'_>| sink.write_all(&bytes).map_err(Error::from);
        let fence = || {
            #[cfg(any(feature = "docx", feature = "pptx"))]
            if let (Some(revision), Some(origin)) = (&self.policy.revision, self.origin()) {
                revision.check(origin)?;
            }
            Ok(())
        };
        match options.overwrite {
            Overwrite::Replace => atomic::replace_guarded_with_durability(
                path,
                options.durability,
                None,
                write,
                fence,
            ),
            Overwrite::Refuse => atomic::replace_guarded_with_durability_noclobber(
                path,
                options.durability,
                None,
                write,
                fence,
            ),
        }?;
        Ok(bytes.len() as u64)
    }
}

impl File {
    pub(crate) fn protection(&self) -> Option<&Protection> {
        match self {
            #[cfg(feature = "docx")]
            Self::Docx(handle) => handle.0.protection.as_ref(),
            #[cfg(feature = "xlsx")]
            Self::Xlsx(handle) => handle.0.protection.as_ref(),
            #[cfg(feature = "pptx")]
            Self::Pptx(handle) => handle.0.protection.as_ref(),
            #[cfg(feature = "xlsb")]
            Self::Xlsb(handle) => handle.0.protection.as_ref(),
            Self::Signed(signed) => signed.file().protection(),
            _ => None,
        }
    }

    pub(crate) fn protect(&self, protection: Protection) -> Result<Self> {
        Ok(match self {
            #[cfg(feature = "docx")]
            Self::Docx(handle) => Self::Docx(super::docx::Docx(handle.0.protected(protection))),
            #[cfg(feature = "xlsx")]
            Self::Xlsx(handle) => Self::Xlsx(super::xlsx::Xlsx(handle.0.protected(protection))),
            #[cfg(feature = "pptx")]
            Self::Pptx(handle) => Self::Pptx(super::pptx::Pptx(handle.0.protected(protection))),
            #[cfg(feature = "xlsb")]
            Self::Xlsb(handle) => Self::Xlsb(super::xlsb::Xlsb(handle.0.protected(protection))),
            Self::Signed(signed) => Self::Signed(crate::Signed::new(
                signed.file().protect(protection)?,
                signed.format(),
                signed.origin(),
            )),
            _ => {
                return Err(Error::new(
                    Code::UnsupportedFormat,
                    "the encrypted package does not contain a supported OOXML document",
                ));
            },
        })
    }
}
