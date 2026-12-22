//! Keep signing and verification callable without linking the algorithms.

use super::{CanonicalizationAlgorithm, SignatureAlgorithm, SignatureVerification, Timestamp};
use litchi_core::{
    Error, Result,
    edit::{Refusal, RefusalKind},
};

fn unavailable() -> Error {
    Error::Refused(Refusal::new(
        RefusalKind::UnsupportedOperation,
        "ODF document signatures",
        "ODF signing and verification require the `sign` feature",
    ))
}

/// A document signer can only be constructed with the `sign` feature.
pub struct DocumentSigner {
    _private: (),
}

impl DocumentSigner {
    /// Returns an unsupported-operation error without the `sign` feature.
    pub fn from_pkcs8_der(
        _algorithm: SignatureAlgorithm,
        _private_key: impl AsRef<[u8]>,
        _certificates: Vec<Vec<u8>>,
        _signing_time: Timestamp,
    ) -> Result<Self> {
        Err(unavailable())
    }

    /// Returns an unsupported-operation error without the `sign` feature.
    pub fn from_pkcs8_pem(
        _algorithm: SignatureAlgorithm,
        _private_key_pem: &str,
        _certificate_chain_pem: &str,
        _signing_time: Timestamp,
    ) -> Result<Self> {
        Err(unavailable())
    }

    #[must_use]
    pub fn with_canonicalization(self, _value: CanonicalizationAlgorithm) -> Self {
        self
    }
}

pub(crate) fn sign_package(_unsigned: &[u8], _signer: &DocumentSigner) -> Result<Vec<u8>> {
    Err(unavailable())
}

pub(crate) fn verify_package(_data: &[u8]) -> Result<Vec<SignatureVerification>> {
    Err(unavailable())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::core::OwnedPackage;

    #[test]
    fn signatures_remain_readable_but_crypto_is_unavailable() {
        let package = OwnedPackage::from_bytes(
            include_bytes!("../../../../test-data/libreoffice-core/xmlsecurity/qa/unit/signing/data/signed_with_x509certificate_chain.odt").to_vec(),
        ).unwrap();
        assert_eq!(
            package
                .digital_signatures()
                .unwrap()
                .document_signatures
                .len(),
            1
        );
        let time = crate::value::parse_date_time("2026-07-19T12:00:00Z").unwrap();
        let algorithm = SignatureAlgorithm::RsaSha256;
        for error in [
            package.verify_document_signatures().err(),
            DocumentSigner::from_pkcs8_der(algorithm, [], Vec::new(), time).err(),
            DocumentSigner::from_pkcs8_pem(algorithm, "", "", time).err(),
        ] {
            assert!(
                matches!(error, Some(Error::Refused(ref refusal))
                if refusal.kind() == RefusalKind::UnsupportedOperation
                    && refusal.reason().contains("`sign`")),
                "{error:?}"
            );
        }
    }
}
