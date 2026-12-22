//! Inert `OpenDocument` package digital signatures and trust-neutral verification.

use crate::value::Timestamp;

#[cfg_attr(not(feature = "sign"), path = "disabled.rs")]
mod crypto;
mod model;

pub use crypto::DocumentSigner;
pub use model::{DigitalSignature, DigitalSignatures, SignatureReference};

pub(crate) use crypto::{sign_package, verify_package};
pub(crate) use model::{DOCUMENT_SIGNATURE_PATH, MACRO_SIGNATURE_PATH, parse_signature_container};

/// Supported XMLDSIG signature algorithms.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SignatureAlgorithm {
    RsaSha256,
    EcdsaP256Sha256,
}

/// Supported XML canonicalization modes, always without comments.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CanonicalizationAlgorithm {
    InclusiveXml10,
    ExclusiveXml10,
}

/// Trust-neutral cryptographic result for one embedded signature.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SignatureVerification {
    pub signature_id: Option<String>,
    pub algorithm: Option<SignatureAlgorithm>,
    pub canonicalization: Option<CanonicalizationAlgorithm>,
    pub validity: SignatureValidity,
    pub signing_time: Option<Timestamp>,
    pub certificate_chain_der: Vec<Vec<u8>>,
    /// Certificate whose public key verified the signature, if any.
    pub signing_certificate_index: Option<usize>,
    /// URI whose digest failed, when validity is `ReferenceDigestMismatch`.
    pub failed_reference_uri: Option<String>,
}

/// This reports mathematical/package validity only and never PKI trust.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SignatureValidity {
    Valid,
    ReferenceDigestMismatch,
    InvalidSignature,
    UnsupportedAlgorithm,
    MissingCertificate,
}
