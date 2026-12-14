//! Inert `OpenDocument` package digital signatures and trust-neutral verification.

#[cfg(feature = "sign")]
mod crypto;
mod model;

#[cfg(feature = "sign")]
pub use crypto::{
    CanonicalizationAlgorithm, DocumentSigner, SignatureAlgorithm, SignatureValidity,
    SignatureVerification,
};
pub use model::{DigitalSignature, DigitalSignatures, SignatureReference};

#[cfg(feature = "sign")]
pub(crate) use crypto::{sign_package, verify_package};
pub(crate) use model::{DOCUMENT_SIGNATURE_PATH, MACRO_SIGNATURE_PATH, parse_signature_container};
