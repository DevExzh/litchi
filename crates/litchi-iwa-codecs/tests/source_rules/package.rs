//! Keep the package registry tied to its reviewed projections.

use super::projections::check_codec;

#[test]
fn package_modules_are_hidden() {
    let package = super::fs::read_to_string("src/package/mod.rs").unwrap();
    assert_eq!(
        package.matches("#[doc(hidden)]\npub mod metadata;").count(),
        1
    );
}

#[test]
fn package_metadata_routing_and_encoding() {
    const CODEC_SYMBOLS: &[&str] = &[
        "pub struct RewriteOptions",
        "pub struct ComponentSelector",
        "pub struct SaveTokenBatch",
        "pub struct ObjectUuidAddition",
        "pub struct ExternalReferenceAddition",
        "pub struct Batch",
        "pub struct ObjectUuidRemoval",
        "pub struct ExternalReferenceRemoval",
        "pub struct DataReferenceOwnerRemoval",
        "pub struct RemovalBatch",
        "pub struct ComponentDescriptor",
        "pub struct ObjectUuidDescriptor",
        "pub struct ExternalReferenceDescriptor",
        "pub trait PackageMetadataVisitor",
        "pub fn inspect_package_metadata_with_visitor",
        "pub fn rewrite_package_metadata",
        "pub fn rewrite_package_metadata_save_tokens",
        "pub fn remove_package_metadata",
        "precharge_rewrite_and_verification",
        "try_reserve_exact",
    ];
    let source = check_codec(
        "package/metadata",
        &[],
        &[
            "RepeatedView",
            "LazyRepeatedView",
            "prost::",
            "to_owned_message",
            "encode_to_vec",
            "try_encode",
            ".encode(",
        ],
    );
    for symbol in CODEC_SYMBOLS {
        assert!(source.contains(symbol), "{symbol}");
    }
}
