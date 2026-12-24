//! Archive ingress must use the bounded, borrowed projection.

#[test]
fn production_decoder_keeps_the_borrowed_lazy_view_boundary() {
    let lib = super::fs::read_to_string("src/lib.rs").unwrap();
    assert!(lib.contains("#[doc(hidden)]\npub mod archive;"));
    let production = super::projections::check_codec(
        "archive",
        &["buffa_archive_header_generated::LitchiIwaArchiveHeaderProjection"],
        &[],
    );

    assert_eq!(
        production.matches("decode_lazy_view").count(),
        2,
        "archive ingress should force exactly one lazy view per decoded message"
    );
    for marker in [
        "decode_view(",
        "decode_view_with_options",
        "OwnedView",
        "from_owned",
        "to_owned_message",
        "to_owned_from_source",
        "decode_view_handle",
        "decode_from_slice",
        "merge_from_slice",
        "decode_reader",
        "decode_length_delimited_reader",
        "decode_with_options",
        "encode_to_vec",
        "try_encode_to_vec",
        "prost::",
        "Message::decode",
    ] {
        assert!(
            !production.contains(marker),
            "archive production ingress must not retain generated {marker}"
        );
    }
}
