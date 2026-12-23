use super::*;

#[test]
fn empty_group_counts_towards_rewrite_depth() {
    let source = field_bytes(MOVIE_SUPER_FIELD, &[0x53, 0x54]);
    let options = DecodeOptions::for_source(&source);
    let (_, report) = decode_movie_properties_with_report(&source, options).unwrap();
    assert_eq!(report.max_depth(), 3);
    let output = rewrite_movie_properties(
        &source,
        MoviePropertiesWrite::preserve().set_locked(true),
        options.with_recursion_limit(report.max_depth()),
    )
    .unwrap();
    assert!(output.windows(2).any(|bytes| bytes == [0x53, 0x54]));
}
