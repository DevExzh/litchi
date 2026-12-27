use super::FileFormat;
#[test]
fn discovery_names_the_batch_only_replay_item() {
    for info in [
        serde_json::to_value(litchi_ops::schema(FileFormat::Docx)).unwrap(),
        serde_json::to_value(super::blank().capabilities()).unwrap(),
    ] {
        assert_eq!(info["batchReplay"]["type"], "wordStories");
        assert_eq!(info["batchReplay"]["command"], "import");
    }
}
