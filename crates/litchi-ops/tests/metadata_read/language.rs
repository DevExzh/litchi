use super::*;
use litchi_ops::BatchMode;

#[test]
fn language_round_trips_with_and_without_other_odt_fields() {
    for title in [false, true] {
        let mut props = litchi_ops::Props::new().with(Key::wire("language"), "de-DE");
        if title {
            props.push(Key::wire("title"), "Report");
        }
        let file = create(Odt).unwrap().set("/metadata", props).unwrap();
        let dump = file.dump().unwrap();
        assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let copy = create(Odt).unwrap().batch(dump.items(), mode).unwrap();
            assert_eq!(read(copy.file(), "/metadata/language")["language"], "de-DE");
        }
    }
}
