//! Replay under both history policies when groups expand into separate edits.
use super::FLAT;
use litchi_ops::BatchMode;

#[test]
fn grouped_replay_retains_the_large_ungrouped_story() {
    let mut state = 179_u32;
    let alphabet = b"abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789+/";
    let story: String = (0..1_000_000)
        .map(|_| {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            alphabet[(state % 64) as usize] as char
        })
        .collect();
    let frame = |s: &str| {
        format!(
            r#"<d:frame svg:width="3cm" svg:height="2cm"><d:text-box><text:p>{s}</text:p></d:text-box></d:frame>"#
        )
    };
    let groups = format!("<d:g>{}{}</d:g>", frame("L"), frame("R")).repeat(75);
    let xml = FLAT.replace("<p:notes>", &format!("{}{groups}<p:notes>", frame(&story)));
    let file = litchi_ops::open_bytes(xml.into_bytes()).unwrap();
    let dump = file.dump().unwrap();
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank.batch(dump.items(), mode).unwrap();
        assert_eq!(
            replay
                .file()
                .get("/slide[1]/shape[1]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some(story.as_str())
        );
    }
}
