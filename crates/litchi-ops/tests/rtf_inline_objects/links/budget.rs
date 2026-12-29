use super::*;

#[test]
fn long_labels_share_ordinary_font_and_color_settings_in_the_replay_budget() {
    let mut src = String::from(
        r"{\rtf1\ansi{\fonttbl{\f0 Arial;}{\f1 Courier New;}}{\colortbl;\red18\green52\blue86;}\pard X",
    );
    let label = "x".repeat(400);
    for _ in 0..3300 {
        src.push_str(&format!(r#"{{\field{{\*\fldinst HYPERLINK "https://example.org/abc"}}{{\fldrslt {{\f1\fs26\b\i\uldb\cf1 {label}}}}}}}"#));
    }
    src.push_str(r"\par}");
    let dump = open_bytes(src.into_bytes()).unwrap().dump().unwrap();
    let links: Vec<_> = dump
        .items()
        .iter()
        .filter(|cmd| cmd.kind.as_deref() == Some("hyperlink"))
        .collect();
    assert!(links.len() > 3000);
    assert_eq!(
        links
            .iter()
            .filter(|cmd| cmd
                .props
                .as_ref()
                .unwrap()
                .get(Key::wire("underline"))
                .is_some())
            .count(),
        links.len()
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = litchi_ops::create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(
            replay
                .file()
                .query("hyperlink[underline=double]")
                .unwrap()
                .count(),
            links.len()
        );
    }
}
