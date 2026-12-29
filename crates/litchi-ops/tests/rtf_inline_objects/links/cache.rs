use super::*;

const HLINK: &str = "d0c9ea79f9bace118c8200aa004ba90b02000000";
const URL: &str =
    "e0c9ea79f9bace118c8200aa004ba90b1a000000680074007400700073003a002f002f006f006c0064002f000000";
const TEST: &str = "0500000054006500730074000000";

fn source(code: &str, data: &str) -> String {
    format!(
        r#"{{\rtf1\ansi\pard X{{\field{{\*\fldinst HYPERLINK {code}{{\*\datafield 08{HLINK}{data}}}}}{{\fldrslt Target}}}}\par}}"#
    )
}

#[test]
fn locations_use_the_stored_length_even_with_padding() {
    for pad in ["00", "0000", "00000000"] {
        let raw = source(r#"\\l "Test""#, &format!("08000000{TEST}{pad}"));
        for (k, v) in [("text", "Target"), ("docLocation", "Test")] {
            let file = open_bytes(raw.as_bytes()).unwrap();
            assert_eq!(
                file.apply(set(&[(k, v)]))
                    .unwrap()
                    .file()
                    .to_bytes()
                    .unwrap(),
                raw.as_bytes()
            );
        }
    }
}

#[test]
fn optional_name_and_frame_precede_the_address() {
    for (flags, prefix) in [
        ("1f000000", TEST),
        ("8b000000", TEST),
        ("9f000000", "02000000410000000200000042000000"),
    ] {
        let raw = source(
            r#""https://old/" \\l "Test""#,
            &format!("{flags}{prefix}{URL}{TEST}00"),
        );
        let file = open_bytes(raw.as_bytes()).unwrap();
        let same = set(&[("url", "https://old/"), ("docLocation", "Test")]);
        assert_eq!(
            file.apply(&same).unwrap().file().to_bytes().unwrap(),
            raw.as_bytes()
        );
        for stale in [
            raw.replace("6f006c006400", "620061006400"),
            raw.replace(TEST, "050000004c006f00730074000000"),
        ] {
            let bytes = open_bytes(stale.into_bytes())
                .unwrap()
                .apply(&same)
                .unwrap()
                .file()
                .to_bytes()
                .unwrap();
            assert!(!String::from_utf8(bytes).unwrap().contains("datafield"));
        }
    }
}
