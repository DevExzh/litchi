use super::{open, rich::story, run, source, text};

#[test]
fn replacement_is_outside_tracked_changes() {
    for kind in ["header", "footer", "footnote", "endnote"] {
        for original in [
            r"Head {\revised ins }{\deleted del }tail",
            r"{\deleted old}{\revised fresh}",
            r"\revised only",
            r"First\par {\deleted old}tail",
        ] {
            let input = story(kind, original);
            let file = open(input.as_bytes());
            let path = format!("/{kind}[1]");
            let value = "completely new words here";
            let edited = run(
                &file,
                &format!(r#"[{{"command":"set","path":"{path}","props":{{"text":"{value}"}}}}]"#),
            );
            assert_eq!(text(&edited, &path), value);
            let bytes = source(&edited);
            for word in ["revised", "deleted"] {
                assert!(!bytes.contains(&format!(r"\{word} etel")), "{bytes}");
                assert!(!bytes.contains(&format!(r"\{word} y ne")), "{bytes}");
                assert!(!bytes.contains(&format!(r"\{word} compl")), "{bytes}");
            }
            if original.starts_with("Head") {
                assert!(
                    bytes.contains(r"compl{\revised }{\deleted }etely new words here"),
                    "{bytes}"
                );
            } else {
                assert!(bytes.contains(value), "{bytes}");
            }
        }
    }
}
