//! Warnings about pictures that a target cannot keep stay short.
use std::process::Command;

const PNG: &str = "89504e470d0a1a0a0000000d4948445200000001000000010804000000b51c0c020000000b4944415478da6364f80f00010501012718e3660000000049454e44ae426082";

#[test]
fn doc_reports_pictures_in_comments_once_with_their_number() {
    let dir = tempfile::tempdir().unwrap();
    for count in [1, 3] {
        let source = dir.path().join("source.rtf");
        let body: String = (1..=count).map(|id| format!(
            r"X{{\*\atnid AB}}{{\*\atnauthor Ann}}\chatn{{\*\annotation{{\*\atnref {id}}}Note {{\pict\pngblip\picw1\pich1\picwgoal20\pichgoal20 {PNG}}}}}\par "
        )).collect();
        std::fs::write(&source, format!(r"{{\rtf1\ansi {body}}}")).unwrap();
        for json in [false, true] {
            let mut cmd = Command::new(env!("CARGO_BIN_EXE_litchi"));
            cmd.arg("convert")
                .arg(&source)
                .arg(dir.path().join(format!("output{count}{json}.doc")));
            if json {
                cmd.arg("--json");
            }
            let result = cmd.output().unwrap();
            assert!(result.status.success(), "{result:?}");
            let output = String::from_utf8(result.stdout).unwrap();
            if json {
                let data: serde_json::Value = serde_json::from_str(&output).unwrap();
                assert_eq!(data["warnings"].as_array().unwrap().len(), 1, "{output}");
                assert_eq!(data["warnings"][0]["count"], count);
            } else {
                assert_eq!(
                    output.matches("a picture in a comment").count(),
                    1,
                    "{output}"
                );
                assert_eq!(output.contains("(3 times)"), count == 3, "{output}");
            }
        }
    }
}
