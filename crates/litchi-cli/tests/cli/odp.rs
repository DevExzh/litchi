//! Exercise text normalization through the executable and the JSON dispatcher.
use super::{arg, expect, json};

#[test]
fn multiline_odp_insertions_preserve_paragraphs() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("deck.odp");
    let input = dir.path().join("commands.json");
    let file = arg(&path);
    for (kind, parent, target) in [
        ("notes", "/slide[1]", "/slide[1]/notes"),
        ("comment", "/slide[1]", "/slide[1]/comment[1]"),
        ("slide", "/", "/slide[2]"),
    ] {
        for mode in ["single", "atomic", "best"] {
            expect(0, ["create", file, "--force"]);
            let mut fields = json!({"text":"First\r\nSecond"});
            if kind == "comment" {
                fields["author"] = json!("Author");
            }
            if kind == "notes" {
                fields["lang"] = json!("de-DE");
            }
            if mode == "single" {
                let mut args = vec![
                    "add",
                    file,
                    parent,
                    "--type",
                    kind,
                    "--prop",
                    "text=First\r\nSecond",
                ];
                if kind == "comment" {
                    args.extend(["--prop", "author=Author"]);
                }
                if kind == "notes" {
                    args.extend(["--prop", "lang=de-DE"]);
                }
                expect(0, args);
            } else {
                let commands =
                    json!([{"command":"add","parent":parent,"type":kind,"props":fields}]);
                std::fs::write(&input, commands.to_string()).unwrap();
                let mut args = vec!["batch", file, "--input", arg(&input)];
                if mode == "best" {
                    args.push("--best-effort");
                }
                expect(0, args);
            }
            let read = expect(0, ["get", file, target, "--json"]).json();
            assert_eq!(read["text"], "First\nSecond", "{kind} {mode} {read}");
        }
    }
}
