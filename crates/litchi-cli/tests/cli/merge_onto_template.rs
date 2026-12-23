//! A merge of several records may write one of them over its own template.

use super::{arg, expect};

#[test]
fn every_record_is_written_when_one_output_is_the_template() {
    for (extension, parent, kind) in [("docx", "/body", "paragraph"), ("pptx", "/", "slide")] {
        for linked in [false, true] {
            let dir = tempfile::tempdir().expect("temp dir");
            let output = |number: usize| dir.path().join(format!("t{number}.{extension}"));
            let template = if linked {
                dir.path().join(format!("template.{extension}"))
            } else {
                output(1)
            };
            expect(0, ["create", arg(&template)]);
            if extension == "docx" {
                let text = "text=Dear {{name}}";
                expect(
                    0,
                    [
                        "add",
                        arg(&template),
                        parent,
                        "--type",
                        kind,
                        "--prop",
                        text,
                    ],
                );
            } else {
                expect(
                    0,
                    [
                        "add",
                        arg(&template),
                        parent,
                        "--type",
                        kind,
                        "--prop",
                        "layout=Title Slide",
                        "--prop",
                        "title=Dear {{name}}",
                    ],
                );
            }
            if linked {
                std::fs::hard_link(&template, output(1)).expect("hard link");
            }
            let data = dir.path().join("names.csv");
            std::fs::write(&data, "name\nAda\nGrace\nMary\n").expect("write data");
            let pattern = dir.path().join(format!("t{{n}}.{extension}"));
            expect(
                0,
                [
                    "merge",
                    arg(&template),
                    arg(&data),
                    "--out",
                    arg(&pattern),
                    "--force",
                ],
            );
            for (number, name) in [(1, "Ada"), (2, "Grace"), (3, "Mary")] {
                let text = litchi_ops::open(output(number))
                    .expect("open")
                    .text()
                    .expect("text");
                assert!(text.contains(&format!("Dear {name}")), "{number}: {text}");
            }
        }
    }
}
