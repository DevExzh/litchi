use super::{arg, expect, json};

#[test]
fn batch_outputs_match_standalone_reads() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("read.docx");
    let file = arg(&path);
    expect(0, ["create", file]);
    let commands = json!([
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"draft"}},
        {"command":"get","path":"/body/p[1]"},
        {"command":"query","selector":"p"},
        {"command":"view","mode":"stats"},
        {"command":"raw","part":"/word/document.xml"},
        {"command":"raw"},
        {"command":"validate"},
        {"command":"dump"}
    ]);
    let report = expect(
        0,
        ["batch", file, "--json", "--commands", &commands.to_string()],
    )
    .json();
    for (i, (verb, args)) in [
        ("get", vec!["/body/p[1]"]),
        ("query", vec!["p"]),
        ("view", vec!["stats"]),
        ("raw", vec!["/word/document.xml"]),
        ("raw", vec![]),
        ("validate", vec![]),
        ("dump", vec![]),
    ]
    .into_iter()
    .enumerate()
    {
        let single = expect(0, [verb, file, "--json"].into_iter().chain(args)).json();
        let item = &report["results"][i + 1];
        assert_eq!(item["index"], i + 1);
        assert_eq!(item["output"], single, "{verb}");
    }
}
