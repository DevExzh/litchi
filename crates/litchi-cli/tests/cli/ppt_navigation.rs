//! Slide links are checked against the order an atomic batch publishes.
use super::{arg, expect, json, scratch};

const NAV: &str = "microsoft-office/powerpoint/powerpoint-navigation-review.ppt";

#[test]
fn remove_both_ends_in_either_order_or_selector() {
    let dir = tempfile::tempdir().unwrap();
    for paths in [
        &["/slide[5]", "/slide[2]"][..],
        &["/slide[2]", "/slide[4]"],
        &["/slide[5], slide[2]"],
        &["/slide[2], slide[5]"],
        &["/slide[slideNumber=5]", "/slide[slideNumber=2]"],
    ] {
        let path = scratch(dir.path(), "deck.ppt", Some(NAV));
        let commands: Vec<_> = paths
            .iter()
            .map(|p| json!({"command":"remove","path":p}))
            .collect();
        let report = expect(
            0,
            [
                "batch",
                arg(&path),
                "--commands",
                &json!(commands).to_string(),
                "--json",
            ],
        )
        .json();
        assert_eq!(report["summary"]["succeeded"], paths.len());
        let slides = expect(0, ["query", arg(&path), "slide", "--json"]).json();
        assert_eq!(slides["matches"], 4);
    }
}

#[test]
fn only_surviving_inbound_links_block_atomic_removals() {
    let dir = tempfile::tempdir().unwrap();
    let path = scratch(dir.path(), "deck.ppt", Some(NAV));
    let before = std::fs::read(&path).unwrap();
    let remove = json!({"command":"remove","path":"/slide[5]"});
    let unrelated = json!({"command":"remove","path":"/slide[6]"});
    let edit = json!({"command":"set","path":"/slide[1]","props":{"hidden":true}});
    let source = json!({"command":"remove","path":"/slide[2]"});
    let bad = json!([unrelated, remove, edit]).to_string();
    let report = expect(5, ["batch", arg(&path), "--commands", &bad, "--json"]).json();
    assert_eq!(report["results"][0]["index"], 1);
    assert_eq!(report["results"][0]["code"], "unsupported_capability");
    assert_eq!(std::fs::read(&path).unwrap(), before);
    let both = json!([remove, edit, source]).to_string();
    expect(0, ["batch", arg(&path), "--commands", &both, "--json"]);
    std::fs::write(&path, before).unwrap();
    let report = expect(
        9,
        [
            "batch",
            arg(&path),
            "--commands",
            &both,
            "--best-effort",
            "--unsupported",
            "warn",
            "--json",
        ],
    )
    .json();
    assert_eq!(report["results"][0]["success"], false);
    assert_eq!(report["summary"]["succeeded"], 2);
    assert_eq!(
        expect(0, ["query", arg(&path), "slide", "--json"]).json()["matches"],
        5
    );
}

#[test]
fn a_new_link_can_reuse_a_released_definition_number() {
    let dir = tempfile::tempdir().unwrap();
    let path = scratch(
        dir.path(),
        "links.ppt",
        Some("microsoft-office/powerpoint/powerpoint-text-table.ppt"),
    );
    let link = json!({"command":"set","path":"/slide[1]/shape[1]","props":{"link":"slide[2]"}});
    let commands = json!([
        link,
        {"command":"remove","path":"/slide[2]"},
        {"command":"remove","path":"/slide[1]"},
        {"command":"add","parent":"/","type":"slide"},
        link
    ])
    .to_string();
    expect(0, ["batch", arg(&path), "--commands", &commands, "--json"]);
    let result = expect(0, ["query", arg(&path), "hyperlink", "--json"]).json();
    assert_eq!(result["results"][0]["format"]["link"], "slide[2]");
}

#[test]
fn a_later_tooltip_error_does_not_mask_the_blocking_removal() {
    let dir = tempfile::tempdir().unwrap();
    let path = scratch(
        dir.path(),
        "labels.ppt",
        Some("microsoft-office/powerpoint/powerpoint-text-table.ppt"),
    );
    let commands = json!([
        {"command":"set","path":"/slide[1]/shape[1]","props":{"link":"slide[2]"}},
        {"command":"remove","path":"/slide[2]"},
        {"command":"set","path":"/slide[1]/shape[1]","props":{"tooltip":"After"}}
    ])
    .to_string();
    let report = expect(
        5,
        [
            "batch",
            arg(&path),
            "--commands",
            &commands,
            "--unsupported",
            "warn",
            "--json",
        ],
    )
    .json();
    assert_eq!(report["results"][0]["index"], 1);
    assert_eq!(report["results"][0]["code"], "unsupported_capability");
}
