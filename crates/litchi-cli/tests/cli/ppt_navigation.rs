//! Jumps and custom shows follow the published slide order.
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
            9,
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
fn removals_report_the_affected_link_and_custom_show_per_item() {
    let dir = tempfile::tempdir().unwrap();
    let path = scratch(dir.path(), "deck.ppt", Some(NAV));
    let before = std::fs::read(&path).unwrap();
    let remove = json!({"command":"remove","path":"/slide[5]"});
    let unrelated = json!({"command":"remove","path":"/slide[6]"});
    let edit = json!({"command":"set","path":"/slide[1]","props":{"hidden":true}});
    let source = json!({"command":"remove","path":"/slide[2]"});
    for mode in ["--atomic", "--best-effort"] {
        for (steps, index, action) in [
            (json!([unrelated, remove, edit]), 1, "Disabled"),
            (json!([remove, edit, source]), 0, "Redirected"),
        ] {
            std::fs::write(&path, &before).unwrap();
            let report = expect(
                9,
                [
                    "batch",
                    arg(&path),
                    "--commands",
                    &steps.to_string(),
                    mode,
                    "--unsupported",
                    "warn",
                    "--json",
                ],
            )
            .json();
            assert_eq!(report["summary"]["succeeded"], 3);
            let messages = report["results"][index]["warnings"].to_string();
            assert!(
                messages.contains(action)
                    && messages.contains("Content Placeholder 2")
                    && messages.contains("slide 2"),
                "{messages}"
            );
            assert!(messages.contains("SHOW_ALPHA_003"), "{messages}");
            assert_eq!(
                expect(0, ["query", arg(&path), "slide", "--json"]).json()["matches"],
                4
            );
        }
    }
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
    expect(9, ["batch", arg(&path), "--commands", &commands, "--json"]);
    let result = expect(0, ["query", arg(&path), "hyperlink", "--json"]).json();
    assert_eq!(result["results"][0]["format"]["link"], "slide[2]");
}

#[test]
fn a_redirected_jump_can_still_receive_a_tooltip() {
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
        9,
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
    assert_eq!(report["summary"]["succeeded"], 3);
    let link = expect(
        0,
        ["get", arg(&path), "/slide[1]/shape[1]/hyperlink", "--json"],
    )
    .json();
    assert_eq!(link["format"]["tooltip"], "After");
    assert_eq!(link["format"]["link"], "slide[2]");
}

const RUN: &str = "/slide[2]/shape[2]/paragraph[2]/run[1]";

#[test]
fn remove_or_replace_a_link_and_its_destination_in_either_order() {
    let dir = tempfile::tempdir().unwrap();
    for (owner, selector) in [
        (RUN, format!("{RUN} hyperlink")),
        ("/slide[1]/shape[1]", "/slide[1] hyperlink".into()),
    ] {
        let link = format!("{owner}/hyperlink");
        let path = scratch(dir.path(), "deck.ppt", Some(NAV));
        expect(
            0,
            [
                "set",
                arg(&path),
                owner,
                "--prop",
                "link=slide[5]",
                "--prop",
                "tooltip=Here",
            ],
        );
        let before = std::fs::read(&path).unwrap();
        let remove = json!({"command":"remove","path":"/slide[5]"});
        for edit in [
            json!({"command":"remove","path":link}),
            json!({"command":"remove","path":selector}),
            json!({"command":"set","path":owner,"props":{"link":"none"}}),
            json!({"command":"set","path":link,"props":{"link":"none"}}),
            json!({"command":"set","path":owner,"props":{"link":"slide[3]"}}),
            json!({"command":"set","path":link,"props":{"link":"slide[3]"}}),
        ] {
            for mut steps in [
                vec![remove.clone(), edit.clone()],
                vec![edit.clone(), remove.clone()],
            ] {
                std::fs::write(&path, &before).unwrap();
                // The original text link must also go when editing the shape.
                if owner != RUN {
                    steps.push(json!({"command":"remove","path":format!("{RUN}/hyperlink")}));
                }
                expect(
                    9,
                    [
                        "batch",
                        arg(&path),
                        "--commands",
                        &json!(steps).to_string(),
                        "--unsupported",
                        "warn",
                        "--json",
                    ],
                );
                let found = expect(0, ["query", arg(&path), "hyperlink", "--json"]).json();
                let matches = found["results"].as_array().unwrap();
                if edit["props"]["link"] == "slide[3]" {
                    let item = matches.iter().find(|x| x["path"] == link).unwrap();
                    assert_eq!(item["format"]["link"], "slide[3]");
                    assert_eq!(item["format"]["tooltip"], "Here");
                } else {
                    assert_eq!(matches.len(), 3);
                }
            }
        }
    }
}

#[test]
fn retargeting_an_ordinal_to_the_new_slide_at_the_same_position_is_an_edit() {
    let dir = tempfile::tempdir().unwrap();
    let path = scratch(dir.path(), "ordinal.ppt", Some(NAV));
    replace_slide_id(&path, *b"001");
    let commands = json!([
        {"command":"remove","path":"/slide[5]"},
        {"command":"set","path":RUN,"props":{"link":"slide[5]"}},
        {"command":"move","path":"/slide[5]","index":0}
    ])
    .to_string();
    expect(9, ["batch", arg(&path), "--commands", &commands, "--json"]);
    let links = expect(0, ["query", arg(&path), "hyperlink", "--json"]).json();
    assert_eq!(links["results"][1]["format"]["link"], "slide[1]");
}

// Change the internal subaddress in both the definition and the Office cache.
fn replace_slide_id(path: &std::path::Path, id: [u8; 3]) {
    let mut bytes = std::fs::read(path).unwrap();
    let prefix = "260,5,"
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect::<Vec<_>>();
    let mut count = 0;
    for at in 0..=bytes.len() - prefix.len() {
        if bytes[at..].starts_with(&prefix) {
            bytes[at..at + 6].copy_from_slice(&[id[0], 0, id[1], 0, id[2], 0]);
            count += 1;
        }
    }
    assert!(count > 0);
    std::fs::write(path, bytes).unwrap();
}

#[test]
fn a_write_selector_excludes_existing_dangling_links_but_can_finish_a_deletion() {
    let dir = tempfile::tempdir().unwrap();
    let path = scratch(dir.path(), "deck.ppt", Some(NAV));
    let file = arg(&path);
    let selector = "/slide[2] hyperlink";
    expect(
        0,
        [
            "remove",
            file,
            "/slide[2]/shape[2]/paragraph[4]/run[1]/hyperlink",
        ],
    );
    expect(
        0,
        ["set", file, "/slide[2]/shape[1]", "--prop", "link=slide[5]"],
    );
    replace_slide_id(&path, *b"999");
    let visible = || expect(0, ["query", file, "slide[2] hyperlink", "--json"]).json();
    assert_eq!(visible()["matches"], 2);
    expect(0, ["set", file, selector, "--prop", "tooltip=Updated"]);
    assert!(
        visible()["results"]
            .as_array()
            .unwrap()
            .iter()
            .all(|item| item["format"]["tooltip"] == "Updated")
    );
    let before = std::fs::read(&path).unwrap();
    for command in [
        json!({"command":"remove","path":selector}),
        json!({"command":"set","path":selector,"props":{"link":"slide[1]"}}),
    ] {
        std::fs::write(&path, &before).unwrap();
        let steps = json!([
            {"command":"set","path":"/slide[2]/shape[2]","props":{"link":"slide[4]"}},
            {"command":"remove","path":"/slide[4]"},
            command
        ]);
        expect(
            9,
            ["batch", file, "--commands", &steps.to_string(), "--json"],
        );
        assert_eq!(
            visible()["matches"],
            if command["command"] == "remove" { 0 } else { 3 }
        );
        for owner in [RUN, "/slide[2]/shape[1]"] {
            expect(0, ["remove", file, &format!("{owner}/hyperlink")]);
        }
    }
}
