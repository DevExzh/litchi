//! Headers and footers of binary Word documents.
#![cfg(feature = "doc")]
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, Props, batch, create, open_bytes};

fn fixture(name: &str) -> File {
    let path = format!(
        "{}/../../test-data/ole/doc/{name}",
        env!("CARGO_MANIFEST_DIR")
    );
    open_bytes(std::fs::read(path).unwrap()).unwrap()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    let view = node.view();
    let mut format = view.format().unwrap();
    format.find(|p| p.key() == key).map(|p| p.to_string())
}

fn text(file: &File, path: &str) -> String {
    let node = file.get(path).unwrap();
    node.view().text().unwrap().unwrap_or_default().into_owned()
}

fn run(file: &File, json: &str) -> File {
    let commands = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let result = file.batch(&commands, BatchMode::Atomic).unwrap();
    let undone = result.patch().inverse().apply(result.file()).unwrap();
    assert!(undone.to_bytes().unwrap() == file.to_bytes().unwrap());
    open_bytes(result.file().to_bytes().unwrap()).unwrap()
}

#[test]
fn headers_of_every_type_are_added_changed_and_removed() {
    let file = run(
        &create(FileFormat::Doc).unwrap(),
        r##"[
        {"command":"set","path":"/body/p[1]","props":{"text":"Body"}},
        {"command":"add","parent":"/","type":"header","props":{"text":"Page ","field":"page","font":"Arial","size":9,"color":"#FF0000","bold":true,"align":"center"}},
        {"command":"add","parent":"/body","type":"footer","props":{"type":"first","text":"First","direction":"rtl","italic":true}},
        {"command":"add","parent":"/section[1]","type":"footer","props":{"type":"even","field":"numpages"}},
        {"command":"set","path":"/body/p[1]","props":{"text":"Changed body"}}
    ]"##,
    );
    assert_eq!(text(&file, "/body/p[1]"), "Changed body");
    for (key, value) in [
        ("type", "default"),
        ("font", "Arial"),
        ("size", "9pt"),
        ("color", "#FF0000"),
        ("bold", "true"),
        ("align", "center"),
    ] {
        assert_eq!(prop(&file, "/header[1]", key).as_deref(), Some(value));
    }
    assert_eq!(text(&file, "/header[1]"), "Page  PAGE 1");
    assert_eq!(prop(&file, "/footer[1]", "type").as_deref(), Some("even"));
    assert_eq!(prop(&file, "/footer[2]", "type").as_deref(), Some("first"));
    assert_eq!(
        prop(&file, "/footer[2]/p[1]", "direction").as_deref(),
        Some("rtl")
    );
    assert_eq!(
        prop(&file, "/", "evenAndOddHeaders").as_deref(),
        Some("true")
    );
    assert_eq!(
        prop(&file, "/section[1]", "titlePage").as_deref(),
        Some("true")
    );

    let edited = run(
        &file,
        r#"[
        {"command":"add","parent":"/header[1]/p[1]","type":"run","props":{"text":" of many","italic":true}},
        {"command":"add","parent":"/header[1]","type":"paragraph","props":{"text":"Second","align":"right"}},
        {"command":"set","path":"/header[1]/p[2]/r[1]","props":{"text":"Line","underline":"double"}},
        {"command":"set","path":"/footer[2]","props":{"text":"New first","size":"8pt"}},
        {"command":"set","path":"/header[1]","props":{"type":"first"}},
        {"command":"remove","path":"/footer[1]"}
    ]"#,
    );
    assert_eq!(text(&edited, "/header[1]"), "Page  PAGE 1 of many\nLine");
    assert_eq!(
        prop(&edited, "/header[1]", "type").as_deref(),
        Some("first")
    );
    assert_eq!(
        prop(&edited, "/header[1]/p[1]/r[7]", "italic").as_deref(),
        Some("true")
    );
    assert_eq!(
        prop(&edited, "/header[1]/p[2]/r[1]", "underline").as_deref(),
        Some("double")
    );
    assert_eq!(text(&edited, "/footer[1]"), "New first");
    assert_eq!(
        prop(&edited, "/footer[1]", "italic").as_deref(),
        Some("true")
    );
    assert_eq!(prop(&edited, "/footer[1]", "size").as_deref(), Some("8pt"));
    assert!(edited.get("/footer[2]").is_err());
}

#[test]
fn a_section_takes_a_header_of_its_own() {
    let source = open_bytes(
        std::fs::read(format!(
            "{}/../../test-data/poi/test-data/document/Bug53453Section.doc",
            env!("CARGO_MANIFEST_DIR")
        ))
        .unwrap(),
    )
    .unwrap();
    assert!(source.get("/section[2]").is_ok() && source.get("/header[1]").is_err());
    let file = run(
        &source,
        r#"[
        {"command":"add","parent":"/section[2]","type":"header","props":{"text":"Second"}},
        {"command":"add","parent":"/section[1]","type":"header","props":{"text":"First"}},
        {"command":"add","parent":"/section[2]","type":"footer","props":{"type":"first","text":"Title"}}
    ]"#,
    );
    assert_eq!(text(&file, "/header[1]"), "First");
    assert_eq!(text(&file, "/header[2]"), "Second");
    assert_eq!(text(&file, "/body"), text(&source, "/body"));
    let title = |file: &File, section| prop(file, section, "titlePage");
    assert_eq!(title(&file, "/section[1]"), title(&source, "/section[1]"));
    assert_eq!(title(&file, "/section[2]").as_deref(), Some("true"));
    let commands =
        br#"[{"command":"add","parent":"/section[2]","type":"header","props":{"text":"x"}}]"#;
    let commands = batch::from_bytes(commands, &batch::SourceLimits::default()).unwrap();
    let error = file.batch(&commands, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.code(), Code::DuplicateName);

    let file = run(&file, r#"[{"command":"remove","path":"/header[1]"}]"#);
    assert_eq!(text(&file, "/header[1]"), "Second");
    assert!(file.get("/header[2]").is_err());
}

#[test]
fn a_value_that_a_header_has_changes_no_byte() {
    for name in [
        "HeaderFooterUnicode.doc",
        "DiffFirstPageHeadFoot.doc",
        "first-header-footer.doc",
        "ThreeColHeadFoot.doc",
    ] {
        let file = fixture(name);
        for part in ["header", "footer"] {
            for index in 1.. {
                let path = format!("/{part}[{index}]");
                let Ok(node) = file.get(path.as_str()) else {
                    break;
                };
                let mut props: Vec<_> = node
                    .view()
                    .format()
                    .unwrap()
                    .map(|p| (p.key().to_owned(), p.to_string()))
                    .collect();
                props.push(("text".to_owned(), text(&file, &path)));
                for (key, value) in props {
                    let same = file
                        .set(
                            path.as_str(),
                            Props::from_wire([(key.as_str(), value.as_str())]),
                        )
                        .unwrap();
                    assert!(
                        same.to_bytes().unwrap() == file.to_bytes().unwrap(),
                        "{name} {path} {key}={value}"
                    );
                }
            }
        }
    }
}

#[test]
fn refusals_name_the_key_and_keep_the_rest() {
    let file = fixture("DiffFirstPageHeadFoot.doc");
    let failure = |json: &str| {
        let commands = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        file.batch(&commands, BatchMode::Atomic).unwrap_err()
    };
    let error = failure(r#"[{"command":"add","parent":"/","type":"header","props":{"text":"x"}}]"#);
    assert!(error.to_string().contains("already has"), "{error}");
    let error = failure(r#"[{"command":"set","path":"/header[1]","props":{"type":"odd"}}]"#);
    assert!(
        error.to_string().contains("default, first or even"),
        "{error}"
    );
    let error = file
        .set("/header[1]", Props::from_wire([("spaceAfter", "3pt")]))
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("spaceAfter"));
}
