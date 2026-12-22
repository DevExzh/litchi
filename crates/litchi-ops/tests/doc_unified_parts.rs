//! DOC parts and marks through the unified API: styles,
//! numbering, paragraph style and list keys, hyperlinks, bookmarks, fields,
//! tables of contents, sections, tab stops, text boxes and shapes. Reads
//! answer the DOCX paths and keys; writes round-trip through a reopen, equal
//! values are exact no-ops, and the generic views list what they listed.
#![cfg(feature = "doc")]

use litchi_ops::{Code, File, NewNode, Placement, open_bytes, props};

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(name),
    )
    .unwrap()
}

fn open(name: &str) -> File {
    open_bytes(fixture(name)).unwrap()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file
        .get(path)
        .unwrap_or_else(|error| panic!("{path}: {error}"));
    let view = node.view();
    view.format()
        .unwrap()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.to_string())
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap_or_else(|error| panic!("{path}: {error}"))
        .view()
        .text()
        .unwrap()
        .unwrap_or_default()
        .into_owned()
}

fn count(file: &File, query: &str) -> usize {
    file.query(query).unwrap().count()
}

fn paths(file: &File, query: &str) -> Vec<String> {
    file.query(query)
        .unwrap()
        .map(|node| node.unwrap().view().path().to_string())
        .collect()
}

fn reopen(file: &File) -> File {
    open_bytes(file.to_bytes().unwrap()).unwrap()
}

fn code(result: litchi_ops::Result<File>) -> Code {
    match result {
        Ok(_) => panic!("the write was admitted"),
        Err(error) => error.code(),
    }
}

/// Every DOC fixture of the tracked corpus.
fn corpus() -> Vec<String> {
    let mut names = Vec::new();
    for directory in ["ole/doc", "poi/test-data/document", "poi/test-data/hpsf"] {
        let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(directory);
        for entry in std::fs::read_dir(root).unwrap() {
            let name = entry.unwrap().file_name().into_string().unwrap();
            if name.ends_with(".doc") {
                names.push(format!("{directory}/{name}"));
            }
        }
    }
    names.sort();
    names
}

#[test]
fn styles_answer_the_docx_style_keys() {
    let file = open("ole/doc/Lists.doc");
    assert_eq!(prop(&file, "/styles", "count").as_deref(), Some("7"));
    assert_eq!(
        paths(&file, "style"),
        [
            "/styles/Normal",
            "/styles/Heading1",
            "/styles/DefaultParagraphFont",
            "/styles/TableNormal",
            "/styles/NoList",
            "/styles/Heading1Char",
            "/styles/ListParagraph",
        ]
    );
    let heading = "/styles/Heading1";
    for (key, value) in [
        ("id", "Heading1"),
        ("name", "Heading 1"),
        ("type", "paragraph"),
        ("basedOn", "Normal"),
        ("basedOn.path", "/styles/Normal"),
        ("next", "Normal"),
        ("linked", "Heading1Char"),
        ("qFormat", "true"),
        ("uiPriority", "9"),
        ("font", "Cambria"),
        ("size", "14pt"),
        ("bold", "true"),
        ("color", "#365F91"),
        ("spaceBefore", "24pt"),
        ("outlineLvl", "0"),
        ("keepNext", "true"),
    ] {
        assert_eq!(prop(&file, heading, key).as_deref(), Some(value), "{key}");
    }
    assert_eq!(
        prop(&file, "/styles/Normal", "default").as_deref(),
        Some("true")
    );
    assert_eq!(
        prop(&file, "/styles/Heading1Char", "customStyle").as_deref(),
        Some("true")
    );
    // A style is also found by its display name or by a query predicate.
    assert_eq!(text(&file, "/styles/ListParagraph"), "");
    assert_eq!(count(&file, "style[type=character]"), 2);
    assert_eq!(
        file.get("/styles/Nope").unwrap_err().code(),
        Code::PathNotFound
    );
}

#[test]
fn numbering_and_paragraph_lists_answer_the_docx_keys() {
    let file = open("ole/doc/Lists.doc");
    assert_eq!(
        prop(&file, "/numbering", "abstractNumCount").as_deref(),
        Some("5")
    );
    assert_eq!(prop(&file, "/numbering", "numCount").as_deref(), Some("5"));
    assert_eq!(
        prop(&file, "/numbering/abstractNum[1]", "type").as_deref(),
        Some("hybridMultilevel")
    );
    let level = "/numbering/abstractNum[4]/level[2]";
    for (key, value) in [
        ("start", "1"),
        ("format", "decimal"),
        ("lvlText", "%1.%2."),
        ("justification", "left"),
        ("suff", "tab"),
        ("indent", "792"),
        ("hanging", "432"),
    ] {
        assert_eq!(prop(&file, level, key).as_deref(), Some(value), "{key}");
    }
    assert_eq!(
        prop(&file, "/numbering/num[2]", "abstractNumId").as_deref(),
        Some("2")
    );
    // The native identities are raw: absent from the ordinary format.
    assert_eq!(prop(&file, "/numbering/abstractNum[1]", "id"), None);
    assert_eq!(prop(&file, level, "ilvl"), None);
    assert_eq!(count(&file, "abstractNum"), 5);
    assert_eq!(count(&file, "/numbering/abstractNum[1] > level"), 9);

    for (key, value) in [
        ("styleId", "ListParagraph"),
        ("styleName", "List Paragraph"),
        ("numFmt", "decimal"),
        ("listStyle", "ordered"),
        ("start", "1"),
        ("numLevel", "1"),
    ] {
        assert_eq!(
            prop(&file, "/body/p[28]", key).as_deref(),
            Some(value),
            "{key}"
        );
    }
    assert_eq!(
        prop(&file, "/body/p[3]", "listStyle").as_deref(),
        Some("bullet")
    );
    // A Normal paragraph has no style key, as DOCX has no `w:pStyle` there.
    assert_eq!(prop(&file, "/body/p[2]", "styleId"), None);
    assert_eq!(prop(&file, "/body/p[2]", "numFmt"), None);
}

#[test]
fn added_run_uses_a_character_style_and_direct_overrides() {
    use litchi_ops::Key;
    let base = open("ole/doc/Lists.doc");
    let added = base
        .add(
            "/body/p[2]",
            NewNode::wire("r")
                .prop(Key::wire("text"), " styled")
                .prop(Key::wire("size"), "23pt")
                .prop(Key::wire("rStyle"), "Heading1Char"),
        )
        .unwrap();
    let saved = reopen(&added);
    let path = added.path.to_string();
    assert_eq!(text(&saved, &path), " styled");
    assert_eq!(
        prop(&saved, &path, "rStyle").as_deref(),
        Some("Heading1Char")
    );
    assert_eq!(prop(&saved, &path, "size").as_deref(), Some("23pt"));
    assert_eq!(
        prop(&saved, "/body/p[2]", "styleId"),
        prop(&base, "/body/p[2]", "styleId")
    );
}

#[test]
fn paragraph_and_run_styles_are_set_by_id_or_name() {
    let file = open("ole/doc/Lists.doc");
    let by_name = file
        .set(
            "/body/p[2]",
            props! { litchi_ops::Key::wire("styleName") => "Heading 1" },
        )
        .unwrap();
    let by_id = file
        .set(
            "/body/p[2]",
            props! { litchi_ops::Key::wire("style") => "Heading1" },
        )
        .unwrap();
    assert_eq!(by_name.to_bytes().unwrap(), by_id.to_bytes().unwrap());
    let reopened = reopen(&by_id);
    assert_eq!(
        prop(&reopened, "/body/p[2]", "styleId").as_deref(),
        Some("Heading1")
    );
    assert_eq!(text(&reopened, "/body/p[2]"), text(&file, "/body/p[2]"));
    // Setting the style a paragraph has publishes the source bytes.
    let same = file
        .set(
            "/body/p[3]",
            props! { litchi_ops::Key::wire("styleId") => "ListParagraph" },
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());

    let run = reopen(
        &file
            .set(
                "/body/p[2]/r[1]",
                props! { litchi_ops::Key::wire("rStyle") => "Heading1Char" },
            )
            .unwrap(),
    );
    assert_eq!(
        prop(&run, "/body/p[2]/r[1]", "rStyle").as_deref(),
        Some("Heading1Char")
    );
    let cleared = reopen(
        &run.set(
            "/body/p[2]/r[1]",
            props! { litchi_ops::Key::wire("rStyle") => "Default Paragraph Font" },
        )
        .unwrap(),
    );
    assert_eq!(prop(&cleared, "/body/p[2]/r[1]", "rStyle"), None);

    assert_eq!(
        code(file.set(
            "/body/p[2]",
            props! { litchi_ops::Key::wire("style") => "Missing" }
        )),
        Code::NotFound
    );
    assert_eq!(
        code(file.set(
            "/body/p[2]",
            props! { litchi_ops::Key::wire("style") => "Heading1Char" }
        )),
        Code::InvalidValue
    );
    assert_eq!(
        code(file.set(
            "/body/p[2]/r[1]",
            props! { litchi_ops::Key::wire("rStyle") => "Heading1" }
        )),
        Code::InvalidValue
    );
    assert_eq!(
        code(file.set(
            "/body/p[2]/r[1]",
            props! { litchi_ops::Key::wire("style") => "Heading1" }
        )),
        Code::UnsupportedCapability
    );
}

#[test]
fn hyperlinks_are_read_set_added_and_removed() {
    let file = open("ole/doc/hyperlink.doc");
    assert_eq!(paths(&file, "hyperlink"), ["/body/p[1]/hyperlink[1]"]);
    let link = "/body/p[1]/hyperlink[1]";
    assert_eq!(text(&file, link), "Hyperlink text");
    assert_eq!(
        prop(&file, link, "url").as_deref(),
        Some("http://testuri.org/")
    );
    assert_eq!(prop(&file, link, "underline").as_deref(), Some("single"));
    assert_eq!(prop(&file, link, "color").as_deref(), Some("#000080"));

    let file = open("ole/doc/Lists.doc");
    let added = file
        .add(
            "/body/p[2]",
            NewNode::wire("hyperlink")
                .prop(litchi_ops::Key::wire("url"), "http://example.com/")
                .prop(litchi_ops::Key::wire("text"), "Example")
                .prop(litchi_ops::Key::wire("tooltip"), "Tip"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/body/p[2]/hyperlink[1]");
    let linked = reopen(&added.file);
    let link = "/body/p[2]/hyperlink[1]";
    assert_eq!(text(&linked, link), "Example");
    assert_eq!(
        prop(&linked, link, "url").as_deref(),
        Some("http://example.com/")
    );
    assert_eq!(prop(&linked, link, "tooltip").as_deref(), Some("Tip"));
    assert_eq!(prop(&linked, link, "underline").as_deref(), Some("single"));
    assert_eq!(prop(&linked, link, "color").as_deref(), Some("#0563C1"));
    // A second link before the first run is the paragraph's first.
    let first = linked
        .add(
            "/body/p[2]",
            NewNode::wire("hyperlink")
                .prop(litchi_ops::Key::wire("anchor"), "Top")
                .at(Placement::Start),
        )
        .unwrap();
    assert_eq!(first.path.to_string(), "/body/p[2]/hyperlink[1]");
    let both = reopen(&first.file);
    assert_eq!(count(&both, "/body/p[2] > hyperlink"), 2);
    assert_eq!(
        prop(&both, "/body/p[2]/hyperlink[1]", "anchor").as_deref(),
        Some("Top")
    );
    assert_eq!(text(&both, "/body/p[2]/hyperlink[1]"), "Top");

    let changed = reopen(
        &linked
            .set(
                link,
                props! { litchi_ops::Key::wire("url") => "http://example.org/", litchi_ops::Key::wire("text") => "Other" },
            )
            .unwrap(),
    );
    assert_eq!(
        prop(&changed, link, "url").as_deref(),
        Some("http://example.org/")
    );
    assert_eq!(prop(&changed, link, "tooltip").as_deref(), Some("Tip"));
    assert_eq!(text(&changed, link), "Other");
    let same = linked
        .set(link, props! { litchi_ops::Key::wire("text") => "Example" })
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), linked.to_bytes().unwrap());

    let removed = reopen(&changed.remove(link).unwrap());
    assert_eq!(count(&removed, "hyperlink"), 0);
    assert_eq!(text(&removed, "/body/p[2]"), text(&file, "/body/p[2]"));

    assert_eq!(
        code(
            file.add(
                "/body",
                NewNode::wire("hyperlink").prop(litchi_ops::Key::wire("url"), "x")
            )
            .map(|added| added.file)
        ),
        Code::UnsupportedType
    );
    assert_eq!(
        code(
            file.add(
                "/body/p[2]",
                NewNode::wire("hyperlink").prop(litchi_ops::Key::wire("text"), "x")
            )
            .map(|added| added.file)
        ),
        Code::InvalidArgument
    );
    assert_eq!(
        code(linked.set(link, props! { litchi_ops::Key::wire("bold") => true })),
        Code::UnsupportedCapability
    );
}

#[test]
fn bookmarks_fields_and_tables_of_contents_are_read() {
    let file = open("ole/doc/watermark.doc");
    assert_eq!(count(&file, "bookmark"), 8);
    assert_eq!(
        prop(&file, "/bookmark[1]", "name").as_deref(),
        Some("_Ref189041054")
    );
    assert_eq!(
        prop(&file, "/bookmark[@name=__RefHeading__8_476954814]", "name").as_deref(),
        Some("__RefHeading__8_476954814")
    );
    assert_eq!(
        prop(&file, "/field[1]", "fieldType").as_deref(),
        Some("toc")
    );
    assert_eq!(
        prop(&file, "/field[2]", "fieldType").as_deref(),
        Some("hyperlink")
    );
    assert_eq!(
        prop(&file, "/field[2]", "evaluated").as_deref(),
        Some("true")
    );
    // The cached hyperlink result starts with a stored manual line break.
    assert_eq!(text(&file, "/field[2]"), "\n1. TERM\t1");
    assert_eq!(count(&file, "toc"), 1);
    assert_eq!(
        prop(&file, "/toc[1]", "pageNumbers").as_deref(),
        Some("true")
    );
    // The TOC's text is its result without the nested instructions.
    assert!(text(&file, "/toc[1]").starts_with("\n1. TERM\t1"));
    assert!(!text(&file, "/toc[1]").contains("HYPERLINK"));
}

#[test]
fn bookmarks_are_added_renamed_and_removed() {
    let file = open("ole/doc/Lists.doc");
    let added = file
        .add(
            "/body/p[2]",
            NewNode::wire("bookmark")
                .prop(litchi_ops::Key::wire("name"), "Mark1")
                .prop(litchi_ops::Key::wire("text"), "document"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/bookmark[1]");
    let marked = reopen(&added.file);
    assert_eq!(
        prop(&marked, "/bookmark[@name=Mark1]", "name").as_deref(),
        Some("Mark1")
    );
    let body = file
        .add(
            "/body",
            NewNode::wire("bookmark")
                .prop(litchi_ops::Key::wire("name"), "Intro")
                .prop(litchi_ops::Key::wire("text"), "Introduction"),
        )
        .unwrap();
    let body = reopen(&body.file);
    assert_eq!(text(&body, "/body/p[41]"), "Introduction");
    assert_eq!(count(&body, "bookmark[name=Intro]"), 1);

    let renamed = reopen(
        &marked
            .set(
                "/bookmark[1]",
                props! { litchi_ops::Key::wire("name") => "Mark2" },
            )
            .unwrap(),
    );
    assert_eq!(paths(&renamed, "bookmark"), ["/bookmark[1]"]);
    assert_eq!(
        prop(&renamed, "/bookmark[1]", "name").as_deref(),
        Some("Mark2")
    );
    let removed = reopen(&renamed.remove("/bookmark[@name=Mark2]").unwrap());
    assert_eq!(count(&removed, "bookmark"), 0);
    assert_eq!(text(&removed, "/body/p[2]"), text(&file, "/body/p[2]"));

    assert_eq!(
        code(
            marked
                .add(
                    "/body/p[3]",
                    NewNode::wire("bookmark").prop(litchi_ops::Key::wire("name"), "mark1")
                )
                .map(|added| added.file)
        ),
        Code::InvalidValue
    );
    assert_eq!(
        code(
            file.add(
                "/body/p[2]",
                NewNode::wire("bookmark").prop(litchi_ops::Key::wire("name"), "bad name")
            )
            .map(|added| added.file)
        ),
        Code::InvalidValue
    );
}

#[test]
fn section_page_dimensions_must_round_to_at_least_144_twips() {
    let file = open("poi/test-data/document/Bug53453Section.doc");
    let path = "/section[1]";
    for key in ["pageWidth", "pageHeight"] {
        let set = |emu: i64| file.set(path, props! { litchi_ops::Key::wire(key) => emu });
        for emu in [317, 318, 144 * 635 - 318] {
            let error = set(emu).unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue, "{key} {emu}");
            assert_eq!(error.property_wire(), Some(key));
        }
        let saved = reopen(&set(144 * 635 - 317).unwrap());
        assert_eq!(prop(&saved, path, key).as_deref(), Some("7.2pt"));
    }
}

#[test]
fn extreme_section_margins_are_invalid_lengths() {
    let file = open("poi/test-data/document/Bug53453Section.doc");
    for key in ["marginTop", "marginBottom"] {
        for value in [i64::MIN, i64::MAX] {
            let error = file
                .set(
                    "/section[1]",
                    props! { litchi_ops::Key::wire(key) => value },
                )
                .unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue);
            assert_eq!(error.property_wire(), Some(key));
        }
    }
}

#[test]
fn sections_read_and_set_page_setup() {
    let file = open("poi/test-data/document/Bug53453Section.doc");
    assert_eq!(count(&file, "section"), 2);
    assert_eq!(
        prop(&file, "/section[2]", "type").as_deref(),
        Some("continuous")
    );
    assert_eq!(prop(&file, "/section[2]", "columns").as_deref(), Some("3"));
    assert_eq!(
        prop(&file, "/section[1]", "orientation").as_deref(),
        Some("portrait")
    );
    let set = reopen(
        &file
            .set(
                "/section[1]",
                props! {
                    litchi_ops::Key::wire("orientation") => "landscape",
                    litchi_ops::Key::wire("pageWidth") => "29.7cm",
                    litchi_ops::Key::wire("pageHeight") => "21cm",
                    litchi_ops::Key::wire("marginLeft") => "2cm",
                    litchi_ops::Key::wire("columns") => 2,
                    litchi_ops::Key::wire("titlePage") => true,
                    litchi_ops::Key::wire("pageStart") => 17,
                    litchi_ops::Key::wire("pageNumFmt") => "upperRoman",
                    litchi_ops::Key::wire("direction") => "rtl",
                    litchi_ops::Key::wire("rtlGutter") => true,
                    litchi_ops::Key::wire("columns.separator") => true,
                },
            )
            .unwrap(),
    );
    for (key, value) in [
        ("orientation", "landscape"),
        // 29.7cm, 21cm and 2cm round to whole twips, which print in points.
        ("pageWidth", "841.9pt"),
        ("pageHeight", "595.3pt"),
        ("marginLeft", "56.7pt"),
        ("columns", "2"),
        ("titlePage", "true"),
        ("pageStart", "17"),
        ("pageNumFmt", "upperRoman"),
        ("direction", "rtl"),
        ("rtlGutter", "true"),
        ("columns.separator", "true"),
    ] {
        assert_eq!(
            prop(&set, "/section[1]", key).as_deref(),
            Some(value),
            "{key}"
        );
    }
    assert_eq!(
        prop(&set, "/section[2]", "columns").as_deref(),
        Some("3"),
        "the other section is unchanged"
    );
    let same = file
        .set(
            "/section[2]",
            props! { litchi_ops::Key::wire("columns") => 3 },
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    let same = set
        .set(
            "/section[1]",
            props! { litchi_ops::Key::wire("pageStart") => 17 },
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), set.to_bytes().unwrap());
    let high = reopen(
        &set.set(
            "/section[1]",
            props! { litchi_ops::Key::wire("pageStart") => 32766 },
        )
        .unwrap(),
    );
    assert_eq!(
        prop(&high, "/section[1]", "pageStart").as_deref(),
        Some("32766")
    );
    for rejected in [32_767, 70_000, 2_147_483_646] {
        assert_eq!(
            code(set.set(
                "/section[1]",
                props! {
                    litchi_ops::Key::wire("pageStart") => rejected,
                    litchi_ops::Key::wire("rtlGutter") => false,
                }
            )),
            Code::InvalidValue
        );
    }
    let cleared = reopen(
        &high
            .set(
                "/section[1]",
                props! { litchi_ops::Key::wire("pageStart") => "off" },
            )
            .unwrap(),
    );
    assert!(prop(&cleared, "/section[1]", "pageStart").is_none());
    assert_eq!(
        prop(&cleared, "/section[1]", "pageNumFmt").as_deref(),
        Some("upperRoman")
    );
    assert_eq!(
        code(file.set(
            "/section[1]",
            props! { litchi_ops::Key::wire("pageNumFmt") => "bogus" }
        )),
        Code::InvalidValue
    );
    assert_eq!(
        code(file.set(
            "/section[1]",
            props! {
                litchi_ops::Key::wire("rtlGutter") => true,
                litchi_ops::Key::wire("pageStart") => -1,
            }
        )),
        Code::InvalidValue
    );
    assert!(prop(&file, "/section[1]", "rtlGutter").is_none());
    assert_eq!(
        code(file.set(
            "/section[1]",
            props! { litchi_ops::Key::wire("columns") => 0 }
        )),
        Code::InvalidValue
    );
}

#[test]
fn section_pagination_is_atomic_in_batches_and_transactions() {
    use litchi_ops::{BatchItem, BatchMode, Key, Props};

    let file = open("poi/test-data/document/Bug53453Section.doc");
    let path = "/section[1]";
    let pagination = Props::new()
        .with(Key::wire("pageStart"), 23)
        .with(Key::wire("pageNumFmt"), "lowerRoman");
    let item = |props| {
        let mut command = BatchItem::new("set");
        command.path = Some(path.into());
        command.props = Some(props);
        command
    };
    let batch = file
        .batch(&[item(pagination.clone())], BatchMode::Atomic)
        .unwrap()
        .into_file();
    let transaction = file
        .edit(|tx| {
            tx.set(path, pagination.clone())?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap()
        .into_file();
    for edited in [batch, transaction] {
        let edited = reopen(&edited);
        assert_eq!(prop(&edited, path, "pageStart").as_deref(), Some("23"));
        assert_eq!(
            prop(&edited, path, "pageNumFmt").as_deref(),
            Some("lowerRoman")
        );
    }
    let before = file.to_bytes().unwrap();
    let invalid = Props::new().with(Key::wire("pageStart"), -1);
    assert!(
        file.batch(
            &[item(pagination.clone()), item(invalid.clone())],
            BatchMode::Atomic
        )
        .is_err()
    );
    assert!(
        file.edit(|tx| {
            tx.set(path, pagination)?;
            tx.set(path, invalid)?;
            Ok::<_, litchi_ops::Error>(())
        })
        .is_err()
    );
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn tab_stops_are_read_added_set_and_removed() {
    let file = open("ole/doc/HeaderFooterUnicode.doc");
    assert_eq!(
        prop(&file, "/header[1]/p[1]/tab[1]", "pos").as_deref(),
        Some("4680")
    );
    assert_eq!(
        prop(&file, "/header[1]/p[1]/tab[2]", "val").as_deref(),
        Some("right")
    );

    let file = open("ole/doc/Lists.doc");
    let added = file
        .add(
            "/body/p[2]",
            NewNode::wire("tab")
                .prop(litchi_ops::Key::wire("pos"), 2880)
                .prop(litchi_ops::Key::wire("val"), "right")
                .prop(litchi_ops::Key::wire("leader"), "dot"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/body/p[2]/tab[1]");
    let second = added
        .file
        .add(
            "/body/p[2]",
            NewNode::wire("tab").prop(litchi_ops::Key::wire("pos"), 1440),
        )
        .unwrap();
    assert_eq!(second.path.to_string(), "/body/p[2]/tab[1]");
    let tabs = reopen(&second.file);
    assert_eq!(paths(&tabs, "/body/p[2] > tab").len(), 2);
    assert_eq!(
        prop(&tabs, "/body/p[2]/tab[2]", "pos").as_deref(),
        Some("2880")
    );
    assert_eq!(
        prop(&tabs, "/body/p[2]/tab[2]", "leader").as_deref(),
        Some("dot")
    );
    assert_eq!(
        prop(&tabs, "/body/p[2]/tab[1]", "val").as_deref(),
        Some("left")
    );

    let set = reopen(
        &tabs
            .set(
                "/body/p[2]/tab[1]",
                props! { litchi_ops::Key::wire("val") => "center", litchi_ops::Key::wire("pos") => 1000 },
            )
            .unwrap(),
    );
    assert_eq!(
        prop(&set, "/body/p[2]/tab[1]", "pos").as_deref(),
        Some("1000")
    );
    assert_eq!(
        prop(&set, "/body/p[2]/tab[1]", "val").as_deref(),
        Some("center")
    );
    let removed = reopen(&set.remove("/body/p[2]/tab[2]").unwrap());
    assert_eq!(paths(&removed, "/body/p[2] > tab"), ["/body/p[2]/tab[1]"]);
    assert_eq!(text(&removed, "/body/p[2]"), text(&file, "/body/p[2]"));

    assert_eq!(
        code(
            tabs.add(
                "/body/p[2]",
                NewNode::wire("tab").prop(litchi_ops::Key::wire("pos"), 2880)
            )
            .map(|added| added.file)
        ),
        Code::DuplicateName
    );
    assert_eq!(
        code(
            file.add(
                "/body/p[2]",
                NewNode::wire("tab").prop(litchi_ops::Key::wire("val"), "left")
            )
            .map(|added| added.file)
        ),
        Code::InvalidArgument
    );
}

#[test]
fn text_boxes_and_shapes_are_read() {
    use litchi_doc::writer::{FloatingPosition, Kind as DrawingKind, Shape as DrawingShape};
    let mut builder = litchi_doc::Builder::new();
    builder.add_paragraph("before").unwrap();
    builder
        .insert_floating_text_box(
            DrawingShape::new(DrawingKind::Rectangle, 3600, 1800).unwrap(),
            FloatingPosition::new(2500, 1200),
            "Boxed text",
        )
        .unwrap();
    builder.add_paragraph("after").unwrap();
    let mut bytes = std::io::Cursor::new(Vec::new());
    builder.build().unwrap().write_to(&mut bytes).unwrap();
    let file = open_bytes(bytes.into_inner()).unwrap();
    assert_eq!(paths(&file, "textbox"), ["/body/textbox[1]"]);
    assert_eq!(text(&file, "/body/textbox[1]"), "Boxed text");
    assert_eq!(
        prop(&file, "/body/textbox[1]", "width").as_deref(),
        Some("6.35cm")
    );
    assert_eq!(
        prop(&file, "/body/textbox[1]", "height").as_deref(),
        Some("90pt")
    );

    let file = open("ole/doc/FloatingPictures.doc");
    assert_eq!(count(&file, "shape"), 4);
    for (key, value) in [
        ("width", "75pt"),
        ("height", "56.25pt"),
        ("anchor.x", "153pt"),
        ("wrap", "square"),
        ("hRelative", "column"),
        ("vRelative", "paragraph"),
    ] {
        assert_eq!(
            prop(&file, "/body/shape[1]", key).as_deref(),
            Some(value),
            "{key}"
        );
    }
    assert_eq!(
        prop(&file, "/body/shape[2]", "behindDoc").as_deref(),
        Some("true")
    );
}

/// The parts and marks are reached by path and query; the generic views of
/// the root, the body and a paragraph list what they listed before.
#[test]
fn views_list_only_the_structural_children() {
    for name in [
        "ole/doc/Lists.doc",
        "ole/doc/watermark.doc",
        "ole/doc/hyperlink.doc",
    ] {
        let file = open(name);
        for path in ["/", "/body", "/body/p[1]"] {
            let node = file.get(path).unwrap();
            let view = node.view();
            for child in view.children() {
                let child = child.unwrap();
                assert!(
                    matches!(
                        child.view().kind().as_str(),
                        "body"
                            | "header"
                            | "footer"
                            | "footnote"
                            | "endnote"
                            | "comments"
                            | "paragraph"
                            | "table"
                            | "run"
                    ),
                    "{name} {path}: {}",
                    child.view().kind()
                );
            }
        }
    }
}

/// Over the corpus, every new kind is readable or a typed error, and setting
/// each body paragraph's own style is an exact no-op.
#[test]
fn the_corpus_reads_every_part_and_mark() {
    let mut opened = 0usize;
    for name in corpus() {
        let Ok(file) = open_bytes(fixture(&name)) else {
            continue;
        };
        opened += 1;
        for query in [
            "style",
            "abstractNum",
            "num",
            "level",
            "hyperlink",
            "bookmark",
            "field",
            "toc",
            "section",
            "tab",
            "textbox",
            "shape",
        ] {
            let Ok(matches) = file.query(query) else {
                continue;
            };
            for node in matches {
                let Ok(node) = node else {
                    break;
                };
                let view = node.view();
                let _ = view.format().map(Iterator::count);
                let _ = view.text();
                let _ = view.path().to_string();
            }
        }
        if let Ok(id) = file.get("/body/p[1]").map(|node| {
            node.view()
                .format()
                .ok()
                .and_then(|mut format| format.find(|prop| prop.key() == "styleId"))
                .map(|prop| prop.to_string())
        }) && let Some(id) = id
            && let Ok(same) = file.set(
                "/body/p[1]",
                props! { litchi_ops::Key::wire("styleId") => id.as_str() },
            )
        {
            assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap(), "{name}");
        }
    }
    assert!(opened > 40, "{opened}");
}

#[test]
#[ignore = "writes LibreOffice probe files to DOC_WRITE_DIR"]
fn libreoffice_probe_files() {
    let dir = std::env::var("DOC_WRITE_DIR").unwrap();
    let write = |name: &str, file: &File| {
        std::fs::write(format!("{dir}/{name}.doc"), file.to_bytes().unwrap()).unwrap();
    };
    let equation = open("ole/doc/equation.doc");
    let linked = equation
        .add(
            "/body/p[1]",
            NewNode::wire("hyperlink")
                .prop(litchi_ops::Key::wire("url"), "http://example.com/")
                .prop(litchi_ops::Key::wire("text"), "probe"),
        )
        .unwrap()
        .file;
    write("equation-link", &linked);
    let toc = open("ole/doc/watermark.doc");
    let first = paths(&toc, "hyperlink").remove(0);
    let retitled = match toc.set(
        first.as_str(),
        props! { litchi_ops::Key::wire("text") => "Retitled entry" },
    ) {
        Ok(file) => file,
        Err(error) => {
            let mut source: Option<&dyn std::error::Error> = Some(&error);
            while let Some(current) = source {
                println!("error: {current}");
                source = current.source();
            }
            toc.clone()
        },
    };
    println!("{first} -> {}", text(&reopen(&retitled), first.as_str()));
    write("toc-retitled", &retitled);
    let lists = open("ole/doc/Lists.doc");
    let edited = lists
        .set("/body/p[2]", props! { litchi_ops::Key::wire("style") => "ListParagraph" })
        .unwrap()
        .add(
            "/body/p[2]",
            NewNode::wire("tab")
                .prop(litchi_ops::Key::wire("pos"), 4320)
                .prop(litchi_ops::Key::wire("val"), "right")
                .prop(litchi_ops::Key::wire("leader"), "dot"),
        )
        .unwrap()
        .file
        .add(
            "/body/p[2]",
            NewNode::wire("bookmark")
                .prop(litchi_ops::Key::wire("name"), "Probe")
                .prop(litchi_ops::Key::wire("text"), "different"),
        )
        .unwrap()
        .file
        .set(
            "/section[1]",
            props! { litchi_ops::Key::wire("marginLeft") => "1in", litchi_ops::Key::wire("columns") => 2 },
        )
        .unwrap();
    write("lists-edited", &edited);
}

#[test]
fn section_and_character_edits_in_either_order_keep_the_final_pages_in_bounds() {
    use litchi_ops::{BatchItem, BatchMode, Key, Props};
    for name in [
        "ole/doc/NoHeadFoot.doc",
        "ole/doc/HeaderFooterUnicode.doc",
        "microsoft-office/word/word-glossary.dot",
    ] {
        let source = open(name);
        for path in ["/body/p[1]", "/body/p[1]/r[1]"] {
            for section_first in [false, true] {
                let mut title = BatchItem::new("set");
                title.path = Some("/section[1]".into());
                title.props = Some(Props::new().with(Key::wire("titlePage"), true));
                let mut bold = BatchItem::new("set");
                bold.path = Some(path.into());
                bold.props = Some(Props::new().with(Key::wire("bold"), true));
                let mut edits = [title, bold];
                if !section_first {
                    edits.reverse();
                }
                let file = source.batch(&edits, BatchMode::Atomic).unwrap().into_file();
                let bytes = file.to_bytes().unwrap();
                let doc = litchi_doc::Package::from_bytes(&bytes).unwrap().document();
                assert_eq!(
                    doc.fib().word_document_size().unwrap() as usize,
                    doc.word_document().len(),
                    "{name} {path}"
                );
                let visible = reopen(&file);
                assert_eq!(
                    prop(&visible, "/body/p[1]/r[1]", "bold").as_deref(),
                    Some("true")
                );
                assert_eq!(
                    prop(&visible, "/section[1]", "titlePage").as_deref(),
                    Some("true")
                );
            }
        }
    }
}

#[test]
fn an_earlier_character_edit_cannot_admit_excluded_section_or_paragraph_bytes() {
    use litchi_core::Position;
    use litchi_doc::body_text::{CharacterProperty, SectionValue, TextTarget};
    use litchi_ops::Key;
    // The first file excludes its PAPX page. Its SEPX pointer is absent.
    let mut pap = fixture("ole/doc/NoHeadFoot.doc");
    pap[576..580].copy_from_slice(&3072u32.to_le_bytes());
    pap[13733..13737].copy_from_slice(&u32::MAX.to_le_bytes());
    // The second file's unselected SEPX starts at cbMac, after the
    // selected section's still-valid page setup.
    let mut sepx = fixture("poi/test-data/document/Bug53453Section.doc");
    sepx[576..580].copy_from_slice(&3636u32.to_le_bytes());
    sepx[4148..4167].copy_from_slice(&[
        17, 0, 0x1c, 0x50, 27, 0, 0x11, 0x30, 1, 0x0e, 0x30, 2, 0x19, 0x30, 1, 0x0b, 0x50, 1, 0,
    ]);
    for input in [pap, sepx] {
        let package = litchi_doc::Package::from_bytes(&input).unwrap();
        let source = open_bytes(input.clone()).unwrap();
        for first in [false, true] {
            let mut edit = package.edit().unwrap();
            let index = Position::new(0);
            if first {
                edit.set_character_property(
                    TextTarget::body_paragraph(index),
                    CharacterProperty::Bold,
                    true,
                )
                .unwrap();
            }
            assert!(
                edit.set_section_values(index, &[SectionValue::RightToLeft(true)])
                    .is_err()
            );
            let err = source
                .edit(|tx| {
                    if first {
                        tx.set("/body/p[1]", props! {Key::wire("bold")=>true})?;
                    }
                    tx.set("/section[1]", props! {Key::wire("direction")=>"rtl"})?;
                    Ok::<_, litchi_ops::Error>(())
                })
                .unwrap_err();
            assert_eq!(err.code(), Code::CorruptFile);
            assert!(source.to_bytes().unwrap() == input);
        }
    }
}
