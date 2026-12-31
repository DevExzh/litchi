use super::{fixture, open_owner, property};
use litchi_ops::{Code, Key, NewNode, props};

#[test]
fn typed_cells_with_hyperlinks() {
    let bytes = fixture();
    let source = open_owner(&bytes, true);
    let edit = source
        .edit(|tx| {
            tx.add(
                "/Data",
                NewNode::wire("cell")
                    .prop(Key::wire("link"), "https://example.org/")
                    .prop(Key::wire("ref"), "C1")
                    .prop(Key::wire("value"), "001")
                    .prop(Key::wire("type"), "str")
                    .prop(Key::wire("tooltip"), "Info")
                    .prop(Key::wire("display"), "Visit"),
            )?;
            for (at, kind, value) in [
                ("D1", "bool", "yes"),
                ("E1", "err", "#N/A"),
                ("F1", "date", "2024-02-29"),
                ("G1", "num", "2.5"),
            ] {
                tx.add(
                    "/Data",
                    NewNode::wire("cell")
                        .prop(Key::wire("ref"), at)
                        .prop(Key::wire("type"), kind)
                        .prop(Key::wire("value"), value),
                )?;
            }
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    let saved = edit.file().to_bytes().unwrap();
    let file = open_owner(&saved, false);
    for (at, kind) in [
        ("C1", "SharedString"),
        ("D1", "Boolean"),
        ("E1", "Error"),
        ("F1", "Date"),
        ("G1", "Number"),
    ] {
        assert_eq!(
            property(&file, &format!("/Data/{at}"), "type").as_deref(),
            Some(kind)
        );
    }
    assert_eq!(
        property(&file, "/Data/C1", "tooltip").as_deref(),
        Some("Info")
    );
    assert_eq!(
        property(&file, "/Data/hyperlink[1]", "display").as_deref(),
        Some("Visit")
    );
    let same = file
        .set(
            "/Data/C1",
            props! {Key::wire("display")=>"Visit",Key::wire("tooltip")=>"Info"},
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), saved);
    let alias = file
        .set(
            "/Data/C1",
            props! {Key::wire("screentip")=>"Tip",Key::wire("url")=>"#Data!A1"},
        )
        .unwrap();
    assert_eq!(
        property(&alias, "/Data/C1", "tooltip").as_deref(),
        Some("Tip")
    );
    let cleared = alias
        .set("/Data/C1", props! {Key::wire("link")=>"none"})
        .unwrap();
    assert_eq!(property(&cleared, "/Data/C1", "link"), None);
    let changed = file
        .set("/Data/C1", props! {Key::wire("display")=>"Next"})
        .unwrap();
    assert_eq!(
        property(&changed, "/Data/hyperlink[1]", "display").as_deref(),
        Some("Next")
    );
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
    let e = file
        .add(
            "/Data",
            NewNode::wire("cell")
                .prop(Key::wire("value"), "x")
                .prop(Key::wire("TooLTip"), "none"),
        )
        .unwrap_err();
    assert_eq!(e.code(), Code::UnsupportedProperty);
    assert_eq!(e.property_wire(), Some("TooLTip"));
}

#[test]
fn array_properties_follow_the_biff_owner() {
    let mut builder = litchi_xls::Builder::new();
    let tab = builder.add_worksheet("Data").unwrap();
    builder
        .write_array_formula(
            tab,
            litchi_xls::formula_metadata::Range::try_new(1, 1, 2, 2).unwrap(),
            "A1+5",
        )
        .unwrap();
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    for eager in [false, true] {
        let file = open_owner(&bytes, eager);
        for at in ["/Data/B2", "/Data/C3"] {
            assert_eq!(property(&file, at, "arrayformula").as_deref(), Some("true"));
            assert_eq!(property(&file, at, "arrayref").as_deref(), Some("B2:C3"));
            assert_eq!(property(&file, at, "evaluated").as_deref(), Some("false"));
        }
        assert_eq!(file.query("cell[arrayformula=true]").unwrap().count(), 4);
    }
}

#[test]
fn multi_cell_link_refusals_name_the_input_key() {
    let book = open_owner(&fixture(), true);
    for key in ["LiNk", "TooLtip", "UrL", "ScReEnTiP", "DisPLay"] {
        let err = book
            .set(
                "/Data/A1:B1",
                props! {Key::wire("font.bold")=>true,Key::wire(key)=>"Name"},
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some(key));
    }
}

#[test]
fn explicit_rich_text_keeps_one_default_run() {
    let file = open_owner(&fixture(), true);
    for kind in ["rich", "richtext"] {
        let added = file
            .add(
                "/Data",
                NewNode::wire("cell")
                    .prop(Key::wire("ref"), "D2")
                    .prop(Key::wire("type"), kind)
                    .prop(Key::wire("value"), "Text"),
            )
            .unwrap();
        let reopened = open_owner(&added.file.to_bytes().unwrap(), true);
        assert!(property(&reopened, "/Data/D2", "runs").is_some());
    }
}

#[test]
fn file_targets_name_the_link_and_malformed_targets_stay_invalid() {
    let book = open_owner(&fixture(), true);
    for (value, code) in [
        ("../Budget.xls", Code::UnsupportedProperty),
        ("../Budget.xls#Data!A1", Code::UnsupportedProperty),
        ("C:Budget.xls", Code::UnsupportedProperty),
        (r"C:\Data\Budget.xls", Code::UnsupportedProperty),
        ("https://", Code::InvalidValue),
        ("javascript:bad", Code::InvalidValue),
    ] {
        let err = book
            .add(
                "/Data",
                NewNode::wire("cell")
                    .prop(Key::wire("value"), "keep")
                    .prop(Key::wire("DiSpLaY"), "show")
                    .prop(Key::wire("UrL"), value),
            )
            .unwrap_err();
        assert_eq!(err.code(), code);
        assert_eq!(err.property_wire(), Some("UrL"));
    }
}

#[test]
fn link_display_is_visible_and_round_trips() {
    let book = open_owner(&fixture(), true);
    let linked = NewNode::wire("cell")
        .prop(Key::wire("ref"), "C2")
        .prop(Key::wire("link"), "https://example.org/home")
        .prop(Key::wire("display"), "Visit");
    for (node, visible) in [
        (linked.clone(), "Visit"),
        (linked.prop(Key::wire("value"), "001"), "001"),
    ] {
        let file = book.add("/Data", node).unwrap().file;
        let at = "/Data/C2";
        let display = property(&file, at, "display").unwrap();
        assert_eq!(display, visible);
        let same = file
            .set(at, props! {Key::wire("display")=>display})
            .unwrap();
        assert!(same.to_bytes().unwrap() == file.to_bytes().unwrap());
        let changed = file.set(at, props! {Key::wire("display")=>"Next"}).unwrap();
        assert_eq!(property(&changed, at, "display").as_deref(), Some("Next"));
    }
}

#[test]
fn empty_visible_value_keeps_the_hyperlink_label() {
    let file = open_owner(&fixture(), true)
        .add(
            "/Data",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "D1")
                .prop(Key::wire("value"), "")
                .prop(Key::wire("link"), "https://example.org/")
                .prop(Key::wire("display"), "Visit"),
        )
        .unwrap()
        .file;
    let text = property(&file, "/Data/D1", "display").unwrap();
    assert_eq!(text, "");
    let same = file
        .set("/Data/D1", props! {Key::wire("Display")=>text})
        .unwrap();
    assert!(same.to_bytes().unwrap() == file.to_bytes().unwrap());
    for p in [
        props! {Key::wire("display")=>"",Key::wire("tooltip")=>"Jump"},
        props! {Key::wire("tooltip")=>"Jump",Key::wire("display")=>""},
    ] {
        let edit = file.set("/Data/D1", p).unwrap();
        assert_eq!(
            property(&edit, "/Data/hyperlink[1]", "display").as_deref(),
            Some("Visit")
        );
        assert_eq!(
            property(&edit, "/Data/D1", "tooltip").as_deref(),
            Some("Jump")
        );
    }
}

#[test]
fn qualified_cell_link_uses_the_same_internal_target_spelling() {
    let file = open_owner(&fixture(), true);
    let added = file
        .add(
            "/Data",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "A2")
                .prop(Key::wire("link"), "Data!A1")
                .prop(Key::wire("value"), "Go"),
        )
        .unwrap()
        .file;
    assert_eq!(
        property(&added, "/Data/A2", "link").as_deref(),
        Some("#Data!A1")
    );
    let same = added
        .set("/Data/A2", props! {Key::wire("UrL")=>"Data!A1"})
        .unwrap();
    assert!(same.to_bytes().unwrap() == added.to_bytes().unwrap());
}
