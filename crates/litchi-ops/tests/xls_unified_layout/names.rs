use super::{fixture, open_owner, property};
use litchi_ops::{Code, Key, NewNode, props};

#[test]
fn comments_follow_the_name_record() {
    let bytes = fixture();
    for eager in [false, true] {
        let book = open_owner(&bytes, eager);
        let name = NewNode::wire("namedrange")
            .prop(Key::wire("name"), "Budget")
            .prop(Key::wire("ref"), "Data!$A$1")
            .prop(Key::wire("comment"), "first");
        let added = book.add("/", name).unwrap();
        let path = "/namedrange[1]";
        let saved = added.file.to_bytes().unwrap();
        assert_eq!(
            property(&added.file, path, "comment").as_deref(),
            Some("first")
        );
        let unchanged = added
            .file
            .set(
                path,
                props! {Key::wire("comment")=>"first", Key::wire("scope")=>"workbook"},
            )
            .unwrap();
        assert_eq!(unchanged.to_bytes().unwrap(), saved);
        let edited=added.file.edit(|tx|{
            tx.set(path,props!{Key::wire("comment")=>"Café 計画",Key::wire("scope")=>"Data",Key::wire("name")=>"Costs"})?;
            tx.set(path,props!{Key::wire("name")=>"Costs_Net"})?;
            Ok::<_,litchi_ops::Error>(())
        }).unwrap();
        let reopened = litchi_ops::open_bytes(edited.file().to_bytes().unwrap()).unwrap();
        assert_eq!(property(&reopened, path, "scope").as_deref(), Some("Data"));
        assert_eq!(
            property(&reopened, "/namedrange[Costs_Net]", "comment").as_deref(),
            Some("Café 計画")
        );
        assert_eq!(
            edited
                .patch()
                .inverse()
                .apply(edited.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            saved
        );
        let cleared = reopened
            .set(
                path,
                props! {Key::wire("scope")=>"workbook",Key::wire("comment")=>""},
            )
            .unwrap();
        assert_eq!(
            property(&cleared, path, "scope").as_deref(),
            Some("workbook")
        );
        assert_eq!(property(&cleared, path, "comment"), None);
        let removed = reopened.remove(path).unwrap();
        assert!(removed.get(path).is_err());
        let invalid = "x".repeat(256);
        assert_eq!(
            reopened
                .set(path, props! {Key::wire("comment")=>invalid})
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn existing_comment_record_renames_and_clears() {
    let data = include_bytes!("../../../../test-data/poi/test-data/spreadsheet/53109.xls");
    let book = open_owner(data, true);
    let path = "/namedrange[Test2]";
    let comment = property(&book, path, "comment");
    assert_eq!(comment.as_deref(), Some("あいうえおかきくけこ"));
    let changed = book
        .set(path, props! {Key::wire("name")=>"Renamed"})
        .unwrap();
    let reopened = litchi_ops::open_bytes(changed.to_bytes().unwrap()).unwrap();
    assert_eq!(
        property(&reopened, "/namedrange[Renamed]", "comment"),
        comment
    );
}

#[test]
fn moving_scope_checks_the_final_spelling_and_preserves_other_comments() {
    let source = open_owner(&fixture(), true);
    let item = NewNode::wire("namedrange")
        .prop(Key::wire("name"), "TodayValue")
        .prop(Key::wire("ref"), "TODAY()");
    let global = source
        .add("/", item.clone().prop(Key::wire("comment"), "global"))
        .unwrap();
    let both = global
        .file
        .add(
            "/",
            item.prop(Key::wire("scope"), "Data")
                .prop(Key::wire("comment"), "local"),
        )
        .unwrap();
    let path = "/namedrange[2]";
    assert_eq!(
        property(&both.file, path, "volatile").as_deref(),
        Some("true")
    );
    assert!(
        both.file
            .set(path, props! {Key::wire("scope")=>"workbook"})
            .is_err()
    );
    let updated = both
        .file
        .set(
            path,
            props! {Key::wire("scope")=>"workbook",Key::wire("name")=>"OtherValue"},
        )
        .unwrap();
    let result = updated.remove("/namedrange[1]").unwrap();
    assert_eq!(
        property(&result, "/namedrange[1]", "comment").as_deref(),
        Some("local")
    );
}

#[test]
fn scope_preserves_an_existing_reference_unless_ref_is_supplied() {
    let mut builder = litchi_xls::Builder::new();
    builder.add_worksheet("Data").unwrap();
    builder.add_worksheet("Other").unwrap();
    let book = open_owner(&builder.build().unwrap().to_bytes().unwrap(), true);
    let local = book
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Sales")
                .prop(Key::wire("scope"), "Data")
                .prop(Key::wire("ref"), "$A$1"),
        )
        .unwrap();
    let path = "/namedrange[1]";
    let original = property(&local.file, path, "ref").unwrap();
    assert!(original.contains("Data"));
    let moved = local
        .file
        .set(path, props! {Key::wire("scope") => "Other"})
        .unwrap();
    assert_eq!(property(&moved, path, "ref"), Some(original));
    let new = local
        .file
        .set(
            path,
            props! {Key::wire("ref") => "$A$1", Key::wire("scope") => "Other"},
        )
        .unwrap();
    assert!(property(&new, path, "ref").unwrap().contains("Other"));
}

#[test]
fn missing_scope_preserves_wire_spelling() {
    let file = open_owner(&fixture(), true);
    let node = NewNode::wire("namedrange")
        .prop(Key::wire("name"), "Budget")
        .prop(Key::wire("ref"), "Data!$B$3");
    let err = file
        .add("/", node.clone().prop(Key::wire("ScOpE"), "Gone"))
        .unwrap_err();
    assert_eq!(err.property_wire(), Some("ScOpE"));
    let added = file.add("/", node).unwrap();
    let err = added
        .file
        .set(&added.path, props! {Key::wire("ScOpE")=>"Gone"})
        .unwrap_err();
    assert_eq!(err.property_wire(), Some("ScOpE"));
}

#[test]
fn local_workbook_scope_is_not_the_global_token() {
    for tab in ["Workbook", "workbook"] {
        let file = open_owner(&fixture(), true);
        let local = file
            .add(
                "/",
                NewNode::wire("namedrange")
                    .prop(Key::wire("name"), "Budget")
                    .prop(Key::wire("ref"), "Data!$B$3")
                    .prop(Key::wire("scope"), "Data"),
            )
            .unwrap();
        let file = local
            .file
            .set("/Data", props! {Key::wire("name")=>tab})
            .unwrap();
        let path = "/namedrange[Budget]";
        let scope = property(&file, path, "scope").unwrap();
        let same = file.set(path, props! {Key::wire("scope")=>scope}).unwrap();
        assert!(file.to_bytes().unwrap() == same.to_bytes().unwrap());
        let global = file
            .set(path, props! {Key::wire("scope")=>"workbook"})
            .unwrap();
        assert_eq!(
            property(&global, path, "scope").as_deref(),
            Some("workbook")
        );
        let local = global
            .set(path, props! {Key::wire("scope")=>format!("'{tab}'")})
            .unwrap();
        assert_ne!(
            property(&local, path, "scope"),
            property(&global, path, "scope")
        );
    }
}

#[test]
fn ancillary_formula_refusal_identifies_the_reference() {
    let file = open_owner(
        include_bytes!("../../../../test-data/poi/test-data/spreadsheet/testNames.xls"),
        true,
    );
    for (key, val) in [("CoMmEnT", "verified"), ("ScOpE", "Sheet1")] {
        let path = "/namedrange[n_array]";
        for p in [
            props! {Key::wire("ReF")=>"7",Key::wire(key)=>val},
            props! {Key::wire(key)=>val,Key::wire("ReF")=>"7"},
        ] {
            let err = file.set(path, p).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some("ReF"));
        }
    }
}

#[test]
fn internal_links_follow_renamed_names_and_block_removal() {
    let file = open_owner(&fixture(), true);
    let name = file
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Budget")
                .prop(Key::wire("ref"), "Data!$B$3"),
        )
        .unwrap();
    let book = name
        .file
        .add(
            "/Data",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "A2")
                .prop(Key::wire("value"), "Go")
                .prop(Key::wire("link"), "#budget")
                .prop(Key::wire("tooltip"), "Total"),
        )
        .unwrap()
        .file;
    let path = "/namedrange[Budget]";
    assert!(book.remove(path).is_err());
    let result = book
        .edit(|tx| {
            tx.set(
                path,
                props! {Key::wire("name")=>"Budget_Net",Key::wire("comment")=>"plan"},
            )?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    let reopened = open_owner(&result.file().to_bytes().unwrap(), false);
    assert_eq!(
        property(&reopened, "/Data/A2", "link").as_deref(),
        Some("#Budget_Net")
    );
    assert_eq!(
        property(&reopened, "/Data/A2", "tooltip").as_deref(),
        Some("Total")
    );
    assert!(reopened.remove("/namedrange[Budget_Net]").is_err());
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        book.to_bytes().unwrap()
    );
}

#[test]
fn scoped_link_edits_preserve_other_destinations() {
    let mut b = litchi_xls::Builder::new();
    b.add_worksheet("A B").unwrap();
    b.add_worksheet("Other").unwrap();
    let mut book = open_owner(&b.build().unwrap().to_bytes().unwrap(), true)
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Sales")
                .prop(Key::wire("scope"), "A B")
                .prop(Key::wire("ref"), "$A$1"),
        )
        .unwrap()
        .file;
    for (tab, at, url) in [
        ("/sheet[1]", "A1", "#'A B'!Sales"),
        ("/Other", "C2", "#'A B'!Sales"),
        ("/Other", "C3", "https://example.org/#Sales"),
    ] {
        book = book
            .add(
                tab,
                NewNode::wire("cell")
                    .prop(Key::wire("ref"), at)
                    .prop(Key::wire("value"), "Go")
                    .prop(Key::wire("link"), url),
            )
            .unwrap()
            .file;
    }
    let err = book
        .set(
            "/namedrange[1]",
            props! {Key::wire("ScOpE")=>"Other",Key::wire("comment")=>"note"},
        )
        .unwrap_err();
    assert_eq!(err.property_wire(), Some("ScOpE"));
    for new in ["Earnings", "Net"] {
        book = book
            .set("/namedrange[1]", props! {Key::wire("name")=>new})
            .unwrap();
        let reopened = open_owner(&book.to_bytes().unwrap(), false);
        for at in ["/sheet[1]/A1", "/Other/C2"] {
            assert_eq!(
                property(&reopened, at, "link"),
                Some(format!("#'A B'!{new}"))
            );
        }
        assert_eq!(
            property(&reopened, "/Other/C3", "link").as_deref(),
            Some("https://example.org/#Sales")
        );
    }
}

fn two_sheets() -> litchi_ops::File {
    let mut builder = litchi_xls::Builder::new();
    builder.add_worksheet("Data").unwrap();
    builder.add_worksheet("Other").unwrap();
    litchi_ops::open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap()
}

fn link(book: &litchi_ops::File, tab: &str, at: &str, target: &str) -> litchi_ops::File {
    book.add(
        tab,
        NewNode::wire("cell")
            .prop(Key::wire("ref"), at)
            .prop(Key::wire("link"), target)
            .prop(Key::wire("tooltip"), "Jump")
            .prop(Key::wire("value"), "Go"),
    )
    .unwrap()
    .file
}

#[test]
fn sheet_and_name_renames_keep_qualified_links() {
    let mut book = two_sheets()
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Budget")
                .prop(Key::wire("scope"), "Data")
                .prop(Key::wire("ref"), "$B$3"),
        )
        .unwrap()
        .file;
    for tab in ["/Data", "/Other"] {
        book = link(&book, tab, "A1", "#Data!Budget");
        book = link(&book, tab, "A2", "#'Data'!$B$3");
        book = link(&book, tab, "A3", "https://example.org/#Data!Budget");
    }
    for (new, qualified) in [
        ("Renamed", "Renamed"),
        ("O'Brien", "'O''Brien'"),
        ("Q1 24", "'Q1 24'"),
        ("A!B", "'A!B'"),
        ("日本語", "日本語"),
    ] {
        let edited = book
            .edit(|tx| {
                tx.set("/Data", props! {Key::wire("name")=>new})?;
                tx.set("/namedrange[1]", props! {Key::wire("name")=>"Adjusted"})?;
                Ok::<_, litchi_ops::Error>(())
            })
            .unwrap();
        let file = edited.file();
        for tab in ["/sheet[1]", "/Other"] {
            assert_eq!(
                property(file, &format!("{tab}/A1"), "link"),
                Some(format!("#{qualified}!Adjusted"))
            );
            let quoted = new.replace('\'', "''");
            assert_eq!(
                property(file, &format!("{tab}/A2"), "link"),
                Some(format!("#'{quoted}'!$B$3"))
            );
            assert_eq!(
                property(file, &format!("{tab}/A3"), "link").as_deref(),
                Some("https://example.org/#Data!Budget")
            );
            assert_eq!(
                property(file, &format!("{tab}/A1"), "tooltip").as_deref(),
                Some("Jump")
            );
        }
        assert!(file.remove("/namedrange[1]").is_err());
        assert_eq!(
            edited
                .patch()
                .inverse()
                .apply(file)
                .unwrap()
                .to_bytes()
                .unwrap(),
            book.to_bytes().unwrap()
        );
        let moved = file
            .move_to("/sheet[1]", litchi_ops::Placement::End)
            .unwrap();
        assert_eq!(
            property(&moved, "/Other/A1", "link"),
            Some(format!("#{qualified}!Adjusted"))
        );
        assert_eq!(
            property(&moved, "/namedrange[1]", "scope").as_deref(),
            Some(new)
        );
    }
}

#[test]
fn sheet_removal_keeps_surviving_links() {
    let book = link(&two_sheets(), "/Other", "A1", "#'Data'!A1");
    let removed = book.remove("/Data").unwrap();
    assert_eq!(
        property(&removed, "/Other/A1", "link").as_deref(),
        Some("#'Data'!A1")
    );
    book.remove("/Other").unwrap();
    link(&two_sheets(), "/Data", "A1", "#Data!A1")
        .remove("/Data")
        .unwrap();
}

#[test]
fn sheet_removal_reindexes_names_and_keeps_only_reachable_locals() {
    let mut book = two_sheets();
    for (name, scope) in [
        ("Unused", "Data"),
        ("Kept", "Data"),
        ("GlobalValue", "workbook"),
    ] {
        book = book
            .add(
                "/",
                NewNode::wire("namedrange")
                    .prop(Key::wire("name"), name)
                    .prop(Key::wire("scope"), scope)
                    .prop(Key::wire("ref"), "Data!$A$1")
                    .prop(Key::wire("comment"), name),
            )
            .unwrap()
            .file;
    }
    for (path, formula) in [
        ("/Data/B1", "Unused+1"),
        ("/Other/A1", "Data!A1"),
        ("/Other/A2", "Data!Kept+GlobalValue"),
    ] {
        book = book
            .set(path, props! {Key::wire("formula")=>formula})
            .unwrap();
    }
    let bytes = book.to_bytes().unwrap();
    let commit = book.edit(|tx| tx.remove("/Data")).unwrap();
    let output = commit.file().to_bytes().unwrap();
    let saved = litchi_ops::open_bytes(output.clone()).unwrap();
    assert_eq!(saved.query("namedrange").unwrap().count(), 2);
    assert_eq!(
        property(&saved, "/Other/A1", "formula").as_deref(),
        Some("#REF!A1")
    );
    assert_eq!(
        property(&saved, "/Other/A2", "formula").as_deref(),
        Some("Kept+GlobalValue")
    );
    for name in ["Kept", "GlobalValue"] {
        let path = format!("/namedrange[{name}]");
        assert_eq!(
            property(&saved, &path, "scope").as_deref(),
            Some("workbook")
        );
        assert_eq!(property(&saved, &path, "ref").as_deref(), Some("#REF!$A$1"));
        assert_eq!(property(&saved, &path, "comment").as_deref(), Some(name));
    }
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
    for mode in [
        litchi_ops::BatchMode::Atomic,
        litchi_ops::BatchMode::BestEffort,
    ] {
        let mut item = litchi_ops::BatchItem::new("remove");
        item.path = Some("/Data".into());
        assert_eq!(
            book.batch(vec![item], mode)
                .unwrap()
                .file()
                .to_bytes()
                .unwrap(),
            output
        );
    }
}

#[test]
fn sheet_removal_uses_an_existing_workbook_name_on_collision() {
    let mut book = two_sheets();
    for (name, scope, value) in [("Rate", "Data", "10"), ("rate", "workbook", "17")] {
        book = book
            .add(
                "/",
                NewNode::wire("namedrange")
                    .prop(Key::wire("name"), name)
                    .prop(Key::wire("scope"), scope)
                    .prop(Key::wire("ref"), value),
            )
            .unwrap()
            .file;
    }
    let book = book
        .set("/Other/A1", props! { Key::wire("formula")=>"Data!Rate+1" })
        .unwrap();
    let removed = book.remove("/Data").unwrap();
    assert_eq!(removed.query("namedrange").unwrap().count(), 1);
    assert_eq!(
        property(&removed, "/namedrange[1]", "ref").as_deref(),
        Some("17")
    );
    assert_eq!(
        property(&removed, "/Other/A1", "formula").as_deref(),
        Some("rate+1")
    );
}

#[test]
fn qualified_link_resolves_local_before_global() {
    let mut book = two_sheets();
    for scope in ["workbook", "Data"] {
        book = book
            .add(
                "/",
                NewNode::wire("namedrange")
                    .prop(Key::wire("name"), "Budget")
                    .prop(Key::wire("scope"), scope)
                    .prop(Key::wire("ref"), "Data!$A$1"),
            )
            .unwrap()
            .file;
    }
    let book = link(&book, "/Other", "A1", "#Data!Budget");
    book.remove("/namedrange[1]").unwrap();
    let book = link(&book, "/Other", "A2", "#Other!Budget");
    let global = book
        .set(
            "/namedrange[1]",
            props! {Key::wire("name")=>"GeneralBudget"},
        )
        .unwrap();
    assert_eq!(
        property(&global, "/Other/A1", "link").as_deref(),
        Some("#Data!Budget")
    );
    assert_eq!(
        property(&global, "/Other/A2", "link").as_deref(),
        Some("#Other!GeneralBudget")
    );
    let local = book
        .set("/namedrange[2]", props! {Key::wire("name")=>"LocalBudget"})
        .unwrap();
    assert_eq!(
        property(&local, "/Other/A1", "link").as_deref(),
        Some("#Data!LocalBudget")
    );
    assert!(book.remove("/namedrange[2]").is_err());
    assert!(book.remove("/namedrange[1]").is_err());
}

#[test]
fn quoted_scope_decodes_doubled_apostrophes() {
    let book = two_sheets()
        .set("/Data", props! {Key::wire("name")=>"O'Brien"})
        .unwrap();
    let added = book
        .add(
            "/",
            NewNode::wire("namedrange")
                .prop(Key::wire("name"), "Budget")
                .prop(Key::wire("scope"), "'O''Brien'")
                .prop(Key::wire("ref"), "$A$1"),
        )
        .unwrap()
        .file;
    assert_eq!(
        property(&added, "/namedrange[1]", "scope").as_deref(),
        Some("O'Brien")
    );
    let same = added
        .set("/namedrange[1]", props! {Key::wire("scope")=>"'O''Brien'"})
        .unwrap();
    assert!(same.to_bytes().unwrap() == added.to_bytes().unwrap());
}

fn defined(label: &str, scope: &str) -> NewNode<'static> {
    NewNode::wire("namedrange")
        .prop(Key::wire("NaMe"), label.to_owned())
        .prop(Key::wire("scope"), scope.to_owned())
        .prop(Key::wire("ref"), "Data!$A$1")
}

#[test]
fn renaming_either_binding_cannot_redirect_a_link() {
    let file = two_sheets()
        .add("/", defined("Budget", "workbook"))
        .unwrap()
        .file
        .add("/", defined("LocalOnly", "Data"))
        .unwrap()
        .file;
    let linked = link(&file, "/Other", "C1", "#'Data'!budget");
    for (i, other) in [(1, "LOCALONLY"), (2, "Budget")] {
        let path = format!("/namedrange[{i}]");
        for p in [
            props! {Key::wire("NaMe")=>other,Key::wire("comment")=>"kept"},
            props! {Key::wire("comment")=>"kept",Key::wire("NaMe")=>other},
        ] {
            let err = linked.set(&path, p).unwrap_err();
            assert_eq!(err.property_wire(), Some("NaMe"));
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert!(
                err.message().contains("hyperlink") && err.message().contains("name"),
                "{err}"
            );
        }
    }
    let same = link(&file, "/Data", "B2", "#Data!LocalOnly");
    same.set("/namedrange[2]", props! {Key::wire("name")=>"LOCALONLY"})
        .unwrap();
    let unrelated = link(&file, "/Other", "C1", "#Other!Budget");
    unrelated
        .set("/namedrange[1]", props! {Key::wire("name")=>"LocalOnly"})
        .unwrap();
}

#[test]
fn adding_or_moving_a_name_cannot_capture_an_existing_link() {
    let book = two_sheets()
        .add("/", defined("Budget", "workbook"))
        .unwrap()
        .file;
    let linked = link(&book, "/Other", "A1", "#Data!Budget");
    let err = linked.add("/", defined("BUDGET", "Data")).unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("NaMe"));
    // A link without a sheet looks at the names of its own sheet first.
    let plain = link(&book, "/Other", "A1", "#Budget");
    plain.add("/", defined("Budget", "Data")).unwrap();
    let err = plain.add("/", defined("Budget", "Other")).unwrap_err();
    assert_eq!(err.property_wire(), Some("NaMe"));
    let local = two_sheets()
        .add("/", defined("Budget", "Data"))
        .unwrap()
        .file;
    link(&local, "/Data", "A1", "#Budget")
        .add("/", defined("Budget", "workbook"))
        .unwrap();
    let elsewhere = linked.add("/", defined("Budget", "Other")).unwrap().file;
    let err = elsewhere
        .set("/namedrange[2]", props! {Key::wire("ScOpE")=>"Data"})
        .unwrap_err();
    assert_eq!(err.property_wire(), Some("ScOpE"));
}

#[test]
fn renaming_a_sheet_cannot_capture_a_qualified_link() {
    let book = two_sheets()
        .add("/", defined("Cost", "workbook"))
        .unwrap()
        .file
        .add("/", defined("Cost", "Data"))
        .unwrap()
        .file;
    let linked = link(&book, "/Other", "A1", "#Report!Cost");
    let err = linked
        .set("/Data", props! {Key::wire("NaMe")=>"Report"})
        .unwrap_err();
    assert_eq!(err.property_wire(), Some("NaMe"));
    assert!(err.message().contains("hyperlink"));
}

fn workbook_stream(book: &litchi_ops::File) -> Vec<u8> {
    litchi_xls::Package::from_bytes(&book.to_bytes().unwrap())
        .unwrap()
        .cell_values()
        .unwrap()
        .workbook_stream()
        .to_vec()
}

fn compound(workbook: Vec<u8>) -> Vec<u8> {
    let mut ole = litchi_cfb::OleWriter::new();
    ole.create_stream_owned(&["Workbook"], workbook).unwrap();
    let mut bytes = std::io::Cursor::new(Vec::new());
    ole.write_to(&mut bytes).unwrap();
    bytes.into_inner()
}

#[test]
fn formulas_keep_their_name_when_a_local_name_has_the_same_spelling() {
    let book = two_sheets()
        .add("/", defined("Budget", "workbook"))
        .unwrap()
        .file
        .add("/", defined("LocalOnly", "Data"))
        .unwrap()
        .file
        .add(
            "/Data",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "C1")
                .prop(Key::wire("formula"), "Z99+0"),
        )
        .unwrap()
        .file;
    // The authoring route cannot name a defined name in a cell formula.
    // PtgRef and PtgName have the same length.
    let mut workbook = workbook_stream(&book);
    let i = workbook
        .windows(5)
        .position(|b| b[0] & 0x1f == 4 && b[1..3] == [98, 0] && b[3] == 25)
        .unwrap();
    let token = [0x43, 1, 0, 0, 0];
    workbook[i..i + 5].copy_from_slice(&token);
    let file = open_owner(&compound(workbook), true);
    assert_eq!(
        property(&file, "/Data/C1", "formula").as_deref(),
        Some("Budget+0")
    );
    let renamed = file
        .set("/namedrange[1]", props! {Key::wire("name")=>"LocalOnly"})
        .unwrap();
    let added = file.add("/", defined("Budget", "Data")).unwrap().file;
    for book in [renamed, added] {
        assert_eq!(
            workbook_stream(&book)
                .windows(8)
                .filter(|b| b[..5] == token && b[5..] == [0x1e, 0, 0])
                .count(),
            1
        );
    }
}

#[test]
fn nested_literal_hyperlinks_protect_sheet_and_name_references() {
    for in_name in [false, true] {
        for (dest, path) in [("#Data!B2", "/Data"), ("#Budget", "/namedrange[1]")] {
            let book = two_sheets()
                .add("/", defined("Budget", "workbook"))
                .unwrap()
                .file;
            let formula = format!(r#"HYPERLINK((("{dest}")),"Go")"#);
            let source = if in_name {
                book.add(
                    "/",
                    NewNode::wire("namedrange")
                        .prop(Key::wire("name"), "Jump")
                        .prop(Key::wire("ref"), formula),
                )
            } else {
                book.add(
                    "/Other",
                    NewNode::wire("cell").prop(Key::wire("formula"), formula),
                )
            }
            .unwrap()
            .file;
            let file = open_owner(&source.to_bytes().unwrap(), true);
            let err = file
                .set(path, props! {Key::wire("NaMe")=>"Renamed"})
                .unwrap_err();
            assert_eq!(err.property_wire(), Some("NaMe"));
            if path == "/Data" {
                let after = file.remove(path).unwrap();
                let (at, key) = if in_name {
                    ("/namedrange[Jump]", "ref")
                } else {
                    ("/Other/A1", "formula")
                };
                assert_eq!(property(&after, at, key), property(&file, at, key));
                assert!(property(&after, at, key).unwrap().contains(dest));
            } else {
                assert!(file.remove(path).is_err());
            }
        }
    }
}

#[test]
fn stored_rename_inverse_preserves_each_link_qualifier() {
    use litchi_xls::{Package, cell_values::SemanticPatch};
    let mut file = two_sheets()
        .add("/", defined("Budget", "Data"))
        .unwrap()
        .file;
    for (at, to) in [
        ("A1", "#Data!Budget"),
        ("A2", "#'Data'!Budget"),
        ("A3", "#dAtA!$A$1"),
        ("A4", "#Other!B3"),
    ] {
        file = link(&file, "/Other", at, to);
    }
    let source = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    for tab in ["Q4 Net", "A!B", "O'Brien", "Plain"] {
        let mut edit = source.edit().unwrap();
        edit.rename_sheet(0usize, tab).unwrap();
        let result = edit.commit().unwrap();
        let stored = |p: &SemanticPatch| {
            SemanticPatch::from_deterministic_json(&p.to_deterministic_json().unwrap()).unwrap()
        };
        let renamed = source
            .apply_semantic(&stored(result.patch().semantic()))
            .unwrap();
        let reopened = Package::from_bytes(&renamed.package().to_bytes().unwrap()).unwrap();
        let undone = reopened
            .apply_semantic(&stored(result.patch().inverse().semantic()))
            .unwrap();
        assert!(
            undone.package().cell_values().unwrap().workbook_stream()
                == source.cell_values().unwrap().workbook_stream(),
            "{tab}"
        );
        let redone = undone
            .package()
            .apply_semantic(&stored(undone.patch().inverse().semantic()))
            .unwrap();
        assert!(
            redone.package().cell_values().unwrap().workbook_stream()
                == result.package().cell_values().unwrap().workbook_stream()
        );
    }
}
