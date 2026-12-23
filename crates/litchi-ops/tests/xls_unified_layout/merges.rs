//! Merged geometry belongs to the worksheet, including blank anchors.

use super::{fixture, open_owner, property};
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, Key, NewNode, create, props};

#[test]
fn merge_list_and_unmerge_across_owner_routes() {
    let bytes = fixture();
    for eager in [false, true] {
        let owner = open_owner(&bytes, eager);
        let commit = owner
            .edit(|tx| {
                tx.set("/Data/A1:B2", props! {Key::wire("merge") => true})?;
                tx.add(
                    "/Data/C1",
                    NewNode::wire("cell")
                        .prop(Key::wire("merge"), "C1:D1, IU65536:IV65536")
                        .prop(Key::wire("value"), "title"),
                )?;
                Ok(())
            })
            .unwrap();
        let file = commit.file();
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(file)
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let merged = file.to_bytes().unwrap();
        let file = open_owner(&merged, eager);
        for (path, key, expected) in [
            ("/Data/A1", "mergeAnchor", "true"),
            ("/Data/B2", "merge", "A1:B2"),
            ("/Data/C1:D1", "merge", "true"),
            ("/Data/A1:C2", "merge", "false"),
            ("/Data/mergeCell[3]", "ref", "IU65536:IV65536"),
            ("/Data/IV65536", "merge", "IU65536:IV65536"),
        ] {
            assert_eq!(
                property(&file, path, key).as_deref(),
                Some(expected),
                "{path}"
            );
        }
        assert_eq!(property(&file, "/Data/B2", "mergeAnchor"), None);
        for (path, value) in [
            ("/Data/C1:D1", "yes"),
            ("/Data/B2", "A1:B2"),
            ("/Data/B2", "unmerge"),
        ] {
            assert_eq!(
                file.set(path, props! {Key::wire("merge") => value})
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                merged
            );
        }
        let dump = file.dump().unwrap();
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(replay.file().dump().unwrap().items(), dump.items());
        assert_eq!(
            property(replay.file(), "/Data/B2", "merge").as_deref(),
            Some("A1:B2")
        );
        let cleared = file
            .set("/Data/A1", props! {Key::wire("merge") => false})
            .unwrap()
            .set("/Data/B1:E5", props! {Key::wire("merge") => "sweep"})
            .unwrap();
        assert_eq!(property(&cleared, "/Data/A1", "merge"), None);
        assert_eq!(property(&cleared, "/Data/C1", "merge"), None);
        assert_eq!(
            property(&cleared, "/Data/IU65536", "mergeAnchor").as_deref(),
            Some("true")
        );
    }
}

#[test]
fn merge_refuses_data_loss_overlap_and_conflicts() {
    let file = open_owner(&fixture(), true)
        .set("/Data/C1:D2", props! {Key::wire("merge") => "C1:D2"})
        .unwrap();
    let bytes = file.to_bytes().unwrap();
    for (path, value) in [
        ("/Data/B2:B3", "true"),
        ("/Data/B2:C4", "false"),
        ("/Data/C1", "A5:B6,C1:E2"),
        ("/Data/C1", "A5:B6,B6:C8"),
        ("/Data/D2:E4", "true"),
        ("/Data/B1", "B1:B1"),
        ("/Data/C1", "A2:IW2"),
        ("/Data/A1:B2", "A1:B3"),
    ] {
        assert!(
            file.set(path, props! {Key::wire("merge") => value})
                .is_err(),
            "{path} {value}"
        );
    }
    for props in [
        props! {Key::wire("merge") => "A1:B2",Key::wire("MERGE") => false},
        props! {Key::wire("MERGE") => false,Key::wire("merge") => "A1:B2"},
    ] {
        assert!(file.set("/Data/A1", props).is_err());
    }
    assert_eq!(file.to_bytes().unwrap(), bytes);
    let protected = file
        .set("/Data", props! {Key::wire("protect")=> true})
        .unwrap();
    assert_eq!(
        protected
            .set("/Data/A1:B1", props! {Key::wire("merge")=> true})
            .unwrap_err()
            .code(),
        Code::DocumentProtected
    );
}

#[test]
fn consecutive_merges_split_at_the_biff_limit_and_keep_one_replay_list() {
    let base = create(FileFormat::Xls).unwrap();
    let book = base
        .edit(|tx| {
            for row in 1..=1027 {
                tx.set(
                    format!("/sheet[1]/A{row}:C{row}").as_str(),
                    props! {Key::wire("merge")=>true},
                )?;
            }
            Ok(())
        })
        .unwrap();
    let file = book.file();
    assert_eq!(
        property(file, "/sheet[1]/mergeCell[1027]", "ref").as_deref(),
        Some("A1027:C1027")
    );
    let dump = file.dump().unwrap();
    assert!(dump.items().len() < 10);
    let replay = base.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(dump.items(), replay.file().dump().unwrap().items());
    let unmerged = file
        .edit(|tx| {
            for row in 1..=1027 {
                let path = if row % 2 == 0 {
                    format!("/sheet[1]/A{row}")
                } else {
                    format!("/sheet[1]/A{row}:C{row}")
                };
                tx.set(path.as_str(), props! {Key::wire("merge")=>false})?;
            }
            Ok(())
        })
        .unwrap();
    assert!(unmerged.file().get("/sheet[1]/mergeCell[1]").is_err());
    assert_eq!(
        unmerged
            .patch()
            .inverse()
            .apply(unmerged.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
}

#[test]
fn adding_a_cell_with_an_existing_merge_keeps_the_cell_and_its_undo() {
    let book = create(FileFormat::Xls)
        .unwrap()
        .set("/sheet[1]/A1:B1", props! {Key::wire("merge")=>true})
        .unwrap();
    let bytes = book.to_bytes().unwrap();
    let commit = book
        .edit(|tx| {
            tx.add(
                "/sheet[1]/A1",
                NewNode::wire("cell")
                    .prop(Key::wire("value"), 42)
                    .prop(Key::wire("merge"), "A1:B1"),
            )?;
            Ok(())
        })
        .unwrap();
    assert_eq!(
        property(commit.file(), "/sheet[1]/A1", "type").as_deref(),
        Some("Number")
    );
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
}

#[test]
fn a_companion_value_cannot_be_hidden_by_an_existing_or_new_merge() {
    let base = create(FileFormat::Xls).unwrap();
    let merged = base
        .set("/sheet[1]/A1:B1", props! {Key::wire("merge")=>true})
        .unwrap();
    for file in [&base, &merged] {
        for props in [
            props! {Key::wire("merge")=>"A1:B1",Key::wire("value")=>"lost"},
            props! {Key::wire("value")=>"lost",Key::wire("merge")=>"A1:B1"},
        ] {
            assert!(file.set("/sheet[1]/B1", props).is_err());
        }
        assert!(
            file.add(
                "/sheet[1]/B1",
                NewNode::wire("cell")
                    .prop(Key::wire("value"), "lost")
                    .prop(Key::wire("merge"), "A1:B1")
            )
            .is_err()
        );
    }
}

#[test]
fn new_merges_cannot_cut_tables_or_formula_groups() {
    for (book, range) in [
        ("excel-values-formulas-chart", "/sheet[2]/E5:E6"),
        ("excel-pivot-controls", "/sheet[3]/F9:F10"),
        ("excel-formula-owners", "/sheet[1]/C7:C8"),
        ("excel-formula-owners", "/sheet[1]/J4:K4"),
        ("excel-formula-owners", "/sheet[1]/D103:D104"),
    ] {
        let file = litchi_ops::open(format!(
            "{}/../../test-data/microsoft-office/excel/{book}.xls",
            env!("CARGO_MANIFEST_DIR")
        ))
        .unwrap();
        let err = file
            .set(range, props! {Key::wire("merge")=>true})
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("merge"), "{range}: {err}");
        assert!(
            err.to_string().contains("table or formula group"),
            "{range}: {err}"
        );
        let same = file.set(range, props! {Key::wire("merge")=>false}).unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
}
