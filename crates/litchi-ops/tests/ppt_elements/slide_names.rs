use super::{NO_COMMENTS, NewNode, each_owner, fixture, prop, reopen};

#[test]
fn slide_names_survive_insertion_and_rename_without_changing_titles() {
    use litchi_ops::Key;
    use litchi_ops::props::wire_entries;
    each_owner(&fixture(NO_COMMENTS), |deck| {
        let path = "/slide[1]";
        let title = prop(&deck, path, "title");
        let old = deck.to_bytes().unwrap();
        let commit = deck
            .edit(|edit| {
                edit.set(path, wire_entries(&["name=議題 🗓"][..]))?;
                edit.add(
                    "/",
                    NewNode::wire("slide").prop(Key::wire("name"), "Closing"),
                )?;
                Ok(())
            })
            .unwrap();
        let reopened = reopen(commit.file());
        assert_eq!(prop(&reopened, path, "name").as_deref(), Some("議題 🗓"));
        assert_eq!(prop(&reopened, path, "title"), title);
        assert_eq!(
            prop(&reopened, "/slide[3]", "name").as_deref(),
            Some("Closing")
        );
        let new = reopen(&reopened.set(path, wire_entries(&["name=B"][..])).unwrap());
        assert_eq!(prop(&new, path, "name").as_deref(), Some("B"));
        assert!(
            new.set(path, wire_entries(&["name=B"][..]))
                .unwrap()
                .to_bytes()
                .unwrap()
                == new.to_bytes().unwrap()
        );
        assert!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == old
        );
    });
}

#[test]
fn duplicate_from_requires_a_separate_rename() {
    use litchi_ops::Key;
    let file = super::eager(&fixture(NO_COMMENTS));
    let node = NewNode::wire("slide")
        .prop(Key::wire("name"), "Copy")
        .prop(Key::wire("duplicateFrom"), 1);
    let error = file.add("/", node).expect_err("conflicting options");
    assert!(error.to_string().contains("slide name"), "{error}");
}
