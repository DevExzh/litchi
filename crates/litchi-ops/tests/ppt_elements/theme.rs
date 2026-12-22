use super::{NO_COMMENTS, each_owner, eager, fixture, paths, prop, props, reopen};

#[test]
fn theme_reads_the_round_trip_theme_like_pptx() {
    let deck = eager(&fixture("poi/test-data/slideshow/headers_footers_2007.ppt"));
    assert_eq!(prop(&deck, "/theme", "name").as_deref(), Some("Office"));
    assert_eq!(prop(&deck, "/theme", "dk2").as_deref(), Some("#1F497D"));
    assert_eq!(
        prop(&deck, "/theme", "hyperlink").as_deref(),
        Some("#0000FF")
    );
    assert_eq!(
        prop(&deck, "/theme", "headingFont").as_deref(),
        Some("Calibri")
    );
    assert_eq!(paths(&deck, "theme"), ["/theme"]);
    assert_eq!(
        prop(&deck, "/", "theme.font.major.latin").as_deref(),
        Some("Calibri")
    );
    assert_eq!(
        prop(&deck, "/", "theme.color.dk2").as_deref(),
        Some("#1F497D")
    );
    assert!(
        deck.set(
            "/theme",
            props! { litchi_ops::Key::wire("dk1") => "FF0000" }
        )
        .is_err()
    );
}

#[test]
fn legacy_scheme_roles_share_slots_and_history() {
    use litchi_ops::props::wire_entries;
    each_owner(&fixture(NO_COMMENTS), |file| {
        let before = file.to_bytes().unwrap();
        let commit = file
            .edit(|edit| {
                edit.set(
                    "/theme",
                    wire_entries(&["accent1=112233", "hyperlink=445566"][..]),
                )?;
                edit.set("/", wire_entries(&["theme.color.lt1=AABBCC"][..]))?;
                Ok(())
            })
            .unwrap();
        let output = reopen(commit.file());
        for (key, expected) in [
            ("accent1", "#112233"),
            ("accent5", "#112233"),
            ("accent3", "#445566"),
            ("lt1", "#AABBCC"),
        ] {
            assert_eq!(prop(&output, "/theme", key).as_deref(), Some(expected));
        }
        assert_eq!(
            prop(&output, "/", "theme.color.hlink").as_deref(),
            Some("#445566")
        );
        let again = output
            .set("/", wire_entries(&["theme.color.accent1=112233"][..]))
            .unwrap();
        assert!(again.to_bytes().unwrap() == output.to_bytes().unwrap());
        assert!(
            output
                .set(
                    "/theme",
                    wire_entries(&["accent1=112233", "accent5=123456"][..])
                )
                .is_err()
        );
        assert!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == before
        );
    });
}

#[test]
fn embedded_colors_only_accept_the_actual_active_value() {
    use litchi_ops::props::wire_entries;
    let bytes = fixture("poi/test-data/slideshow/45543.ppt");
    each_owner(&bytes, |file| {
        for (path, key) in [("/theme", "lt1"), ("/", "theme.color.lt1")] {
            assert_eq!(prop(&file, path, key).as_deref(), Some("#FFFF00"));
            let current = format!("{key}=FFFF00");
            assert!(
                file.set(path, wire_entries(&[current.as_str()][..]))
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
            let alternate = format!("{key}=FFFFFF");
            let error = file
                .set(path, wire_entries(&[alternate.as_str()][..]))
                .unwrap_err();
            assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
        }
    });
}

#[test]
fn embedded_accents_are_independent_but_read_only() {
    use litchi_ops::props::wire_entries;
    let deck = eager(&fixture("poi/test-data/slideshow/headers_footers_2007.ppt"));
    let first = format!("accent1={}", prop(&deck, "/theme", "accent1").unwrap());
    let fifth = format!("accent5={}", prop(&deck, "/theme", "accent5").unwrap());
    let same = deck
        .set(
            "/theme",
            wire_entries(&[first.as_str(), fifth.as_str()][..]),
        )
        .unwrap();
    assert!(same.to_bytes().unwrap() == deck.to_bytes().unwrap());
    let error = deck
        .set(
            "/theme",
            wire_entries(&["accent1=114477", "accent5=336699"][..]),
        )
        .unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
    assert!(error.message().contains("embedded theme"), "{error}");
}
