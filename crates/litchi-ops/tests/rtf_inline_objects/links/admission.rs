use super::*;

#[test]
fn multiline_label_equality_is_checked_on_every_selected_link() {
    for cached in [
        r"one\line two",
        r"one\par two",
        r"one{\footnote my note\par}\line two",
    ] {
        let raw = format!(
            r#"{{\rtf1\ansi X{{\field{{\*\fldinst HYPERLINK "old"}}{{\fldrslt {cached}}}}}\par}}"#
        );
        let file = open_bytes(raw.as_bytes()).unwrap();
        let unchanged = set(&[("TeXT", "one\ntwo")]);
        assert_eq!(
            file.apply(&unchanged).unwrap().file().to_bytes().unwrap(),
            raw.as_bytes()
        );
        let v = [("url", "new"), ("TeXT", "one\ntwo")];
        for props in [v, [v[1], v[0]]] {
            let changed = file.apply(set(&props)).unwrap();
            assert_eq!(
                changed.file().to_bytes().unwrap(),
                raw.replace("old", "new").as_bytes()
            );
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = file
                .batch_with(
                    [
                        unchanged.clone(),
                        set(&[("url", "new"), ("TeXT", "diff\ntext")]),
                    ],
                    &Options::new().mode(mode).unsupported(Unsupported::Warn),
                )
                .unwrap();
            for (i, item) in result.value().iter().enumerate() {
                let ItemResult::Applied(ok) = item else {
                    panic!("expected a successful item")
                };
                assert_eq!(ok.warnings.len(), i);
                if i == 1 {
                    assert_eq!(ok.warnings[0].property_wire(), Some("TeXT"));
                }
            }
            assert_eq!(
                result.file().to_bytes().unwrap(),
                raw.replace("old", "new").as_bytes()
            );
        }
    }
}

#[test]
fn empty_label_explains_how_to_supply_text() {
    let before =
        open_bytes(br#"{\rtf1\ansi X{\field{\*\fldinst HYPERLINK "old"}{\fldrslt }}\par}"#)
            .unwrap();
    for edit in [
        item("hyperlink", &[("url", "new"), ("boLD", "true")]),
        set(&[("boLD", "true")]),
    ] {
        let error = before.apply(edit).unwrap_err();
        assert_eq!(error.property_wire(), Some("boLD"));
        assert!(
            error.message().contains("set the text"),
            "{}",
            error.message()
        );
    }
}
