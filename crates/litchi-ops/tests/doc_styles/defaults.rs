use super::*;

#[test]
fn defaults_preserve_explicit_styles_and_replay_in_either_order() {
    let file = create(FileFormat::Doc).unwrap();
    let overrides = add(&[
        ("name", "Fixed"),
        ("basedOn", "Normal"),
        ("bold", "false"),
        ("font", "Arial"),
        ("align", "left"),
    ]);
    let mut values = [
        ("docDefaults.font", "Georgia"),
        ("docDefaults.font.hAnsi", "Arial"),
        ("docDefaults.font.eastAsia", "SimSun"),
        ("docDefaults.font.complexScript", "Tahoma"),
        ("docDefaults.fontSize", "13.5pt"),
        ("docDefaults.color", "#336699"),
        ("docDefaults.bold", "true"),
        ("docDefaults.italic", "true"),
        ("docDefaults.rtl", "false"),
        ("docDefaults.alignment", "center"),
        ("docDefaults.spaceBefore", "6pt"),
        ("docDefaults.spaceAfter", "8pt"),
        ("docDefaults.lineSpacing", "1.5x"),
    ];
    for _ in 0..2 {
        let assign = set("/", &values);
        let result = file
            .batch(&[overrides.clone(), assign.clone()], BatchMode::Atomic)
            .unwrap();
        let bytes = result.file().to_bytes().unwrap();
        let saved = open_bytes(bytes.clone()).unwrap();
        assert_eq!(
            saved.apply(&assign).unwrap().file().to_bytes().unwrap(),
            bytes
        );
        let dump = saved.dump().unwrap();
        let replay = file.batch(dump.items(), BatchMode::Atomic).unwrap();
        for doc in [&saved, replay.file()] {
            for (key, value) in values {
                check(doc, "/", key, value);
            }
            check(doc, "/styles/Fixed", "font", "Arial");
            check(doc, "/styles/Fixed", "bold", "false");
            check(doc, "/styles/Fixed", "align", "left");
        }
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        values.reverse();
    }
}

#[test]
fn mixed_defaults_and_summary_keep_staged_values() {
    let file = create(FileFormat::Doc).unwrap();
    let a = set(
        "/",
        &[
            ("docDefaults.bold", "false"),
            ("docDefaults.lineSpacing", "14pt"),
        ],
    );
    let b = set(
        "/",
        &[
            ("docDefaults.bold", "true"),
            ("docDefaults.lineSpacing", "2x"),
        ],
    );
    let result = file.batch(&[a.clone(), b, a], BatchMode::Atomic).unwrap();
    check(result.file(), "/", "docDefaults.bold", "false");
    check(result.file(), "/", "docDefaults.lineSpacing", "14pt");
    let mixed = set(
        "/",
        &[
            ("docDefaults.bold", "true"),
            ("title", "Mixed"),
            ("mirrorMargins", "true"),
        ],
    );
    let edited = result.file().apply(&mixed).unwrap();
    check(edited.file(), "/", "title", "Mixed");
    check(edited.file(), "/", "docDefaults.bold", "true");
    check(edited.file(), "/", "mirrorMargins", "true");
    assert!(edited.file().apply(&mixed).unwrap().patch().is_noop());
}

#[test]
fn default_shorthand_and_an_explicit_old_script_face() {
    let file = create(FileFormat::Doc).unwrap();
    let mut keys = [
        ("docDefaults.font", "Arial"),
        ("docDefaults.font.complexScript", "Times New Roman"),
    ];
    for _ in 0..2 {
        let after = file.apply(&set("/", &keys)).unwrap();
        for (key, font) in keys {
            check(after.file(), "/", key, font);
        }
        keys.reverse();
    }
}

#[test]
fn default_refusals_name_the_exact_key_and_leave_other_settings_writable() {
    let file = create(FileFormat::Doc).unwrap();
    let options = Options::new().unsupported(Unsupported::Warn);
    for (key, bad) in [
        ("docDefaults.Alignment", "start"),
        ("docDefaults.COLOR", "#33669944"),
    ] {
        let item = set("/", &[(key, bad), ("docDefaults.bold", "true")]);
        let change = file.apply_with(&item, &options).unwrap();
        check(change.file(), "/", "docDefaults.bold", "true");
        let warning = &change.value().warnings[0];
        assert_eq!(warning.property_wire(), Some(key));
        assert_eq!(warning.code(), Code::UnsupportedProperty);
    }
    for values in [
        [("docDefaults.lineSpacing", "0x"), ("title", "bad")],
        [("docDefaults.bold", "true"), ("DocDefaults.Bold", "false")],
    ] {
        assert!(file.apply(&set("/", &values)).is_err());
    }
}

#[test]
fn root_page_settings_rotate_staged_dimensions_and_replay() {
    let blank = create(FileFormat::Doc).unwrap();
    let mut geometry = [
        ("orientation", "landscape"),
        ("pageWidth", "12in"),
        ("pageHeight", "7in"),
        ("marginTop", "36pt"),
        ("marginHeader", "18pt"),
        ("marginGutter", "6pt"),
    ];
    for _ in 0..2 {
        let item = set("/", &geometry);
        let edited = blank.apply(&item).unwrap();
        assert!(edited.file().apply(&item).unwrap().patch().is_noop());
        let replay = blank
            .batch(edited.file().dump().unwrap().items(), BatchMode::Atomic)
            .unwrap();
        for (key, _) in geometry {
            assert_eq!(
                read(edited.file(), "/section[1]", key),
                read(replay.file(), "/section[1]", key)
            );
        }
        let batch = blank
            .batch(
                &[item, set("/", &[("orientation", "portrait")])],
                BatchMode::Atomic,
            )
            .unwrap();
        check(batch.file(), "/section[1]", "orientation", "portrait");
        assert_eq!(
            read(batch.file(), "/section[1]", "pageWidth"),
            read(edited.file(), "/section[1]", "pageHeight")
        );
        geometry.reverse();
    }
    let bad = set(
        "/",
        &[
            ("pageWidth", "11in"),
            ("pageHeight", "8in"),
            ("orientation", "portrait"),
        ],
    );
    assert_eq!(blank.apply(&bad).unwrap_err().code(), Code::InvalidValue);
}
