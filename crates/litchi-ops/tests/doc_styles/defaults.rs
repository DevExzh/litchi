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
        for pair in values {
            assert!(
                saved.apply(set("/", &[pair])).unwrap().patch().is_noop(),
                "{}",
                pair.0
            );
        }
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
        let after = file.apply(set("/", &keys)).unwrap();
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
        assert!(file.apply(set("/", &values)).is_err());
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
#[test]
fn preferences_follow_the_record_version_and_replay() {
    let file = create(FileFormat::Doc).unwrap();
    let mut settings = [
        ("trackRevisions", "true"),
        ("gutterAtTop", "true"),
        ("embedFonts", "true"),
        ("embedSystemFonts", "false"),
        ("saveSubsetFonts", "true"),
        ("removePersonalInformation", "true"),
        ("printFormsData", "true"),
        ("bookFoldPrinting", "true"),
        ("charSpacingControl", "compressPunctuation"),
        ("autoSpaceDE", "true"),
        ("autoSpaceDN", "false"),
        ("kinsoku", "true"),
        ("overflowPunct", "false"),
        ("compatibility.mode", "11"),
    ];
    for _ in 0..2 {
        let item = set("/", &settings);
        let changed = file.apply(&item).unwrap();
        let saved = open_bytes(changed.file().to_bytes().unwrap()).unwrap();
        assert!(saved.apply(&item).unwrap().patch().is_noop());
        let replay = file
            .batch(saved.dump().unwrap().items(), BatchMode::Atomic)
            .unwrap();
        for (key, value) in settings {
            check(&saved, "/", key, value);
            check(replay.file(), "/", key, value);
        }
        assert_eq!(
            changed
                .patch()
                .inverse()
                .apply(changed.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        settings.reverse();
    }
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (key, value) in [
        ("DisplayBackgroundShape", "true"),
        ("removeDateAndTime", "true"),
        ("compatibility.MODE", "14"),
        ("updateFields", "true"),
        ("charSpacingCONTROL", "all"),
    ] {
        let item = set(
            "/",
            &[("title", "Keep"), (key, value), ("autoHyphenation", "true")],
        );
        let change = file.apply_with(&item, &warn).unwrap();
        check(change.file(), "/", "title", "Keep");
        check(change.file(), "/", "autoHyphenation", "true");
        assert_eq!(change.value().warnings[0].property_wire(), Some(key));
    }
}

#[test]
fn preference_batches_restore_the_original_staged_value() {
    let file = create(FileFormat::Doc).unwrap();
    for (key, a, b) in [
        ("trackRevisions", "false", "true"),
        ("gutterAtTop", "false", "true"),
        ("embedFonts", "false", "true"),
        ("embedSystemFonts", "true", "false"),
        ("saveSubsetFonts", "false", "true"),
        ("bookFoldPrinting", "false", "true"),
        ("removePersonalInformation", "false", "true"),
        ("printFormsData", "false", "true"),
        ("charSpacingControl", "doNotCompress", "punctuation"),
        ("autoSpaceDE", "true", "false"),
        ("autoSpaceDN", "true", "false"),
        ("kinsoku", "false", "true"),
        ("overflowPunct", "false", "true"),
    ] {
        let original = set("/", &[(key, a)]);
        let change = file
            .batch(
                &[original.clone(), set("/", &[(key, b)]), original],
                BatchMode::Atomic,
            )
            .unwrap();
        check(change.file(), "/", key, a);
    }
}

#[test]
fn older_dop_extensions_do_not_enable_newer_word_preferences() {
    let short =
        open_bytes(include_bytes!("../../../../test-data/ole/doc/documentProperties.doc").to_vec())
            .unwrap();
    let bytes =
        include_bytes!("../../../../test-data/microsoft-office/word/word-tables-layout.doc");
    let modern = open_bytes(bytes.to_vec()).unwrap();
    let props = [
        ("removeDateAndTime", "true"),
        ("displayBackgroundShape", "false"),
    ];
    let after = modern.apply(set("/", &props)).unwrap();
    let saved = open_bytes(after.file().to_bytes().unwrap()).unwrap();
    for (key, value) in props {
        check(&saved, "/", key, value);
    }
    let key = "removeDateAndTime";
    let refused = short.apply(set("/", &[(key, "true")])).unwrap_err();
    assert_eq!(refused.code(), Code::UnsupportedProperty);
    assert_eq!(refused.property_wire(), Some(key));
    check(&short, "/", "displayBackgroundShape", "true");
    let hidden = short
        .apply(set("/", &[("displayBackgroundShape", "false")]))
        .unwrap();
    check(hidden.file(), "/", "displayBackgroundShape", "false");
    assert!(saved.apply(set("/", &props)).unwrap().patch().is_noop());
    assert_eq!(
        after
            .patch()
            .inverse()
            .apply(after.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn default_rgb_replaces_an_explicit_automatic_palette_entry() {
    let file =
        open_bytes(include_bytes!("../../../../test-data/ole/doc/documentProperties.doc").to_vec())
            .unwrap();
    check(&file, "/", "docDefaults.color", "auto");
    let change = set("/", &[("docDefaults.color", "#223344")]);
    let after = file.apply(&change).unwrap();
    check(after.file(), "/", "docDefaults.color", "#223344");
    assert!(after.file().apply(&change).unwrap().patch().is_noop());
}

#[test]
fn replay_distinguishes_direct_run_fonts_from_document_fallbacks() {
    let file = open_bytes(
        include_bytes!("../../../../test-data/microsoft-office/word/word-recorded-macro.doc")
            .to_vec(),
    )
    .unwrap();
    let replay = create(FileFormat::Doc)
        .unwrap()
        .batch(file.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    for key in [
        "docDefaults.font",
        "docDefaults.font.eastAsia",
        "docDefaults.font.hAnsi",
        "docDefaults.font.complexScript",
    ] {
        assert_eq!(read(&file, "/", key), read(replay.file(), "/", key));
    }
}

#[test]
fn sequence_overflow_refuses_the_whole_recalculation() {
    let file = open_bytes(
        include_bytes!("../../../../test-data/microsoft-office/word/word-layout-extensions.doc")
            .to_vec(),
    )
    .unwrap();
    for reset in [
        r"SEQ A \r 18446744073709551615",
        r"SEQ A \r 18446744073709551616",
        r"SEQ A \r",
    ] {
        let base = file
            .batch(
                &[
                    set("/field[1]", &[("instruction", reset)]),
                    set("/field[2]", &[("instruction", "SEQ A")]),
                ],
                BatchMode::Atomic,
            )
            .unwrap()
            .into_file();
        let before = base
            .get("/field[2]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap()
            .into_owned();
        let cmd = set("/", &[("RecalcFields", "seq"), ("title", "Kept")]);
        let err = base.apply(&cmd).unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::UnsupportedProperty, Some("RecalcFields"))
        );
        let after = base
            .apply_with(&cmd, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        check(after.file(), "/", "title", "Kept");
        assert_eq!(
            after
                .file()
                .get("/field[2]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap(),
            before
        );
        let refreshed = base.refresh(&Default::default()).unwrap();
        assert!(
            refreshed
                .value()
                .fields()
                .iter()
                .any(|f| f.status() == litchi_ops::refresh::Status::Unsupported)
        );
    }
}

#[test]
fn a_missing_revision_flag_preserves_the_alias_in_warning_mode() {
    let mut bytes = create(FileFormat::Doc).unwrap().to_bytes().unwrap();
    let fib = bytes.windows(2).position(|w| w == [0xec, 0xa5]).unwrap();
    let at = fib + 158 + 31 * 8;
    bytes[at..at + 4].copy_from_slice(&4u32.to_le_bytes());
    let file = open_bytes(bytes).unwrap();
    for name in ["TrackChanges", "TRACKRevisions"] {
        let change = file
            .apply_with(
                set("/", &[(name, "true"), ("title", "Kept")]),
                &Options::new().unsupported(Unsupported::Warn),
            )
            .unwrap();
        // A truncated DOP also prevents verifying document protection.
        // Metadata writes are independently refused for either spelling.
        assert!(change.patch().is_noop());
        assert_eq!(change.value().warnings[1].property_wire(), Some("title"));
        assert_eq!(change.value().warnings[0].property_wire(), Some(name));
    }
}

#[test]
fn equal_orientation_uses_the_staged_flag_not_the_dimensions() {
    let blank = create(FileFormat::Doc).unwrap();
    for target in ["/", "/section[1]"] {
        let wide = set(target, &[("pageWidth", "12in")]);
        let portrait = set("/", &[("orientation", "portrait")]);
        let first = blank.apply(&wide).unwrap();
        assert!(first.file().apply(&portrait).unwrap().patch().is_noop());
        let mut explicit = [
            ("orientation", "portrait"),
            ("pageWidth", "12in"),
            ("pageHeight", "11in"),
        ];
        for _ in 0..2 {
            assert!(
                first
                    .file()
                    .apply(set("/", &explicit))
                    .unwrap()
                    .patch()
                    .is_noop()
            );
            explicit.reverse();
        }
        let group = blank.batch(&[wide, portrait], BatchMode::Atomic).unwrap();
        assert_eq!(
            read(group.file(), "/section[1]", "pageWidth"),
            read(first.file(), "/section[1]", "pageWidth")
        );
        let group = blank.batch(
            &[
                set(
                    target,
                    &[
                        ("orientation", "landscape"),
                        ("pageWidth", "7in"),
                        ("pageHeight", "12in"),
                    ],
                ),
                set("/", &[("orientation", "landscape")]),
            ],
            BatchMode::Atomic,
        );
        if target != "/" {
            check(group.unwrap().file(), "/section[1]", "pageWidth", "17.78cm");
        }
    }
    let external = open_bytes(
        include_bytes!("../../../../test-data/ole/doc/inline-endnote-and-footnote.doc").to_vec(),
    )
    .unwrap();
    assert!(
        external
            .apply(set("/", &[("orientation", "portrait")]))
            .unwrap()
            .patch()
            .is_noop()
    );
}

#[test]
fn defaults_round_to_word_units_before_checking_limits() {
    let file = create(FileFormat::Doc).unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (key, value, expected) in [
        ("DocDefaults.FontSize", "12.25pt", "12.5pt"),
        ("docDefaults.spaceBefore", "1.025pt", "1pt"),
        ("docDefaults.spaceAfter", "1cm", "28.35pt"),
    ] {
        let edit = file
            .apply_with(set("/", &[(key, value), ("title", "Kept")]), &warn)
            .unwrap();
        check(edit.file(), "/", "title", "Kept");
        check(
            edit.file(),
            "/",
            if key == "DocDefaults.FontSize" {
                "docDefaults.fontSize"
            } else {
                key
            },
            expected,
        );
    }
    for (key, value) in [
        ("DocDefaults.FontSize", "1800pt"),
        ("docDefaults.SpaceAfter", "23in"),
        ("docDefaults.lineSpacing", "200x"),
    ] {
        let edit = file
            .apply_with(set("/", &[(key, value), ("title", "Kept")]), &warn)
            .unwrap();
        check(edit.file(), "/", "title", "Kept");
        assert_eq!(edit.value().warnings[0].property_wire(), Some(key));
    }
}

#[test]
fn empty_default_font_records_are_not_reported() {
    let file =
        open_bytes(include_bytes!("../../../../test-data/ole/doc/3endnotes.doc").to_vec()).unwrap();
    for key in [
        "docDefaults.font",
        "docDefaults.font.hAnsi",
        "docDefaults.font.eastAsia",
        "docDefaults.font.complexScript",
    ] {
        if let Some(s) = read(&file, "/", key) {
            assert!(!s.trim().is_empty(), "{key}");
        }
    }
}

#[test]
fn reassigning_ascii_does_not_broadcast_over_other_faces() {
    let file = open_bytes(include_bytes!("../../../../test-data/govdocs1/doc/102760.doc").to_vec())
        .unwrap();
    let face = read(&file, "/", "docDefaults.font").unwrap();
    for script in ["eastAsia", "hAnsi", "complexScript"] {
        let script = format!("docDefaults.font.{script}");
        let before = read(&file, "/", &script);
        let after = file
            .apply(set("/", &[("docDefaults.font", &face)]))
            .unwrap();
        assert_eq!(read(after.file(), "/", &script), before);
        assert!(after.patch().is_noop());
    }
}

#[test]
fn word_root_styles_distinguish_normal_overrides() {
    let source =
        open_bytes(include_bytes!("../../../../test-data/word/defaults/override.doc").to_vec())
            .unwrap();
    for (key, value) in [
        ("docDefaults.fontSize", "16pt"),
        ("docDefaults.spaceAfter", "8pt"),
        ("docDefaults.color", "#336699"),
        ("docDefaults.alignment", "center"),
        ("docDefaults.bold", "false"),
        ("docDefaults.italic", "true"),
        ("docDefaults.lineSpacing", "1.5x"),
    ] {
        assert_eq!(read(&source, "/", key), None);
        let e = source.apply(set("/", &[(key, value)])).unwrap_err();
        assert_eq!(
            (e.code(), e.property_wire()),
            (Code::UnsupportedProperty, Some(key))
        );
    }
    let item = set("/", &[("docDefaults.font", "Georgia")]);
    let after = source.apply(&item).unwrap();
    let saved = open_bytes(after.file().to_bytes().unwrap()).unwrap();
    check(&saved, NORMAL, "font", "Verdana");
    check(&saved, "/", "docDefaults.font", "Georgia");
    check(&saved, NORMAL, "size", "14pt");
    check(&saved, "/styles/Independent", "size", "11pt");
    check(&saved, "/styles/Repeat", "size", "11pt");
    assert!(saved.apply(&item).unwrap().patch().is_noop());
}

#[test]
fn relative_named_and_direct_emphasis_survives_default_changes() {
    let file =
        open_bytes(include_bytes!("../../../../test-data/word/defaults/inherited.doc").to_vec())
            .unwrap();
    for key in ["bold", "italic"] {
        let name = format!("docDefaults.{key}");
        let on = set("/", &[(&name, "true")]);
        let after = file.apply(&on).unwrap();
        let saved = open_bytes(after.file().to_bytes().unwrap()).unwrap();
        check(&saved, "/styles/Explicit", key, "true");
        check(&saved, "/body/p[6]/r[1]", key, "true");
        check(&saved, "/body/p[1]/r[1]", key, "true");
        assert!(saved.apply(&on).unwrap().patch().is_noop());
        let back = file
            .batch(&[on, set("/", &[(&name, "false")])], BatchMode::Atomic)
            .unwrap();
        check(back.file(), "/body/p[6]/r[1]", key, "true");
        assert_eq!(
            after
                .patch()
                .inverse()
                .apply(after.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn relative_off_and_duplicate_style_toggles_preserve_their_last_setting() {
    let bytes = include_bytes!("../../../../test-data/word/defaults/inherited.doc");
    let source = open_bytes(bytes.to_vec()).unwrap();
    let both = [("bold", "true"), ("italic", "true")];
    let prior = source
        .batch(
            &[set(NORMAL, &both), set("/styles/Independent", &both)],
            BatchMode::Atomic,
        )
        .unwrap();
    check(prior.file(), "/body/p[6]/r[1]", "bold", "false");
    let changed = prior
        .file()
        .apply(set(
            "/",
            &[
                ("docDefaults.bold", "false"),
                ("docDefaults.italic", "false"),
            ],
        ))
        .unwrap();
    for key in ["bold", "italic"] {
        check(changed.file(), "/styles/Explicit", key, "false");
        check(changed.file(), "/body/p[6]/r[1]", key, "false");
    }
    // The reader uses the last operand in a style with repeated modifiers.
    let mut duplicate = bytes.to_vec();
    let at = duplicate
        .windows(8)
        .position(|w| w == [0x23, 0, 0x35, 8, 0x81, 0x36, 8, 0x81])
        .unwrap();
    duplicate[at + 5] = 0x35;
    let file = open_bytes(duplicate).unwrap();
    check(&file, "/styles/Explicit", "bold", "true");
    let changed = file
        .apply(set("/", &[("docDefaults.bold", "true")]))
        .unwrap();
    check(changed.file(), "/styles/Explicit", "bold", "true");
}

#[test]
fn ambiguous_character_style_names_only_the_affected_default() {
    let mut bytes = include_bytes!("../../../../test-data/word/defaults/inherited.doc").to_vec();
    // Give the Hyperlink character style a relative bold toggle and apply
    // it in the directly formatted run. It can also have unaffected users.
    let style = bytes
        .windows(6)
        .position(|w| w == [0x3e, 0x2a, 1, 0x42, 0x2a, 3])
        .unwrap();
    bytes[style..style + 3].copy_from_slice(&[0x35, 8, 0x81]);
    let run = bytes
        .windows(6)
        .position(|w| w == [0x1c, 0, 0x4f, 0x4a, 3, 0])
        .unwrap();
    bytes[run + 2..run + 6].copy_from_slice(&[0x30, 0x4a, 20, 0]);
    let file = open_bytes(bytes).unwrap();
    let props = [
        ("docDefaults.font", "Georgia"),
        ("DocDefaults.Bold", "true"),
    ];
    let warn = Options::new().unsupported(Unsupported::Warn);
    let changed = file.apply_with(set("/", &props), &warn).unwrap();
    assert_eq!(
        changed.value().warnings[0].property_wire(),
        Some("DocDefaults.Bold")
    );
    check(changed.file(), "/", "docDefaults.font", "Georgia");
}

#[test]
fn normal_can_override_only_the_non_ascii_faces() {
    let file = open_bytes(
        include_bytes!(
            "../../../../test-data/libreoffice-core/sw/qa/core/doc/data/bookmark-delete-redline.doc"
        )
        .to_vec(),
    )
    .unwrap();
    check(&file, NORMAL, "font.ea", "Arial");
    check(&file, NORMAL, "font.cs", "Tahoma");
    check(&file, "/", "docDefaults.font.eastAsia", "Times New Roman");
    check(
        &file,
        "/",
        "docDefaults.font.complexScript",
        "Times New Roman",
    );
}
