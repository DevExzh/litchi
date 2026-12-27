#[path = "section/batch.rs"]
mod batch;
#[path = "section/breaks.rs"]
mod breaks;
#[path = "section/start.rs"]
mod start;
use super::{layout::replay, open_bytes, prop, reopen};
use litchi_ops::{Key, Props, create};

const FIRST: &str = "/section[1]";

#[test]
fn section_layout_is_local_and_preserves_the_other_section() {
    let bytes = include_bytes!("../../../../test-data/poi/test-data/document/Bug53453Section.doc");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let mut assignments = [
        ("pgBorders.left", "single;8;123456;2"),
        ("pgBorders.top", "double;12;FF0000;8"),
        ("pgBorders.offsetFrom", "page"),
        ("pgBorders.zOrder", "back"),
        ("pgBorders.display", "notFirstPage"),
        ("paperSrc.first", "2"),
        ("paperSrc.other", "4"),
        ("lineNumbers", "restartSection"),
        ("lineNumberCountBy", "4"),
        ("lineNumberDistance", "360"),
        ("textDirection", "tbRl"),
        ("formProt", "false"),
        ("footnotePr.pos", "beneath"),
        ("footnotePr.numFmt", "upperRoman"),
        ("footnotePr.numRestart", "eachPage"),
        ("endnotePr.numFmt", "lowerLetter"),
        ("endnotePr.numRestart", "eachSect"),
    ];
    for _ in 0..2 {
        assignments.reverse();
        let result = file
            .edit(|tx| {
                tx.set(FIRST, Props::from_wire(assignments))?;
                Ok::<_, litchi_ops::Error>(())
            })
            .unwrap();
        let saved = reopen(result.file());
        for (key, value) in assignments {
            assert_eq!(prop(&saved, FIRST, key).as_deref(), Some(value), "{key}");
            assert_eq!(
                prop(&saved, "/section[2]", key),
                prop(&file, "/section[2]", key),
                "{key}"
            );
        }
        assert_eq!(
            saved
                .set(FIRST, Props::from_wire(assignments))
                .unwrap()
                .to_bytes()
                .unwrap(),
            saved.to_bytes().unwrap()
        );
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn section_edges_and_line_number_enabling_replay_without_duplicates() {
    let file = create(litchi_core::FileFormat::Doc).unwrap();
    let saved = reopen(
        &file
            .set(
                FIRST,
                Props::from_wire([
                    ("pgBorders", "box"),
                    ("lineNumbers", "page"),
                    ("lineNumberDistance", "200"),
                    ("formProt", "true"),
                ]),
            )
            .unwrap(),
    );
    let back = replay(&saved);
    assert_eq!(
        prop(&back, FIRST, "lineNumberCountBy").as_deref(),
        Some("1")
    );
    assert_eq!(
        prop(&back, FIRST, "lineNumbers").as_deref(),
        Some("restartPage")
    );
    assert_eq!(prop(&back, FIRST, "formProt").as_deref(), Some("true"));
    for key in [
        "pgBorders.top",
        "pgBorders.bottom",
        "pgBorders.left",
        "pgBorders.right",
    ] {
        assert_eq!(prop(&back, FIRST, key).as_deref(), Some("single;32;;0"));
    }
    let cleared = back
        .set(
            FIRST,
            Props::from_wire([("pgBorders", "none"), ("lineNumberCountBy", "0")]),
        )
        .unwrap();
    assert!(prop(&cleared, FIRST, "lineNumbers").is_none());
    assert!(prop(&cleared, FIRST, "pgBorders.left").is_none());
}

#[test]
fn overlapping_and_invalid_section_settings_refuse_the_whole_call() {
    let file = create(litchi_core::FileFormat::Doc).unwrap();
    let before = file.to_bytes().unwrap();
    for (a, x, b, y) in [
        ("pgBorders", "none", "pgBorders.left", "single"),
        ("lineNumbers", "section", "lineNumberCountBy", "0"),
        ("lineNumberCountBy", "101", "paperSrc.first", "5"),
        ("lineNumberDistance", "31681", "formProt", "true"),
        ("paperSrc.other", "1", "paperSrc.other", "2"),
        ("pgBorders.zOrder", "front", "pgBorders.zOrder", "back"),
    ] {
        for ((left, x), (right, y)) in [((a, x), (b, y)), ((b, y), (a, x))] {
            let attrs = Props::new()
                .with(Key::wire(left), x)
                .with(Key::wire(right), y);
            assert!(file.set(FIRST, attrs).is_err(), "{left}, {right}");
        }
    }
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn note_offsets_need_continuous_numbering_and_replay() {
    let file = create(litchi_core::FileFormat::Doc).unwrap();
    let mut settings = [
        ("footnotePr.numStart", "4"),
        ("endnotePr.pos", "docEnd"),
        ("endnotePr.numStart", "7"),
        ("footnotePr.numRestart", "continuous"),
    ];
    let previous = file
        .set(
            FIRST,
            Props::from_wire([("footnotePr.numRestart", "eachPage")]),
        )
        .unwrap();
    for _ in 0..2 {
        settings.reverse();
        let changed = previous.set(FIRST, Props::from_wire(settings)).unwrap();
        let saved = replay(&changed);
        for (key, value) in settings {
            assert_eq!(prop(&saved, FIRST, key).as_deref(), Some(value));
        }
        assert_eq!(
            saved
                .set(FIRST, Props::from_wire(settings))
                .unwrap()
                .to_bytes()
                .unwrap(),
            saved.to_bytes().unwrap()
        );
    }
    let mut conflict = [
        ("endnotePr.numStart", "4"),
        ("endnotePr.numRestart", "eachSect"),
    ];
    for _ in 0..2 {
        conflict.reverse();
        assert!(file.set(FIRST, Props::from_wire(conflict)).is_err());
    }
}

#[test]
fn root_properties_are_reversible_and_replay_with_text() {
    let file = create(litchi_core::FileFormat::Doc).unwrap();
    let metadata = [
        ("title", "Quarterly review"),
        ("author", "René"),
        ("subject", "Roadmap"),
        ("keywords", "first, second"),
        ("description", "Review notes"),
        ("lastModifiedBy", "Editor"),
        ("category", "Reports"),
        ("revisionNumber", "7"),
        ("created", "2024-04-03T12:34:56Z"),
        ("modified", "2024-04-04T00:00:00Z"),
        ("extended.application", "Word"),
        ("extended.company", "Company"),
        ("extended.manager", "Manager"),
        ("extended.template", "Normal.dot"),
    ];
    let layout = [
        ("autoHyphenation", "true"),
        ("evenAndOddHeaders", "true"),
        ("mirrorMargins", "true"),
        ("defaultTabStop", "480"),
        ("docGrid.type", "linesAndChars"),
        ("docGrid.linePitch", "360"),
        ("docGrid.charSpace", "400"),
    ];
    let result = file
        .edit(|tx| {
            tx.set("/", Props::from_wire(metadata))?;
            tx.set("/", Props::from_wire(layout))?;
            tx.set("/body/p[1]", Props::from_wire([("text", "Hello")]))?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    let saved = reopen(result.file());
    let back = replay(&saved);
    for (key, expected) in metadata.into_iter().chain(layout) {
        let actual = prop(&saved, "/", key);
        assert_eq!(prop(&back, "/", key), actual, "{key}");
        if key == "keywords" {
            assert_eq!(
                back.metadata().unwrap().unwrap().keywords,
                ["first", "second"]
            );
        } else {
            assert_eq!(actual.as_deref(), Some(expected), "{key}");
        }
    }
    for attrs in [Props::from_wire(metadata), Props::from_wire(layout)] {
        assert_eq!(
            saved.set("/", attrs).unwrap().to_bytes().unwrap(),
            saved.to_bytes().unwrap()
        );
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
}

#[test]
fn implicit_doc_defaults_and_warn_mode_keep_unrelated_properties() {
    use litchi_ops::{
        BatchItem,
        batch::{Options, Unsupported},
    };
    let file = create(litchi_core::FileFormat::Doc).unwrap();
    let original = file.to_bytes().unwrap();
    let mut settings = [
        ("footnotePr.numStart", "1"),
        ("endnotePr.numStart", "1"),
        ("endnotePr.numFmt", "lowerRoman"),
        ("pgBorders.offsetFrom", "text"),
        ("textDirection", "lrTb"),
    ];
    for _ in 0..2 {
        settings.reverse();
        assert_eq!(
            file.set(FIRST, Props::from_wire(settings))
                .unwrap()
                .to_bytes()
                .unwrap(),
            original
        );
    }
    for (path, key, value) in [("/", "author", "Editor"), (FIRST, "lineNumberCountBy", "3")] {
        let mut props = [(key, value), ("unknownProperty", "true")];
        for _ in 0..2 {
            props.reverse();
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire(props));
            let commit = file
                .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
                .unwrap();
            assert_eq!(commit.value().warnings.len(), 1);
            assert_eq!(prop(commit.file(), path, key).as_deref(), Some(value));
        }
    }
}

#[test]
fn metadata_and_layout_replay_before_large_body_replacements() {
    let file = create(litchi_core::FileFormat::Doc)
        .unwrap()
        .set(
            "/body/p[1]",
            Props::new().with(Key::wire("text"), "x".repeat(4 * 1024 * 1024 + 1)),
        )
        .unwrap()
        .set(
            "/",
            Props::from_wire([("title", "Large"), ("autoHyphenation", "true")]),
        )
        .unwrap()
        .set(FIRST, Props::from_wire([("lineNumberCountBy", "8")]))
        .unwrap();
    let dump = file.dump().unwrap();
    let items = dump.items();
    assert_eq!(items[1].path.as_deref(), Some(FIRST));
    assert_eq!(items[2].path.as_deref(), Some("/"));
    assert_eq!(
        items
            .iter()
            .filter(|i| i.path.as_deref() == Some("/"))
            .count(),
        1
    );
    let back = replay(&file);
    assert_eq!(prop(&back, "/", "title").as_deref(), Some("Large"));
    assert_eq!(
        prop(&back, FIRST, "lineNumberCountBy").as_deref(),
        Some("8")
    );
}

#[test]
fn word97_page_lines_keep_the_stored_width_and_palette() {
    // Brc80 widths below two render as two eighths of a point.
    let bytes = include_bytes!("../../../../test-data/ole/doc/duplicate-style-names.doc");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let value = prop(&file, FIRST, "pgBorders.left").unwrap();
    assert_eq!(value, "single;1;008000;1");
    let same = file
        .set(FIRST, Props::from_wire([("pgBorders.left", value)]))
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), bytes);
}

#[test]
fn column_gaps_are_per_section_and_survive_other_edits() {
    use litchi_doc::section::columns::{Column, Layout};
    let mut writer = litchi_doc::Builder::new();
    writer.add_paragraph("Three columns").unwrap();
    writer
        .set_section_columns(
            Layout::unequal(
                vec![
                    Column::new(2500, Some(220)).unwrap(),
                    Column::new(2600, Some(320)).unwrap(),
                    Column::new(3000, None).unwrap(),
                ],
                false,
            )
            .unwrap(),
        )
        .unwrap();
    let file = super::layout::built(writer);
    let err = file
        .add(
            "/body",
            litchi_ops::NewNode::wire("section").prop(Key::wire("Columns"), "3,1cm"),
        )
        .unwrap_err();
    assert_eq!(err.code(), litchi_ops::Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("Columns"));
    let changed = file
        .set(
            FIRST,
            Props::from_wire([("paperSrc.other", "5"), ("columns", "3")]),
        )
        .unwrap();
    assert_eq!(
        prop(&changed, FIRST, "columns.equalWidth").as_deref(),
        Some("false")
    );
    assert_eq!(
        prop(&changed, FIRST, "colSpaces").as_deref(),
        Some("220,320")
    );
}

#[test]
fn compatible_page_line_fallbacks_survive_equal_edits() {
    let file = create(litchi_core::FileFormat::Doc).unwrap();
    for (name, legacy) in [("double", 3), ("outset", 0x12), ("inset", 0x11)] {
        let line = format!("{name};8;FFCC99;2");
        let settings = Props::from_wire([("pgBorders.top", line.as_str())]);
        let mut bytes = file
            .set(FIRST, settings.clone())
            .unwrap()
            .to_bytes()
            .unwrap();
        let pos = bytes
            .windows(4)
            .rposition(|b| b == [0x2b, 0x70, 8, legacy])
            .unwrap();
        bytes[pos + 4] = 0;
        let imported = open_bytes(bytes.clone()).unwrap();
        assert_eq!(
            imported.set(FIRST, settings).unwrap().to_bytes().unwrap(),
            bytes
        );
        assert_eq!(prop(&replay(&imported), FIRST, "pgBorders.top"), Some(line));
    }
}

#[test]
fn legacy_note_defaults_do_not_create_section_overrides() {
    for (bytes, key, expected, count) in [
        (
            include_bytes!("../../../../test-data/govdocs1/doc/161786.doc").as_slice(),
            "footnotePr.numRestart",
            "eachPage",
            3,
        ),
        (
            include_bytes!("../../../../test-data/govdocs1/doc/798311.doc").as_slice(),
            "endnotePr.numFmt",
            "decimal",
            2,
        ),
        (
            include_bytes!("../../../../test-data/poi/test-data/document/test.doc").as_slice(),
            "footnotePr.numFmt",
            "lowerLetter",
            1,
        ),
    ] {
        let file = open_bytes(bytes.to_vec()).unwrap();
        for i in 1..=count {
            let path = format!("/section[{i}]");
            assert_eq!(prop(&file, &path, key).as_deref(), Some(expected));
            let copy = file
                .set(path.as_str(), Props::from_wire([(key, expected)]))
                .unwrap();
            assert_eq!(copy.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn producer_dop_extension_survives_field_edits() {
    use litchi_cfb::{OleFile, OleFileLimits};
    fn dop(bytes: &[u8]) -> Vec<u8> {
        let mut ole = OleFile::open(std::io::Cursor::new(bytes), OleFileLimits::default()).unwrap();
        let word = ole.open_stream(&["WordDocument"]).unwrap();
        let table = ole
            .open_stream(&[if word[11] & 2 != 0 {
                "1Table"
            } else {
                "0Table"
            }])
            .unwrap();
        let dword = |at: usize| u32::from_le_bytes(word[at..at + 4].try_into().unwrap()) as usize;
        let offset = dword(154 + 31 * 8);
        table[offset..offset + dword(158 + 31 * 8)].to_vec()
    }
    let bytes = include_bytes!("../../../../test-data/ole/doc/documentProperties.doc");
    let mut expected = dop(bytes);
    assert_eq!(expected.len(), 610);
    let file = open_bytes(bytes.to_vec()).unwrap();
    let position = prop(&file, FIRST, "footnotePr.pos").unwrap();
    assert_eq!(position, "pageBottom");
    let same = file
        .set(FIRST, Props::from_wire([("footnotePr.pos", position)]))
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), bytes);
    let changed = file
        .set("/", Props::from_wire([("defaultTabStop", "501")]))
        .unwrap()
        .set(
            FIRST,
            Props::from_wire([("footnotePr.numFmt", "upperRoman")]),
        )
        .unwrap();
    assert_eq!(
        prop(&changed, "/", "defaultTabStop").as_deref(),
        Some("501")
    );
    assert_eq!(
        prop(&changed, FIRST, "footnotePr.numFmt").as_deref(),
        Some("upperRoman")
    );
    expected[10..12].copy_from_slice(&501u16.to_le_bytes());
    expected[492..494].copy_from_slice(&1u16.to_le_bytes());
    assert_eq!(dop(&changed.to_bytes().unwrap()), expected);
}

#[test]
fn a_box_supplies_only_unspecified_edges() {
    let doc = create(litchi_core::FileFormat::Doc).unwrap();
    for all in ["box", "all"] {
        let mut settings = [
            ("pgBorders", all),
            ("pgBorders", all),
            ("pgBorders.left", "double;8;aa8800;10"),
            ("pgBorders.left", "double;8;aa8800;10"),
        ];
        for _ in 0..2 {
            settings.reverse();
            let changed = doc.set(FIRST, Props::from_wire(settings)).unwrap();
            assert_eq!(
                prop(&changed, FIRST, "pgBorders.top").as_deref(),
                Some("single;32;;0")
            );
            assert_eq!(
                prop(&changed, FIRST, "pgBorders.left").as_deref(),
                Some("double;8;AA8800;10")
            );
            assert_eq!(
                changed
                    .set(FIRST, Props::from_wire(settings))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                changed.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn unsupported_word_settings_report_the_input_key_and_keep_siblings() {
    use litchi_ops::{
        BatchItem, Code,
        batch::{Options, Unsupported},
    };
    let doc = create(litchi_core::FileFormat::Doc).unwrap();
    for (name, value) in [
        ("FootnotePr.NumFmt", "bahtText"),
        ("endnotePr.numFmt", "custom"),
        ("FOOTNOTEPR.pos", "sectEnd"),
        ("ENDnotePr.numRestart", "eachPage"),
        ("textDirection", "tbLrV"),
        ("textDirection", "off"),
        ("formProt", "none"),
        ("pgBorders.left", "apples;8"),
        ("lineNumberCountBY", "101"),
        ("lineNumberDistance", "31681"),
        ("endnotePr.NumStart", "20000"),
        ("footnotePr.numStart", "16384"),
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(FIRST.into());
        item.props = Some(Props::from_wire([(name, value), ("titlePage", "true")]));
        let error = doc.apply(&item).unwrap_err();
        assert_eq!(
            (error.code(), error.property_wire()),
            (Code::UnsupportedProperty, Some(name))
        );
        let result = doc
            .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(result.value().warnings[0].property_wire(), Some(name));
        assert_eq!(
            prop(result.file(), FIRST, "titlePage").as_deref(),
            Some("true")
        );
    }

    for (path, key, value) in [
        (FIRST, "pgBorders.top", "wave;200;FF0000;5"),
        (FIRST, "pgBorders.left", "single;1"),
        (FIRST, "lineNumberCountBY", "-1"),
        (FIRST, "paperSrc.first", "65536"),
        (FIRST, "endnotePr.pos", "garbage"),
        ("/", "DEFAULTTabStop", "40000"),
        ("/", "DOCGRID.linePitch", "0"),
        ("/", "docGrid.charSpace", "2147483648"),
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire([(key, value)]));
        let error = doc
            .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
            .unwrap_err();
        assert_eq!(
            (error.code(), error.property_wire()),
            (Code::InvalidValue, Some(key))
        );
    }
}

#[test]
fn mixed_root_edit_is_atomic_and_addresses_the_final_grid() {
    let original =
        include_bytes!("../../../../test-data/microsoft-office/word/word-tables-layout.doc");
    let doc = open_bytes(original.to_vec()).unwrap();
    let mut settings = [
        ("title", "Printing"),
        ("mirrorMargins", "true"),
        ("docGrid.type", "lines"),
        ("docGrid.linePitch", "401"),
    ];
    for _ in 0..2 {
        settings.reverse();
        let commit = doc
            .edit(|tx| {
                tx.set("/", Props::from_wire(settings))?;
                Ok::<_, litchi_ops::Error>(())
            })
            .unwrap();
        let saved = reopen(commit.file());
        for (key, value) in settings {
            assert_eq!(prop(&saved, "/", key).as_deref(), Some(value));
        }
        let before = litchi_doc::Package::from_bytes(original)
            .unwrap()
            .document();
        let after = litchi_doc::Package::from_bytes(&saved.to_bytes().unwrap())
            .unwrap()
            .document();
        assert_eq!(before.sections()[0], after.sections()[0]);
        assert_eq!(after.sections()[1].page_grid.line_pitch_twips, Some(401));
        assert_eq!(
            saved
                .set("/", Props::from_wire(settings))
                .unwrap()
                .to_bytes()
                .unwrap(),
            saved.to_bytes().unwrap()
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            original
        );
    }
    assert!(
        doc.set(
            "/",
            Props::from_wire([("mirrorMargins", "true"), ("created", "yesterday")])
        )
        .is_err()
    );
    assert_eq!(doc.to_bytes().unwrap(), original);
}

#[test]
fn omitted_page_setup_gets_one_warning() {
    let file = create(litchi_core::FileFormat::Doc).unwrap();
    let message = |f: &super::File| {
        f.dump()
            .unwrap()
            .warnings()
            .iter()
            .filter(|e| e.message().contains("DOC section settings"))
            .count()
    };
    assert_eq!(message(&file), 0);
    let changed = file
        .set(
            FIRST,
            Props::from_wire([
                ("marginTop", "1cm"),
                ("pageStart", "9"),
                ("columns", "2"),
                ("titlePage", "true"),
            ]),
        )
        .unwrap();
    assert_eq!(message(&changed), 1);
}

#[test]
fn unrepresentable_ole_time_can_be_skipped_in_a_mixed_edit() {
    use litchi_ops::{
        BatchItem,
        batch::{Options, Unsupported},
    };
    let doc = create(litchi_core::FileFormat::Doc).unwrap();
    let mut item = BatchItem::new("set");
    item.path = Some("/".into());
    item.props = Some(Props::from_wire([
        ("title", "Calendar"),
        ("CrEaTeD", "1500-01-01T00:00:00Z"),
        ("mirrorMargins", "true"),
    ]));
    let result = doc
        .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    assert_eq!(result.value().warnings[0].property_wire(), Some("CrEaTeD"));
    assert_eq!(
        prop(result.file(), "/", "title").as_deref(),
        Some("Calendar")
    );
    assert_eq!(
        prop(result.file(), "/", "mirrorMargins").as_deref(),
        Some("true")
    );
}

#[test]
fn added_break_owns_its_layout_and_keeps_the_final_section() {
    use litchi_ops::NewNode;
    let doc = open_bytes(super::story_doc())
        .unwrap()
        .set(
            FIRST,
            Props::from_wire([("type", "oddPage"), ("marginLeft", "32pt")]),
        )
        .unwrap();
    let mut values = [
        ("type", "continuous"),
        ("orientation", "landscape"),
        ("columns", "2"),
        ("columnSpace", "1.27cm"),
        ("pageStart", "7"),
        ("lineNumbers", "continuous"),
        ("pgBorders.left", "double;12;FF0000;8"),
        ("pgBorders.display", "firstPage"),
        ("paperSrc.other", "4"),
        ("formProt", "false"),
        ("footnotePr.numStart", "5"),
    ];
    for parent in ["/body", "/"] {
        values.reverse();
        let result = doc
            .edit(|tx| {
                let node = NewNode::wire("section").with_props(Props::from_wire(values))?;
                assert_eq!(tx.add(parent, node)?.to_string(), FIRST);
                tx.set(FIRST, Props::from_wire(values))?;
                Ok::<_, litchi_ops::Error>(())
            })
            .unwrap();
        let saved = reopen(result.file());
        for (key, value) in values {
            assert_eq!(prop(&saved, FIRST, key).as_deref(), Some(value), "{key}");
            assert_eq!(
                prop(&saved, "/section[2]", key),
                prop(&doc, FIRST, key),
                "{key}"
            );
        }
        assert_eq!(prop(&saved, FIRST, "marginLeft").as_deref(), Some("32pt"));
        assert_eq!(
            prop(&saved, "/body/section[1]", "type").as_deref(),
            Some("oddPage")
        );
        assert!(saved.get("/body/section[2]").is_err());
        assert_eq!(
            prop(&saved, FIRST, "pageWidth"),
            prop(&doc, FIRST, "pageHeight")
        );
        assert_eq!(super::text(&saved, "/header[1]"), "Header text");
        assert_eq!(super::text(&saved, "/body/p[1]"), "Body");
        assert_eq!(
            saved
                .set(FIRST, Props::from_wire(values))
                .unwrap()
                .to_bytes()
                .unwrap(),
            saved.to_bytes().unwrap()
        );
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            doc.to_bytes().unwrap()
        );
        let next = saved.add("/body", NewNode::wire("sectPr")).unwrap();
        assert_eq!(next.path.to_string(), "/section[2]");
        assert_eq!(
            prop(&next.file, "/section[2]", "type").as_deref(),
            Some("nextPage")
        );
        assert_eq!(
            prop(&next.file, "/section[3]", "type").as_deref(),
            Some("oddPage")
        );
    }
}

#[test]
fn section_add_rejects_duplicate_keys_and_conflicting_geometry() {
    use litchi_ops::{Code, NewNode};
    let doc = create(litchi_core::FileFormat::Doc).unwrap();
    for (mut pairs, code) in [
        (
            [("columns", "2,1cm"), ("columnSpace", "1cm")],
            Code::UnsupportedProperty,
        ),
        (
            [("pageWidth", "10cm"), ("WIDTH", "10cm")],
            Code::UnsupportedProperty,
        ),
        (
            [("orientation", "portrait"), ("pageWidth", "14in")],
            Code::InvalidValue,
        ),
    ] {
        for _ in 0..2 {
            pairs.reverse();
            let node = NewNode::wire("section")
                .with_props(Props::from_wire(pairs))
                .unwrap();
            assert_eq!(doc.add("/body", node).unwrap_err().code(), code);
        }
    }
}

#[test]
fn section_page_numbers_accept_the_word_alias_and_name_unavailable_formats() {
    use litchi_ops::{Code, NewNode};
    let doc = create(litchi_core::FileFormat::Doc).unwrap();
    let node = |format| NewNode::wire("section").prop(Key::wire("pageNumberFmt"), format);
    let saved = doc.add("/", node("japaneseDigitalTen")).unwrap().file;
    assert_eq!(
        prop(&saved, FIRST, "pageNumFmt").as_deref(),
        Some("japaneseDigitalTenThousand")
    );
    for (value, code) in [
        ("custom", Code::UnsupportedProperty),
        ("nonsense", Code::InvalidValue),
    ] {
        let error = doc.add("/", node(value)).unwrap_err();
        assert_eq!(error.code(), code);
        assert_eq!(error.property_wire(), Some("pageNumberFmt"));
    }
}
