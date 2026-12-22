//! OfficeCLI's root-level metadata writes (`set / title=...`) route to the
//! `/metadata` writer for DOCX, XLSX and PPTX.
#![cfg(all(feature = "docx", feature = "xlsx", feature = "pptx"))]

use litchi_core::{FileFormat, Metadata};
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::capabilities::Capabilities;
use litchi_ops::{BatchItem, Code, File, PropValue, Props, create, props};

const FORMATS: [FileFormat; 3] = [FileFormat::Docx, FileFormat::Xlsx, FileFormat::Pptx];

fn metadata(file: &File) -> Metadata {
    file.metadata().expect("read metadata").unwrap_or_default()
}

fn root_value(file: &File, key: &str) -> Option<String> {
    file.get("/")
        .expect("root node")
        .view()
        .format()
        .expect("root format")
        .find(|property| property.key() == key)
        .map(|property| property.value().to_string())
}

fn core() -> Props<'static> {
    Props::new()
        .with(litchi_ops::Key::wire("title"), "Q3 Field Report")
        .with(litchi_ops::Key::wire("author"), "Jane Author")
        .with(litchi_ops::Key::wire("subject"), "Finance")
        .with(litchi_ops::Key::wire("keywords"), "report,q3")
        .with(
            litchi_ops::Key::wire("description"),
            "Quarterly field summary.",
        )
        .with(litchi_ops::Key::wire("lastModifiedBy"), "Editorial")
}

#[test]
fn a_root_set_is_the_metadata_set() {
    for format in FORMATS {
        let file = create(format).expect("create");
        let before = file.to_bytes().expect("bytes");
        let root = file
            .set("/", core())
            .unwrap_or_else(|error| panic!("{format:?}: {error}"));
        let path = file
            .set("/metadata", core())
            .unwrap_or_else(|error| panic!("{format:?}: {error}"));
        // The same writer: identical packages, and the input is unchanged.
        assert_eq!(
            root.to_bytes().expect("bytes"),
            path.to_bytes().expect("bytes"),
            "{format:?}"
        );
        assert_eq!(file.to_bytes().expect("bytes"), before, "{format:?}");
        let reopened = litchi_ops::open_bytes(root.to_bytes().expect("bytes")).expect("reopen");
        for file in [&root, &reopened] {
            let value = metadata(file);
            assert_eq!(
                value.title.as_deref(),
                Some("Q3 Field Report"),
                "{format:?}"
            );
            assert_eq!(value.author.as_deref(), Some("Jane Author"), "{format:?}");
            assert_eq!(value.last_modified_by.as_deref(), Some("Editorial"));
            assert!(value.modified.is_none(), "a set never stamps modified");
            assert!(
                root_value(file, "subject").is_some_and(|value| value.contains("Finance")),
                "{format:?}"
            );
        }
        // `null` removes, and an equal value is a no-op.
        let cleared = root
            .set(
                "/",
                props! { litchi_ops::Key::wire("title") => PropValue::Null },
            )
            .unwrap();
        assert_eq!(metadata(&cleared).title, None, "{format:?}");
        let again = root
            .set(
                "/",
                props! { litchi_ops::Key::wire("title") => "Q3 Field Report" },
            )
            .unwrap();
        assert_eq!(
            again.to_bytes().unwrap(),
            root.to_bytes().unwrap(),
            "{format:?}"
        );
    }
}

#[test]
fn the_root_refuses_other_keys_by_name() {
    for format in FORMATS {
        let file = create(format).expect("create");
        let error = file
            .set("/", props! { litchi_ops::Key::wire("title") => "T", litchi_ops::Key::wire("calc.mode") => "manual" })
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{format:?}");
        assert_eq!(error.property_wire(), Some("calc.mode"), "{format:?}");
        let error = file
            .set("/", props! { litchi_ops::Key::wire("title") => "a", litchi_ops::Key::wire("TITLE") => "b" })
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidArgument, "{format:?}");
    }
    // No OOXML part stores `contentType`.
    let docx = create(FileFormat::Docx).expect("create");
    let error = docx
        .set("/", props! { litchi_ops::Key::wire("contentType") => "x" })
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("content_type"));
    // Every OOXML format writes application properties on the root too.
    for format in [FileFormat::Docx, FileFormat::Xlsx, FileFormat::Pptx] {
        let file = create(format)
            .unwrap()
            .set(
                "/",
                props! { litchi_ops::Key::wire("extended.company") => "Acme Corp", litchi_ops::Key::wire("extended.manager") => "Dana" },
            )
            .unwrap_or_else(|error| panic!("{format:?}: {error}"));
        if format == FileFormat::Docx {
            // DOCX `metadata()` is the core properties; the root reads
            // the application ones.
            assert_eq!(
                root_value(&file, "extended.company").as_deref(),
                Some("Acme Corp")
            );
            assert_eq!(
                root_value(&file, "extended.manager").as_deref(),
                Some("Dana")
            );
        } else {
            assert_eq!(metadata(&file).company.as_deref(), Some("Acme Corp"));
            assert_eq!(metadata(&file).manager.as_deref(), Some("Dana"));
        }
    }
}

#[test]
fn warn_skips_the_other_root_keys_and_writes_the_metadata() {
    let warn = Options::new().unsupported(Unsupported::Warn);
    for format in FORMATS {
        let file = create(format).expect("create");
        let mut item = BatchItem::new("set");
        item.path = Some("/".into());
        item.props = Some(
            Props::new()
                .with(litchi_ops::Key::wire("author"), "Jane")
                .with(litchi_ops::Key::wire("theme.color.dk1"), "1A1A1A")
                .with(litchi_ops::Key::wire("title"), "T"),
        );
        let commit = file
            .apply_with(&item, &warn)
            .unwrap_or_else(|error| panic!("{format:?}: {error}"));
        let skipped: Vec<_> = commit
            .value()
            .warnings
            .iter()
            .map(|warning| warning.property_wire())
            .collect();
        if matches!(format, FileFormat::Docx | FileFormat::Pptx) {
            assert!(skipped.is_empty());
            assert_eq!(
                root_value(commit.file(), "theme.color.dk1").as_deref(),
                Some("#1A1A1A")
            );
        } else {
            assert_eq!(skipped, [Some("theme.color.dk1")], "{format:?}");
        }
        assert_eq!(metadata(commit.file()).title.as_deref(), Some("T"));
        assert_eq!(metadata(commit.file()).author.as_deref(), Some("Jane"));
        assert!(commit.diagnostics().changed(), "{format:?}");
    }
}

#[test]
fn transactions_replay_and_invert_root_sets() {
    for format in FORMATS {
        let file = create(format).expect("create");
        let commit = file
            .edit(|edit| {
                edit.set(
                    "/",
                    props! { litchi_ops::Key::wire("title") => "In a transaction" },
                )?;
                edit.set(
                    "/metadata",
                    props! { litchi_ops::Key::wire("author") => "Ada" },
                )?;
                Ok(())
            })
            .unwrap_or_else(|error| panic!("{format:?}: {error}"));
        assert!(!commit.patch().is_noop(), "{format:?}");
        let after = commit.file().clone();
        assert_eq!(metadata(&after).title.as_deref(), Some("In a transaction"));
        assert_eq!(metadata(&after).author.as_deref(), Some("Ada"));
        let replayed = commit.patch().apply(&file).expect("replay");
        assert_eq!(metadata(&replayed).author.as_deref(), Some("Ada"));
        let restored = commit.patch().inverse().apply(&after).expect("inverse");
        assert_eq!(metadata(&restored).title, None, "{format:?}");
        // An equal value is a no-op transaction.
        let same = after
            .edit(|edit| {
                edit.set(
                    "/",
                    props! { litchi_ops::Key::wire("title") => "In a transaction" },
                )?;
                Ok(())
            })
            .expect("no-op");
        assert!(same.patch().is_noop(), "{format:?}");
    }
}

#[test]
fn the_root_claims_set_for_its_document_property_keys() {
    for format in FORMATS {
        let report = Capabilities::of(format);
        let root = report
            .elements()
            .find(|element| matches!(element.name(), "document" | "workbook" | "presentation"))
            .expect("root element");
        assert!(root.operations().set, "{format:?}");
        for key in ["title", "author", "subject", "lastModifiedBy", "created"] {
            let property = root.property(litchi_ops::Key::wire(key)).expect(key);
            assert!(property.get() && property.set(), "{format:?} {key}");
        }
        // XLSX can author the producer’s reported page count.
        if let Some(property) = root.property(litchi_ops::Key::wire("extended.pages")) {
            assert_eq!(property.set(), format == FileFormat::Xlsx, "{format:?}");
        }
    }
}

/// OfficeCLI's `word/document-formatting.sh:28`: DOCX
/// application properties and custom properties on the root, read back as
/// `extended.*`; the core properties and the main document are untouched,
/// and a transaction step replays and inverts them.
#[test]
fn docx_root_writes_application_and_custom_properties() {
    let file = create(FileFormat::Docx).expect("create");
    let file = file
        .set(
            "/",
            props! { litchi_ops::Key::wire("title") => "Q3 Field Report" },
        )
        .expect("core");
    let before = file.to_bytes().expect("bytes");
    let after = file
        .set(
            "/",
            props! {
                litchi_ops::Key::wire("extended.company") => "Acme Corp",
                litchi_ops::Key::wire("extended.manager") => "Dana Lead",
                litchi_ops::Key::wire("extended.template") => "Normal.dotm",
            },
        )
        .expect("extended");
    assert_eq!(
        root_value(&after, "extended.company").as_deref(),
        Some("Acme Corp")
    );
    assert_eq!(
        root_value(&after, "extended.manager").as_deref(),
        Some("Dana Lead")
    );
    assert_eq!(
        root_value(&after, "extended.template").as_deref(),
        Some("Normal.dotm")
    );
    assert_eq!(metadata(&after).title.as_deref(), Some("Q3 Field Report"));
    let reopened = litchi_ops::open_bytes(after.to_bytes().expect("bytes")).expect("reopen");
    assert_eq!(
        root_value(&reopened, "extended.company").as_deref(),
        Some("Acme Corp")
    );
    // An equal value publishes nothing.
    let same = after
        .set(
            "/",
            props! { litchi_ops::Key::wire("extended.company") => "Acme Corp" },
        )
        .expect("same");
    assert_eq!(
        same.to_bytes().expect("bytes"),
        after.to_bytes().expect("bytes")
    );
    // Custom properties, in a transaction that replays and inverts.
    let commit = file
        .edit(|edit| {
            edit.set(
                "/",
                props! { litchi_ops::Key::wire("custom.Reviewed") => true, litchi_ops::Key::wire("company") => "Acme" },
            )?;
            Ok(())
        })
        .expect("custom");
    assert!(!commit.patch().is_noop());
    assert_eq!(
        root_value(commit.file(), "extended.company").as_deref(),
        Some("Acme")
    );
    let restored = commit
        .patch()
        .inverse()
        .apply(commit.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().expect("bytes"), before);
    let replayed = commit.patch().apply(&file).expect("replay");
    assert_eq!(
        root_value(&replayed, "extended.company").as_deref(),
        Some("Acme")
    );
}

#[test]
fn docx_theme_slots_and_typefaces_follow_root_transactions() {
    let bytes = create(FileFormat::Docx).unwrap().to_bytes().unwrap();
    for mode in [litchi_ops::SourceMode::Eager, litchi_ops::SourceMode::Auto] {
        let file = litchi_ops::open_bytes_with(
            bytes.clone(),
            &litchi_ops::OpenOptions::new().source_mode(mode),
        )
        .unwrap();
        assert_eq!(
            root_value(&file, "theme.name").as_deref(),
            Some("Office Theme")
        );
        for key in [
            "theme.colorScheme",
            "theme.fontScheme",
            "theme.formatScheme",
        ] {
            assert_eq!(root_value(&file, key).as_deref(), Some("Office"));
        }
        assert_eq!(
            root_value(&file, "theme.color.dk1").as_deref(),
            Some("#000000")
        );
        assert_eq!(
            root_value(&file, "theme.color.lt1").as_deref(),
            Some("#FFFFFF")
        );
        let mut props = Props::new();
        let mut expected = Vec::new();
        for (i, slot) in [
            "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "dk1", "dk2", "lt1",
            "lt2", "hlink", "folHlink",
        ]
        .iter()
        .enumerate()
        {
            expected.push((format!("theme.color.{slot}"), format!("#AC11{i:02X}")));
        }
        for family in ["major", "minor"] {
            for script in ["latin", "eastAsia"] {
                expected.push((
                    format!("theme.font.{family}.{script}"),
                    format!("{family} & '{script}'"),
                ));
            }
        }
        for (key, value) in &expected {
            props = props.with(litchi_ops::Key::wire(key.as_str()), value.as_str());
        }
        let commit = file
            .edit(|edit| {
                edit.set("/", props.clone())?;
                Ok(())
            })
            .unwrap();
        assert!(commit.diagnostics().changed());
        let edited = commit.patch().apply(&file).unwrap();
        let updated = edited.to_bytes().unwrap();
        let reopened = litchi_ops::open_bytes(updated.clone()).unwrap();
        for (key, value) in &expected {
            assert_eq!(root_value(&reopened, key).as_ref(), Some(value), "{key}");
        }
        assert_eq!(
            reopened.set("/", props).unwrap().to_bytes().unwrap(),
            updated
        );
        let restored = commit.patch().inverse().apply(&edited).unwrap();
        assert_eq!(restored.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn docx_theme_refusals_are_atomic() {
    let file = create(FileFormat::Docx).unwrap();
    for (key, value) in [
        ("theme.color.accent1", "accent2"),
        ("theme.name", "A"),
        ("theme.fontScheme", "B"),
    ] {
        let err = file
            .set("/", Props::from_wire([("title", "draft"), (key, value)]))
            .unwrap_err();
        assert_eq!(err.property_wire(), Some(key));
        assert!(metadata(&file).title.is_none());
    }
    assert_eq!(
        file.set(
            "/",
            Props::from_wire([("theme.color.dk1", "123456"), ("THEME.COLOR.DK1", "987654")])
        )
        .unwrap_err()
        .code(),
        Code::InvalidArgument
    );
}

#[test]
fn docx_theme_read_and_write_choose_the_same_typed_target() {
    use litchi_opc::{
        BlobPart, PackURI,
        constants::{content_type, relationship_type},
    };
    use litchi_ops::{OpenOptions, SourceMode};
    let original = litchi_docx::Package::new().unwrap();
    let theme = original.theme_xml().unwrap().unwrap();
    let first = PackURI::new("/word/theme/theme1.xml").unwrap();
    let second = PackURI::new("/word/theme/custom.xml").unwrap();
    let mut edit = original.edit_opc();
    edit.package_mut().add_part(Box::new(BlobPart::new_shared(
        first.clone(),
        "application/xml".into(),
        theme.clone(),
    )));
    let untyped = edit.commit().unwrap().into_package();
    let mut edit = original.edit_opc();
    let opc = edit.package_mut();
    opc.add_part(Box::new(BlobPart::new(
        second,
        content_type::OFC_THEME.into(),
        std::str::from_utf8(&theme)
            .unwrap()
            .replace("Office Theme", "Custom")
            .into_bytes(),
    )));
    let main = opc.main_document_part().unwrap().partname().clone();
    opc.get_part_mut(&main)
        .unwrap()
        .rels_mut()
        .add_relationship(
            relationship_type::THEME.into(),
            "theme/custom.xml".into(),
            "aFirst".into(),
            false,
        );
    let duplicate = edit.commit().unwrap().into_package();
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let options = OpenOptions::new().source_mode(mode);
        let set =
            |file: &File| file.set("/", Props::from_wire([("theme.color.accent1", "E13759")]));
        let file = litchi_ops::open_bytes_with(untyped.to_bytes().unwrap(), &options).unwrap();
        assert_eq!(root_value(&file, "theme.name"), None);
        assert_eq!(set(&file).unwrap_err().code(), Code::PathNotFound);
        let file = litchi_ops::open_bytes_with(duplicate.to_bytes().unwrap(), &options).unwrap();
        assert_eq!(root_value(&file, "theme.name").as_deref(), Some("Custom"));
        let bytes = set(&file).unwrap().to_bytes().unwrap();
        let saved = litchi_docx::Package::from_bytes(&bytes).unwrap();
        assert_eq!(
            saved.opc_package().get_part(&first).unwrap().blob(),
            theme.as_slice()
        );
        let updated = litchi_ops::open_bytes_with(bytes, &options).unwrap();
        assert_eq!(
            root_value(&updated, "theme.color.accent1").as_deref(),
            Some("#E13759")
        );
    }
}

#[test]
fn docx_restoring_a_theme_rgb_is_a_byte_noop() {
    let file = create(FileFormat::Docx).unwrap();
    let key = "theme.color.accent2";
    let original = root_value(&file, key).unwrap();
    let restored = file
        .edit(|edit| {
            edit.set("/", Props::from_wire([(key, "010203")]))?;
            edit.set("/", Props::from_wire([(key, original.as_str())]))?;
            Ok(())
        })
        .unwrap();
    assert!(!restored.diagnostics().changed());
    assert_eq!(
        file.to_bytes().unwrap(),
        restored.file().to_bytes().unwrap()
    );
}

#[test]
fn docx_root_groups_share_one_commit_and_roll_back_together() {
    use litchi_ops::{OpenOptions, SourceMode};
    let bytes = create(FileFormat::Docx).unwrap().to_bytes().unwrap();
    let keys = [
        "title",
        "docDefaults.bold",
        "updateFields",
        "theme.color.accent1",
    ];
    let values = [
        PropValue::from("Hello"),
        true.into(),
        true.into(),
        "112233".into(),
    ];
    let mixed = |items| Props::from_wire(keys.into_iter().zip(items));
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file =
            litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        let commit = file
            .edit(|edit| edit.set("/", mixed(values.clone())))
            .unwrap();
        assert_eq!(commit.diagnostics().commits(), 1);
        assert_eq!(commit.diagnostics().leaf_operations(), 3);
        let edited = commit.patch().apply(&file).unwrap();
        let reopened = litchi_ops::open_bytes(edited.to_bytes().unwrap()).unwrap();
        for (key, expected) in keys.into_iter().zip(["Hello", "true", "true", "#112233"]) {
            assert_eq!(
                root_value(&reopened, key).as_deref(),
                Some(expected),
                "{key}"
            );
        }
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&edited)
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
        let noop = edited
            .edit(|edit| edit.set("/", mixed(values.clone())))
            .unwrap();
        assert!(noop.patch().is_noop());
        assert_eq!(noop.diagnostics().leaf_operations(), 0);

        for (i, replacement) in [
            PropValue::from("Updated"),
            false.into(),
            false.into(),
            "445566".into(),
        ]
        .into_iter()
        .enumerate()
        {
            let mut items = values.clone();
            items[i] = replacement.clone();
            let one = edited
                .edit(|edit| edit.set("/", Props::from_wire([(keys[i], replacement)])))
                .unwrap();
            let combined = edited.edit(|edit| edit.set("/", mixed(items))).unwrap();
            assert!(combined.diagnostics().changed(), "{}", keys[i]);
            assert_eq!(combined.diagnostics().commits(), 1);
            assert_eq!(
                combined.diagnostics().leaf_operations(),
                one.diagnostics().leaf_operations()
            );
            assert_eq!(
                combined.file().to_bytes().unwrap(),
                one.file().to_bytes().unwrap()
            );
        }
        for (i, bad) in [
            PropValue::Bool(false),
            "sideways".into(),
            "invalid".into(),
            "auto".into(),
        ]
        .into_iter()
        .enumerate()
        {
            let mut items = values.clone();
            items[i] = bad;
            let error = file.edit(|edit| edit.set("/", mixed(items))).unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue);
            assert_eq!(error.property_wire(), Some(keys[i]));
            assert_eq!(file.to_bytes().unwrap(), bytes);
        }
    }
}
