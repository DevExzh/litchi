//! Unified writes of OpenDocument presentations: scene
//! splices through the leaf `Package::edit()`, exact no-ops, coalesced
//! batches, metadata, creation and atomic publication.

#![cfg(feature = "odp")]

use litchi_core::FileFormat;
use litchi_ops::capabilities::Verb;
use litchi_ops::{Code, File, NewNode, Placement, props};

fn fixture(relative: &str) -> std::path::PathBuf {
    std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(relative)
}

fn open(relative: &str) -> File {
    litchi_ops::open_bytes(std::fs::read(fixture(relative)).unwrap()).unwrap()
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap_or_else(|error| panic!("{path}: {error}"))
        .view()
        .text()
        .unwrap()
        .map(|text| text.into_owned())
        .unwrap_or_default()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.to_string())
}

/// The `content.xml` of a published package.
fn content(file: &File) -> String {
    let package = litchi_odp::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    package.presentation().unwrap().content_xml().to_owned()
}

fn reopen(file: &File) -> File {
    litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap()
}

#[test]
fn text_sets_rewrite_only_their_ranges() {
    let file = open("odf/corpus/impress-basic.odp");
    let before = file.to_bytes().unwrap();
    let source = content(&file);
    let updated = file
        .set(
            "/slide[1]/shape[1]",
            props! { litchi_ops::Key::wire("text") => "New title" },
        )
        .unwrap();
    assert_eq!(text(&updated, "/slide[1]/shape[1]"), "New title");
    // The input handle is unchanged.
    assert_eq!(file.to_bytes().unwrap(), before);
    assert_eq!(text(&file, "/slide[1]/shape[1]"), "OL");
    // Bytes before the title frame's text box are identical.
    let changed = content(&updated);
    let first_difference = source
        .bytes()
        .zip(changed.bytes())
        .position(|(left, right)| left != right)
        .unwrap();
    assert!(source[..first_difference].contains("presentation:class=\"title\""));
    let tail = 64;
    assert_eq!(
        &source[source.len() - tail..],
        &changed[changed.len() - tail..]
    );

    let reopened = reopen(&updated);
    assert_eq!(text(&reopened, "/slide[1]/shape[1]"), "New title");

    let paragraph = updated
        .set(
            "/slide[1]/shape[2]/paragraph[2]",
            props! { litchi_ops::Key::wire("text") => "Two  spaced" },
        )
        .unwrap();
    assert_eq!(
        text(&paragraph, "/slide[1]/shape[2]/paragraph[2]"),
        "Two  spaced"
    );
    assert_eq!(text(&paragraph, "/slide[1]/shape[2]/paragraph[1]"), "Eins");
    let run = paragraph
        .set(
            "/slide[1]/shape[2]/paragraph[3]/run[1]",
            props! { litchi_ops::Key::wire("text") => "Drei" },
        )
        .unwrap();
    assert_eq!(text(&run, "/slide[1]/shape[2]/paragraph[3]"), "Drei");
    let notes = run
        .set(
            "/slide[1]/notes",
            props! { litchi_ops::Key::wire("text") => "Speaker\nnotes" },
        )
        .unwrap();
    assert_eq!(text(&notes, "/slide[1]/notes"), "Speaker\nnotes");
    assert_eq!(
        text(&reopen(&notes), "/slide[1]/notes/paragraph[2]"),
        "notes"
    );
}

#[test]
fn exact_noops_publish_the_source_bytes() {
    let file = open("odf/corpus/impress-basic.odp");
    let before = file.to_bytes().unwrap();
    let same = file
        .set(
            "/slide[1]/shape[1]",
            props! { litchi_ops::Key::wire("text") => "OL" },
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), before);
    let x = prop(&file, "/slide[1]/shape[1]", "x").unwrap();
    let same = file
        .set(
            "/slide[1]/shape[1]",
            props! { litchi_ops::Key::wire("x") => x.as_str() },
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), before);
    let commit = file
        .edit(|tx| {
            tx.set(
                "/slide[1]/shape[2]/paragraph[1]",
                props! { litchi_ops::Key::wire("text") => "Eins" },
            )?;
            Ok(())
        })
        .unwrap();
    assert!(!commit.diagnostics().changed());
    assert!(commit.patch().is_noop());
    assert_eq!(commit.file().to_bytes().unwrap(), before);
}

#[test]
fn geometry_names_and_cells_set() {
    let file = open("odf/odp/cellspan.odp");
    let updated = file
        .set(
            "/slide[1]/table[1]",
            props! { litchi_ops::Key::wire("name") => "Grid", litchi_ops::Key::wire("width") => "12cm", litchi_ops::Key::wire("x") => "1in" },
        )
        .unwrap();
    assert_eq!(
        prop(&updated, "/slide[1]/table[1]", "name").as_deref(),
        Some("Grid")
    );
    assert_eq!(
        prop(&updated, "/slide[1]/table[1]", "width").as_deref(),
        Some("12cm")
    );
    assert_eq!(
        prop(&updated, "/slide[1]/table[1]", "x").as_deref(),
        Some("2.54cm")
    );
    let cell = updated
        .set(
            "/slide[1]/table[1]/tr[1]/tc[1]",
            props! { litchi_ops::Key::wire("text") => "Cell one" },
        )
        .unwrap();
    assert_eq!(
        text(&reopen(&cell), "/slide[1]/table[1]/tr[1]/tc[1]"),
        "Cell one"
    );
    // Field runs and unknown keys are typed refusals.
    let error = file
        .set(
            "/slide[1]/table[1]",
            props! { litchi_ops::Key::wire("fill") => "FF0000" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    let error = file
        .set(
            "/slide[1]/table[1]",
            props! { litchi_ops::Key::wire("width") => "-1cm" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn slides_shapes_and_paragraphs_add_remove_move_and_swap() {
    let file = open("odf/odp/tdf169979.odp");
    assert_eq!(file.query("slide").unwrap().count(), 3);
    let added = file
        .add(
            "/",
            NewNode::wire("slide").prop(litchi_ops::Key::wire("name"), "Appendix"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/slide[4]");
    let file4 = added.file;
    assert_eq!(
        prop(&file4, "/slide[4]", "name").as_deref(),
        Some("Appendix")
    );
    let shape = file4
        .add(
            "/slide[4]",
            NewNode::wire("shape")
                .prop(litchi_ops::Key::wire("text"), "Hello\nWorld")
                .prop(litchi_ops::Key::wire("width"), "10cm")
                .prop(litchi_ops::Key::wire("height"), "3cm")
                .prop(litchi_ops::Key::wire("name"), "Box"),
        )
        .unwrap();
    assert_eq!(shape.path.to_string(), "/slide[4]/shape[1]");
    assert_eq!(text(&shape.file, "/slide[4]/shape[1]"), "Hello\nWorld");
    let paragraph = shape
        .file
        .add(
            "/slide[4]/shape[1]",
            NewNode::wire("paragraph")
                .prop(litchi_ops::Key::wire("text"), "Middle")
                .at(Placement::Position(litchi_core::Position::new(1))),
        )
        .unwrap();
    assert_eq!(
        paragraph.path.to_string(),
        "/slide[4]/shape[1]/paragraph[2]"
    );
    assert_eq!(
        text(&paragraph.file, "/slide[4]/shape[1]"),
        "Hello\nMiddle\nWorld"
    );
    let removed = paragraph
        .file
        .remove("/slide[4]/shape[1]/paragraph[1]")
        .unwrap();
    assert_eq!(text(&removed, "/slide[4]/shape[1]"), "Middle\nWorld");

    let moved = removed.move_to("/slide[4]", Placement::Start).unwrap();
    assert_eq!(
        prop(&moved, "/slide[1]", "name").as_deref(),
        Some("Appendix")
    );
    let swapped = moved.swap("/slide[1]", "/slide[2]").unwrap();
    assert_eq!(
        prop(&swapped, "/slide[2]", "name").as_deref(),
        Some("Appendix")
    );
    let gone = swapped.remove("/slide[2]").unwrap();
    assert_eq!(gone.query("slide").unwrap().count(), 3);
    let reopened = reopen(&gone);
    assert_eq!(reopened.query("slide").unwrap().count(), 3);
    assert_eq!(
        text(&reopened, "/slide[1]/shape[1]"),
        text(&file, "/slide[1]/shape[1]")
    );

    // A shape removal and z-order move on one slide.
    let shape_removed = gone.remove("/slide[1]/shape[1]").unwrap();
    assert!(shape_removed.find("/slide[1]/shape[1]").unwrap().is_none());

    // The last slide stays.
    let single = open("odf/corpus/impress-basic.odp");
    assert_eq!(
        single.remove("/slide[1]").unwrap_err().code(),
        Code::InvalidArgument
    );
}

#[test]
fn metadata_reads_and_sets() {
    let file = open("odf/corpus/impress-basic.odp");
    let updated = file
        .set(
            "/metadata",
            props! { litchi_ops::Key::wire("title") => "Deck", litchi_ops::Key::wire("subject") => "Unified", litchi_ops::Key::wire("keywords") => litchi_ops::PropValue::Null },
        )
        .unwrap();
    let metadata = reopen(&updated).metadata().unwrap().unwrap();
    assert_eq!(metadata.title.as_deref(), Some("Deck"));
    assert_eq!(metadata.subject.as_deref(), Some("Unified"));
    assert_eq!(metadata.author.as_deref(), Some("pair3"));
    let error = file
        .set(
            "/metadata",
            props! { litchi_ops::Key::wire("company") => "Litchi" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    let error = file
        .set(
            "/metadata",
            props! { litchi_ops::Key::wire("nonsense") => "x" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
}

#[test]
fn batches_coalesce_into_one_leaf_commit() {
    let file = open("odf/corpus/impress-basic.odp");
    let commit = file
        .edit(|tx| {
            for (index, text) in ["a", "b", "c", "d", "e"].iter().enumerate() {
                tx.set(
                    format!("/slide[1]/shape[2]/paragraph[{}]", index + 1).as_str(),
                    props! { litchi_ops::Key::wire("text") => *text },
                )?;
            }
            tx.set(
                "/slide[1]/shape[1]",
                props! { litchi_ops::Key::wire("name") => "Head", litchi_ops::Key::wire("width") => "20cm" },
            )?;
            Ok(())
        })
        .unwrap();
    assert_eq!(commit.diagnostics().operations(), 6);
    assert_eq!(commit.diagnostics().commits(), 1);
    assert_eq!(text(commit.file(), "/slide[1]/shape[2]/paragraph[5]"), "e");
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());

    // A story set and then one of its paragraphs: the second resolves
    // against the first's result.
    let commit = file
        .edit(|tx| {
            tx.set(
                "/slide[1]/shape[2]",
                props! { litchi_ops::Key::wire("text") => "x\ny" },
            )?;
            tx.set(
                "/slide[1]/shape[2]/paragraph[2]",
                props! { litchi_ops::Key::wire("text") => "z" },
            )?;
            Ok(())
        })
        .unwrap();
    assert_eq!(commit.diagnostics().commits(), 2);
    assert_eq!(text(commit.file(), "/slide[1]/shape[2]"), "x\nz");

    // A failed batch leaves the input unchanged and names the item.
    let before = file.to_bytes().unwrap();
    let error = file
        .edit(|tx| {
            tx.set(
                "/slide[1]/shape[1]",
                props! { litchi_ops::Key::wire("text") => "ok" },
            )?;
            tx.set(
                "/slide[1]/shape[9]",
                props! { litchi_ops::Key::wire("text") => "missing" },
            )?;
            Ok(())
        })
        .unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn create_save_and_flat_refusals() {
    let created = litchi_ops::create(FileFormat::Odp).unwrap();
    assert_eq!(created.query("slide").unwrap().count(), 1);
    let added = created
        .add(
            "/slide[1]",
            NewNode::wire("shape")
                .prop(litchi_ops::Key::wire("text"), "Created")
                .prop(litchi_ops::Key::wire("width"), "8cm")
                .prop(litchi_ops::Key::wire("height"), "2cm"),
        )
        .unwrap();
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("created.odp");
    added.file.save_as(&path).unwrap();
    let reopened = litchi_ops::open(&path).unwrap();
    assert_eq!(text(&reopened, "/slide[1]/shape[1]"), "Created");
    // A path-opened file saves to its origin atomically.
    let edited = reopened
        .set(
            "/slide[1]/shape[1]",
            props! { litchi_ops::Key::wire("text") => "Saved" },
        )
        .unwrap();
    edited.save().unwrap();
    assert_eq!(
        text(&litchi_ops::open(&path).unwrap(), "/slide[1]/shape[1]"),
        "Saved"
    );
    assert_eq!(
        std::fs::read_dir(directory.path()).unwrap().count(),
        1,
        "no staging file is left"
    );
    // An existing destination is kept when the caller refuses overwrites.
    let saved = std::fs::read(&path).unwrap();
    let refused = created.save_with(
        litchi_ops::SaveTo::Path(&path),
        &litchi_ops::SaveOptions::new().overwrite(litchi_ops::Overwrite::Refuse),
    );
    assert!(refused.is_err());
    assert_eq!(std::fs::read(&path).unwrap(), saved);

    for (index, relative) in [
        "libreoffice-core/sd/qa/unit/data/draw-image-link.fodp",
        "libreoffice-core/sd/qa/unit/data/draw-object-link.fodp",
    ]
    .into_iter()
    .enumerate()
    {
        let source_path = fixture(relative);
        let flat = litchi_ops::open(&source_path).unwrap();
        // A flat presentation edits its packaged projection and
        // republishes the edit into its flat bytes (`flat_odf_unified.rs`).
        // The projection admission now handles these producers' empty
        // master-page names; prove that the page rename is real and
        // reversible, rather than accepting a false no-op.
        let capabilities = flat.capabilities();
        assert!(capabilities.verb(Verb::Set).is_supported());
        assert!(capabilities.verb(Verb::Get).is_supported());
        let before = flat.to_bytes().unwrap();
        let original = prop(&flat, "/slide[1]", "name").unwrap();
        let renamed = flat
            .set("/slide[1]", props! { litchi_ops::Key::wire("name") => "x" })
            .unwrap();
        assert_eq!(prop(&renamed, "/slide[1]", "name").as_deref(), Some("x"));
        assert_ne!(renamed.to_bytes().unwrap(), before);
        let restored = renamed
            .set(
                "/slide[1]",
                props! { litchi_ops::Key::wire("name") => original.as_str() },
            )
            .unwrap();
        assert_eq!(prop(&restored, "/slide[1]", "name"), Some(original));
        assert_eq!(restored.to_bytes().unwrap(), before);
        let copy = directory.path().join(format!("copy-{index}.fodp"));
        flat.save_as(&copy).unwrap();
        assert_eq!(
            std::fs::read(&copy).unwrap(),
            std::fs::read(&source_path).unwrap()
        );
    }
}

#[cfg(unix)]
fn check_replaced_origin(replace: impl FnOnce(&std::path::Path)) {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("slides.odp");
    let original = std::fs::read(fixture("odf/corpus/impress-basic.odp")).unwrap();
    std::fs::write(&path, &original).unwrap();
    let file = litchi_ops::open(&path).unwrap();
    std::fs::rename(&path, dir.path().join("original.odp")).unwrap();
    replace(&path);
    let (send, recv) = std::sync::mpsc::channel();
    let worker = std::thread::spawn(move || {
        let edited = file.add("/", NewNode::wire("slide")).unwrap().file;
        send.send((file.to_bytes().unwrap(), edited.text().unwrap()))
            .unwrap();
    });
    let (bytes, text) = recv
        .recv_timeout(std::time::Duration::from_secs(3))
        .expect("edit blocked on replacement path");
    worker.join().unwrap();
    let expected = litchi_ops::open_bytes(original.clone())
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file;
    assert_eq!(text, expected.text().unwrap());
    assert!(bytes == original, "save used replacement bytes");
}

#[cfg(unix)]
#[test]
fn edits_use_the_opened_presentation_after_path_replacement() {
    check_replaced_origin(|path| {
        std::fs::copy(fixture("odf/corpus/impress-master-layouts.odp"), path).unwrap();
    });
}

#[cfg(unix)]
#[test]
fn edits_never_open_a_replacement_fifo() {
    check_replaced_origin(|path| {
        assert!(
            std::process::Command::new("mkfifo")
                .arg(path)
                .status()
                .unwrap()
                .success()
        );
    });
}

#[test]
fn graphic_edits_reuse_the_private_presentation_style_and_keep_its_other_properties() {
    use litchi_ops::Key;
    let file = open("odf/corpus/impress-basic.odp");
    let path = "/slide[1]/shape[1]";
    let original = prop(&file, path, "style").unwrap();
    assert_eq!(prop(&file, path, "valign").as_deref(), Some("center"));
    let commit = file
        .edit(|tx| {
            use litchi_ops::keys::odp::shape;
            tx.set(
                path,
                props! {
                    shape::FILL => "123456", shape::OPACITY => 0.35, Key::wire("line") => "#FF0000",
                    Key::wire("lineOpacity") => 0.8, Key::wire("lineCap") => "flat",
                    shape::LINE_JOIN => "round", Key::wire("shadow") => "445566"
                },
            )?;
            tx.set(
                path,
                props! {
                    Key::wire("lineWidth") => "2pt", shape::WRAP => false, Key::wire("bold") => true
                },
            )?;
            Ok(())
        })
        .unwrap();
    let changed = reopen(commit.file());
    let xml = content(&changed);
    let derived = prop(&changed, path, "style").unwrap();
    assert_eq!(derived, original);
    assert!(xml.contains(&format!("presentation:style-name=\"{derived}\"")));
    assert!(xml.contains(r#"style:parent-style-name="Default-title""#));
    assert!(xml.contains(r#"fo:min-height="2.916cm""#));
    assert!(xml.contains("draw:opacity=\"35%\""));
    assert_eq!(
        changed
            .get(path)
            .unwrap()
            .get(litchi_ops::keys::odp::shape::OPACITY)
            .unwrap(),
        Some(0.35)
    );
    assert_eq!(prop(&changed, path, "fill").as_deref(), Some("#123456"));
    assert_eq!(prop(&changed, path, "shadow").as_deref(), Some("#445566"));
    assert_eq!(prop(&changed, path, "lineCap").as_deref(), Some("flat"));
    assert_eq!(prop(&changed, path, "lineJoin").as_deref(), Some("round"));
    assert_eq!(prop(&changed, path, "lineOpacity").as_deref(), Some("0.8"));
    assert_eq!(prop(&changed, path, "line").as_deref(), Some("#FF0000"));
    assert_eq!(prop(&changed, path, "lineWidth").as_deref(), Some("2pt"));
    assert_eq!(prop(&changed, path, "bold").as_deref(), Some("true"));
    assert_eq!(prop(&changed, path, "valign").as_deref(), Some("center"));
    let again = changed
        .set(path, props! { Key::wire("opacity") => 0.35 })
        .unwrap();
    assert_eq!(again.to_bytes().unwrap(), changed.to_bytes().unwrap());
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
}

#[test]
fn new_text_box_styles_round_trip() {
    use litchi_ops::Key;
    let file = litchi_ops::create(FileFormat::Odp).unwrap();
    let added = file
        .add(
            "/slide[1]",
            NewNode::wire("textbox")
                .prop(Key::wire("text"), "a\nb")
                .prop(Key::wire("width"), "4cm")
                .prop(Key::wire("height"), "2cm")
                .prop(Key::wire("name"), "Label")
                .prop(Key::wire("fill"), "abcdef")
                .prop(Key::wire("margin"), "4pt")
                .prop(Key::wire("valign"), "bottom")
                .prop(Key::wire("autoFit"), "shape")
                .prop(Key::wire("size"), "17pt")
                .prop(Key::wire("italic"), true)
                .prop(Key::wire("wrap"), true)
                .prop(Key::wire("zorder"), 3),
        )
        .unwrap();
    let path = "/slide[1]/textbox[1]";
    let changed = reopen(&added.file);
    for (key, value) in [
        ("fill", "#ABCDEF"),
        ("margin", "4pt"),
        ("valign", "bottom"),
        ("autoFit", "shape"),
        ("size", "17pt"),
        ("italic", "true"),
        ("wrap", "true"),
        ("zorder", "3"),
    ] {
        assert_eq!(prop(&changed, path, key).as_deref(), Some(value), "{key}");
    }
    assert_eq!(text(&changed, path), "a\nb");
    assert!(
        changed
            .set(path, props! { Key::wire("opacity") => 1.1 })
            .is_err()
    );
    assert!(
        changed
            .set(path, props! { Key::wire("lineWidth") => "-1pt" })
            .is_err()
    );
    assert!(
        changed
            .set(path, props! { Key::wire("valign") => "diagonal" })
            .is_err()
    );
}

#[test]
fn slide_show_settings_and_root_metadata_publish_separately() {
    use litchi_ops::Key;
    let file = open("odf/corpus/impress-basic.odp");
    let deck = file
        .set("/", props! { Key::wire("title") => "Review"})
        .unwrap();
    let saved = deck
        .set(
            "/",
            props! {
                Key::wire("show.startPage") => "OL", Key::wire("show.pause") => "PT2S",
                Key::wire("show.useTimings") => false, Key::wire("show.loop") => true,
                Key::wire("show.animation") => false, Key::wire("show.transitionOnClick") => true
            },
        )
        .unwrap_or_else(|e| panic!("{}", e.message()));
    let saved = reopen(&saved);
    let xml = content(&saved);
    assert!(xml.contains("presentation:mouse-visible=\"false\""));
    assert!(xml.contains("presentation:force-manual=\"true\""));
    assert!(xml.contains("presentation:animations=\"disabled\""));
    assert_eq!(prop(&saved, "/", "show.loop").as_deref(), Some("true"));
    assert_eq!(prop(&saved, "/", "show.pause").as_deref(), Some("PT2S"));
    assert_eq!(prop(&saved, "/", "show.startPage").as_deref(), Some("OL"));
    assert_eq!(prop(&saved, "/", "title").as_deref(), Some("Review"));
    assert!(
        saved
            .set("/", props! { Key::wire("show.pause") => "later"})
            .is_err()
    );
    assert!(
        saved
            .set("/", props! { Key::wire("show.startPage") => "missing"})
            .is_err()
    );
    let new = litchi_ops::create(FileFormat::Odp)
        .unwrap()
        .set("/", props! { Key::wire("show.loop") => true})
        .unwrap();
    assert_eq!(
        prop(&reopen(&new), "/", "show.loop").as_deref(),
        Some("true")
    );
}

#[test]
fn connector_references_and_shared_graphic_styles_use_document_prefixes() {
    let xml = concat!(
        r#"<o:document-content xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:d="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" o:version="1.3">"#,
        r##"<o:automatic-styles><s:style s:family="graphic" s:name="box"><s:graphic-properties d:fill="solid" d:fill-color="#112233"/><s:paragraph-properties fo:text-align="center"/></s:style></o:automatic-styles>"##,
        r#"<o:body><o:presentation><d:page d:name="A"><d:custom-shape d:id="a" d:style-name="box"/><d:rect d:id="b" d:style-name="box"/>"#,
        r#"<d:connector d:type="curve" d:start-shape="a" d:start-glue-point="1" d:end-shape="b" d:end-glue-point="3"/></d:page></o:presentation></o:body></o:document-content>"#
    );
    let mut writer =
        litchi_odp::core::PackageWriter::new(litchi_odp::core::StreamingArchiveLimits::default());
    writer
        .set_mimetype("application/vnd.oasis.opendocument.presentation")
        .unwrap();
    writer.add_file("content.xml", xml.as_bytes()).unwrap();
    let file = litchi_ops::open_bytes(writer.finish_to_bytes().unwrap()).unwrap();
    let path = "/slide[1]/connector[1]";
    for (key, value) in [
        ("shape", "curve"),
        ("startShape", "a"),
        ("endShape", "b"),
        ("startIdx", "3"),
        ("endIdx", "1"),
    ] {
        assert_eq!(prop(&file, path, key).as_deref(), Some(value));
    }
    let saved = reopen(
        &file
            .set(
                "/slide[1]/shape[1]",
                props! { litchi_ops::Key::wire("fill") => "none" },
            )
            .unwrap_or_else(|e| panic!("{}", e.message())),
    );
    assert_eq!(
        prop(&saved, "/slide[1]/shape[1]", "fill").as_deref(),
        Some("none")
    );
    assert_eq!(
        prop(&saved, "/slide[1]/shape[2]", "fill").as_deref(),
        Some("#112233")
    );
    assert_eq!(content(&saved).matches("fo:text-align=").count(), 2);
}

fn drawing_with_styles(styles: &str, objects: &str, common: &str) -> File {
    use litchi_odp::core::{PackageWriter, StreamingArchiveLimits};
    let namespaces = concat!(
        r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
        r#"xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" "#,
        r#"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" "#,
        r#"xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" "#,
        r#"xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" office:version="1.3""#
    );
    let xml = format!(
        r#"<office:document-content {namespaces}><office:automatic-styles>{styles}</office:automatic-styles><office:body><office:presentation><draw:page draw:name="A">{objects}</draw:page></office:presentation></office:body></office:document-content>"#
    );
    let common = format!(
        "<office:document-styles {namespaces}><office:styles>{common}</office:styles></office:document-styles>"
    );
    let mut writer = PackageWriter::new(StreamingArchiveLimits::default());
    writer
        .set_mimetype("application/vnd.oasis.opendocument.presentation")
        .unwrap();
    writer.add_file("content.xml", xml.as_bytes()).unwrap();
    writer.add_file("styles.xml", common.as_bytes()).unwrap();
    litchi_ops::open_bytes(writer.finish_to_bytes().unwrap()).unwrap()
}

#[test]
fn outline_colour_preserves_local_and_inherited_dashes() {
    use litchi_ops::Key;
    let file = drawing_with_styles(
        concat!(
            r#"<style:style style:name="local" style:family="graphic"><style:graphic-properties draw:stroke="dash" draw:stroke-dash="Fine"/></style:style>"#,
            r#"<style:style style:name="inherited" style:family="graphic" style:parent-style-name="parent"/>"#,
            r#"<style:style style:name="off" style:family="graphic" style:parent-style-name="parent"><style:graphic-properties draw:stroke="none"/></style:style>"#,
        ),
        r#"<draw:rect draw:style-name="local"/><draw:rect draw:style-name="inherited"/><draw:rect draw:style-name="off"/><draw:rect draw:style-name="parent"/><draw:rect/>"#,
        r#"<style:style style:name="parent" style:family="graphic"><style:graphic-properties draw:stroke="dash" draw:stroke-dash="Fine"/></style:style>"#,
    );
    for (index, solid) in [(1, 0), (2, 0), (3, 1), (4, 0), (5, 1)] {
        let path = format!("/slide[1]/shape[{index}]");
        let edited = reopen(
            &file
                .set(path.as_str(), props! { Key::wire("line") => "ff0000" })
                .unwrap(),
        );
        let xml = content(&edited);
        assert_eq!(
            xml.matches("draw:stroke=\"solid\"").count(),
            solid,
            "{path}: {xml}"
        );
        assert!(xml.contains("draw:stroke=\"dash\" draw:stroke-dash=\"Fine\""));
        assert_eq!(prop(&edited, &path, "line").as_deref(), Some("#FF0000"));
    }
}

#[test]
fn style_edits_preserve_styles_referenced_by_class_lists() {
    let style = r#"<style:style style:name="shared" style:family="graphic"/>"#;
    for prefix in ["draw", "presentation"] {
        let objects = format!(
            r#"<draw:rect draw:style-name="shared"/><draw:rect {prefix}:class-names="other&#9;sh&#97;red last"/>"#
        );
        let path = "/slide[1]/shape[1]";
        let edited = drawing_with_styles(style, &objects, "")
            .set(path, props! { litchi_ops::Key::wire("fill") => "abcdef" })
            .unwrap();
        assert!(content(&edited).contains(style));
        assert_eq!(
            prop(&reopen(&edited), path, "fill").as_deref(),
            Some("#ABCDEF")
        );
    }
}

#[test]
fn repeated_style_edits_preserve_identity_and_compact_percentages() {
    use litchi_ops::Key;
    let path = "/slide[1]/shape[1]";
    let file = drawing_with_styles(
        r#"<style:style style:name="only" style:family="graphic"/>"#,
        r#"<draw:rect draw:style-name="only"/><draw:frame draw:style-name="other" presentation:style-name="title"/>"#,
        "",
    );
    let commit = file
        .edit(|tx| {
            tx.set(path, props! { Key::wire("opacity") => 0.07 })?;
            tx.set(path, props! { Key::wire("lineOpacity") => 0.3 })?;
            Ok(())
        })
        .unwrap();
    let edited = reopen(commit.file());
    let xml = content(&edited);
    assert_eq!(xml.matches("<style:style ").count(), 1, "{xml}");
    assert!(xml.contains("draw:opacity=\"7%\""));
    assert!(xml.contains("svg:stroke-opacity=\"30%\""));
    assert_eq!(prop(&edited, path, "style").as_deref(), Some("only"));
    let error = edited
        .set(
            "/slide[1]/shape[2]",
            props! { Key::wire("fill") => "abcdef" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert!(prop(&open("odf/odp/tdf169979.odp"), path, "margin").is_none());
}

#[test]
fn rotated_zero_coordinates_allow_translation_on_either_axis() {
    use litchi_ops::Key;
    let path = "/slide[1]/shape[1]";
    for (coords, x, y) in [
        (r#"svg:x="0cm" svg:y="0cm""#, "0cm", "0cm"),
        (r#"svg:x="0in""#, "0in", "0cm"),
        (r#"svg:y="-0.0mm""#, "0cm", "-0.0mm"),
        (r#"svg:x="0" svg:y="0pt""#, "0", "0pt"),
    ] {
        let shape = format!(r#"<draw:rect {coords} draw:transform="rotate (0.3)"/>"#);
        let file = drawing_with_styles("", &shape, "");
        let moved = file.set(path, props! { Key::wire("x") => "4cm" }).unwrap();
        assert!(content(&moved).contains(&format!("rotate (0.3) translate (4cm {y})")));
        let moved = file.set(path, props! { Key::wire("y") => "5cm" }).unwrap();
        assert!(content(&moved).contains(&format!("rotate (0.3) translate ({x} 5cm)")));
        let both = reopen(
            &file
                .set(
                    path,
                    props! { Key::wire("x") => "4cm", Key::wire("y") => "5cm" },
                )
                .unwrap(),
        );
        assert!(content(&both).contains("rotate (0.3) translate (4cm 5cm)"));
        assert_eq!(prop(&both, path, "x").as_deref(), Some("4cm"));
        assert_eq!(prop(&both, path, "y").as_deref(), Some("5cm"));
    }
}

#[test]
fn rotated_invalid_or_nonzero_offsets_are_not_ignored() {
    for coords in [
        r#"svg:x="0bad""#,
        r#"svg:y="unknown""#,
        r#"svg:x="0cm" svg:y="1mm""#,
    ] {
        let shape = format!(r#"<draw:rect {coords} draw:transform="rotate (0.3)"/>"#);
        let file = drawing_with_styles("", &shape, "");
        let error = file
            .set(
                "/slide[1]/shape[1]",
                props! { litchi_ops::Key::wire("x") => "4cm" },
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability, "{coords}");
    }
}

#[test]
fn rotating_an_svg_position_precludes_appending_a_translation() {
    let file = drawing_with_styles(
        "",
        r#"<draw:rect svg:x="2cm" svg:y="14cm" draw:transform="rotate (0.3)"/>"#,
        "",
    );
    for axis in ["x", "y"] {
        let error = file
            .set(
                "/slide[1]/shape[1]",
                props! { litchi_ops::Key::wire(axis) => "4cm" },
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
    }
}

#[test]
fn trailing_zero_angles_preserve_the_translation() {
    let path = "/slide[1]/shape[1]";
    for tail in [
        "rotate (0)",
        "skewX(0)",
        "skewY (-0.0)",
        "rotate(0) skewX (0rad), skewY(0deg)",
    ] {
        let shape = format!(r#"<draw:rect draw:transform="translate (1cm 2cm) {tail}"/>"#);
        let file = drawing_with_styles("", &shape, "");
        assert_eq!(prop(&file, path, "x").as_deref(), Some("1cm"), "{tail}");
        let moved = reopen(
            &file
                .set(path, props! { litchi_ops::Key::wire("y") => "5cm" })
                .unwrap(),
        );
        assert!(content(&moved).contains(&format!("translate (1cm 5cm) {tail}")));
        assert_eq!(prop(&moved, path, "y").as_deref(), Some("5cm"));
    }
}

#[test]
fn ambiguous_translations_are_neither_read_nor_edited() {
    let path = "/slide[1]/shape[1]";
    for tail in [
        "rotate (0.3)",
        "skewX (0) skewY (1)",
        "rotate (0bad)",
        "scale (0)",
        ",",
    ] {
        let shape = format!(r#"<draw:rect draw:transform="translate (6cm 14cm) {tail}"/>"#);
        let file = drawing_with_styles("", &shape, "");
        for axis in ["x", "y"] {
            assert_eq!(prop(&file, path, axis), None, "{tail}");
            let error = file
                .set(path, props! { litchi_ops::Key::wire(axis) => "4cm" })
                .unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedCapability, "{tail}");
        }
    }
}

#[test]
fn transformed_position_updates_both_coordinates_without_losing_rotation() {
    use litchi_ops::Key;
    let path = "/slide[1]/shape[1]";
    let file = drawing_with_styles(
        "",
        r#"<draw:custom-shape draw:transform="rotate (0.5) translate (3cm 5cm)"/>"#,
        "",
    );
    let x = file.set(path, props! { Key::wire("x") => "2cm" }).unwrap();
    assert!(content(&x).contains("rotate (0.5) translate (2cm 5cm)"));
    let both = reopen(
        &x.set(
            path,
            props! { Key::wire("x") => "1cm", Key::wire("y") => "-4cm" },
        )
        .unwrap(),
    );
    let xml = content(&both);
    assert!(xml.contains("rotate (0.5) translate (1cm -4cm)"), "{xml}");
    assert!(!xml.contains("svg:x=") && !xml.contains("svg:y="));
    assert_eq!(prop(&both, path, "x").as_deref(), Some("1cm"));
    assert_eq!(prop(&both, path, "y").as_deref(), Some("-4cm"));
}

#[test]
fn presentation_writes_validate_each_key_and_undo_as_one_edit() {
    use litchi_ops::Key;
    let file = open("odf/corpus/impress-basic.odp");
    for (key, value, code) in [
        ("opacity", "0", Code::UnsupportedProperty),
        ("show.loop", "wrong", Code::InvalidValue),
        ("show.pause", "00:00:05", Code::InvalidValue),
        ("show.startPage", "missing", Code::InvalidValue),
    ] {
        let error = file
            .set("/", props! { Key::wire(key) => value })
            .unwrap_err();
        assert_eq!(error.code(), code, "{key}");
        assert_eq!(error.property_wire(), Some(key));
    }
    let commit = file
        .edit(|tx| {
            tx.set(
                "/",
                props! { Key::wire("title") => "Together", Key::wire("show.loop") => true },
            )?;
            Ok(())
        })
        .unwrap();
    let saved = reopen(commit.file());
    assert_eq!(prop(&saved, "/", "title").as_deref(), Some("Together"));
    assert_eq!(prop(&saved, "/", "show.loop").as_deref(), Some("true"));
    // This Impress package declares 1.2 on the root file entry, but
    // omits the manifest element's version. Promoting it to 1.3 prevents import.
    let package = litchi_odf_common::OwnedPackage::from_bytes(saved.to_bytes().unwrap()).unwrap();
    let manifest = String::from_utf8(package.get_file("META-INF/manifest.xml").unwrap()).unwrap();
    assert!(manifest.contains(r#"manifest:version="1.2""#));
    assert!(!manifest.contains(r#"manifest:version="1.3""#));
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn matching_batch_edits_share_one_style_and_keep_nested_references() {
    use litchi_ops::Key;
    let file = drawing_with_styles(
        concat!(
            r#"<style:style style:name="both" style:family="graphic"/>"#,
            r#"<style:style style:name="nested" style:family="graphic"/>"#,
        ),
        concat!(
            r#"<draw:rect draw:style-name="both"/><draw:rect draw:style-name="both"/>"#,
            r#"<draw:rect draw:style-name="nested"/><draw:g><draw:rect draw:style-name="n&#101;sted"/></draw:g>"#,
        ),
        "",
    );
    let commit = file
        .edit(|tx| {
            for index in 1..=3 {
                tx.set(
                    format!("/slide[1]/shape[{index}]").as_str(),
                    props! { Key::wire("fill") => "ABCDEF" },
                )?;
            }
            Ok(())
        })
        .unwrap();
    let changed = reopen(commit.file());
    assert_eq!(content(&changed).matches("<style:style ").count(), 3);
    for index in 1..=3 {
        let path = format!("/slide[1]/shape[{index}]");
        assert_eq!(prop(&changed, &path, "fill").as_deref(), Some("#ABCDEF"));
    }
    assert_eq!(prop(&changed, "/slide[1]/group[1]/shape[1]", "fill"), None);
}

#[test]
fn connectors_report_presets_and_preserve_custom_glue_points() {
    let file = drawing_with_styles(
        "",
        concat!(
            r#"<draw:rect draw:id="a"/>"#,
            r#"<draw:connector draw:start-shape="a" draw:end-shape="a" draw:end-glue-point="7"/>"#,
            r#"<draw:connector draw:type="line"/><draw:connector draw:type="lines"/>"#,
        ),
        "",
    );
    for (i, expected) in [(1, "elbow"), (2, "straight"), (3, "elbow")] {
        assert_eq!(
            prop(&file, &format!("/slide[1]/connector[{i}]"), "shape").as_deref(),
            Some(expected)
        );
    }
    assert_eq!(
        prop(&file, "/slide[1]/connector[1]", "startIdx").as_deref(),
        Some("0")
    );
    assert_eq!(
        prop(&file, "/slide[1]/connector[1]", "endIdx").as_deref(),
        Some("7")
    );
}

#[test]
fn indented_flat_styles_support_graphic_and_text_edits() {
    use litchi_ops::Key;
    let file = open("libreoffice-core/xmloff/qa/unit/data/theme.fodp");
    let path = "/slide[1]/shape[1]";
    let saved = reopen(
        &file
            .set(
                path,
                props! { Key::wire("fill") => "AABBCC", Key::wire("bold") => true },
            )
            .unwrap_or_else(|e| panic!("{}", e.message())),
    );
    assert_eq!(prop(&saved, path, "fill").as_deref(), Some("#AABBCC"));
    assert_eq!(prop(&saved, path, "bold").as_deref(), Some("true"));
    assert_eq!(text(&saved, path), text(&file, path));
}

const TABLE: &str = "/slide[1]/table[1]";
const CELL: &str = "/slide[1]/table[1]/tr[1]/tc[1]";

#[test]
fn table_template_and_shared_dimensions() {
    use litchi_ops::Key;
    let file = open("odf/odp/cellspan.odp");
    let before = content(&file);
    let commit = file.edit(|tx| {
        tx.set(CELL, props! {
            Key::wire("fill") => "FF0088", Key::wire("border.all") => "2pt solid 00FF00",
            Key::wire("padding") => "3pt", Key::wire("valign") => "center", Key::wire("wrap") => false,
            Key::wire("strike") => "single", Key::wire("align") => "right", Key::wire("bold") => true
        })?;
        tx.set(CELL, props! { Key::wire("border.left") => "none", Key::wire("padding.right") => "5pt" })?;
        tx.set(TABLE, props! {
            Key::wire("colWidths") => "3cm,4cm,5cm,2cm", Key::wire("rowHeight") => "2cm",
            Key::wire("alt") => "A & B", Key::wire("zorder") => 2_i64,
            Key::wire("firstRow") => false, Key::wire("lastRow") => true,
            Key::wire("firstCol") => true, Key::wire("lastCol") => false,
            Key::wire("bandedRows") => false, Key::wire("bandedCols") => true
        })?;
        Ok(())
    }).unwrap();
    let saved = reopen(commit.file());
    for (key, value) in [
        ("fill", "#FF0088"),
        ("border.left", "none"),
        ("border.right", "2pt solid #00FF00"),
        ("padding.right", "5pt"),
        ("padding.top", "3pt"),
        ("valign", "center"),
        ("wrap", "false"),
        ("align", "right"),
        ("strike", "single"),
        ("bold", "true"),
    ] {
        assert_eq!(prop(&saved, CELL, key).as_deref(), Some(value), "{key}");
    }
    for (key, value) in [
        ("width", "14cm"),
        ("height", "6cm"),
        ("colWidths", "3cm,4cm,5cm,2cm"),
        ("rowHeight", "2cm"),
        ("alt", "A & B"),
        ("zorder", "2"),
        ("firstRow", "false"),
        ("lastRow", "true"),
        ("firstCol", "true"),
        ("lastCol", "false"),
        ("bandedRows", "false"),
        ("bandedCols", "true"),
    ] {
        assert_eq!(prop(&saved, TABLE, key).as_deref(), Some(value), "{key}");
    }
    let xml = content(&saved);
    assert!(xml.contains(r#"style:parent-style-name="gray3""#));
    assert!(
        xml.contains(
            &before[before
                .find("<table:table-cell table:number-columns-spanned")
                .unwrap()..before.find("</table:table-row>").unwrap()]
        )
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    assert_eq!(
        file.set(
            "/slide[1]/table[1]/tr[1]/tc[3]",
            props! { Key::wire("fill") => "FFFFFF" }
        )
        .unwrap_err()
        .code(),
        Code::UnsupportedCapability
    );
    assert!(
        file.set(TABLE, props! { Key::wire("colWidths") => "2cm" })
            .is_err()
    );
    assert!(
        file.set(CELL, props! { Key::wire("border.top") => "bad" })
            .is_err()
    );
}

#[test]
fn flat_cell_keeps_shared_style_and_rejects_repeats() {
    use litchi_ops::Key;
    let xml = FLAT_TABLE;
    let flat = |xml: &str| litchi_ops::open_bytes(xml.as_bytes().to_vec()).unwrap();
    let file = flat(xml);
    let commit = file
        .edit(|tx| {
            tx.set(CELL, props! {
            Key::wire("fill") => "FF0088", Key::wire("margin.left") => "2cm",
            Key::wire("border.tl2br") => "1pt dashed #FF0000", Key::wire("border.tr2bl") => "none"
        })?;
            Ok(())
        })
        .unwrap();
    let saved = reopen(commit.file());
    assert_eq!(prop(&saved, CELL, "fill").as_deref(), Some("#FF0088"));
    assert_eq!(prop(&saved, CELL, "padding.top").as_deref(), Some("1cm"));
    assert_eq!(prop(&saved, CELL, "padding.left").as_deref(), Some("2cm"));
    assert_eq!(
        prop(&saved, CELL, "border.tl2br").as_deref(),
        Some("1pt dashed #FF0000")
    );
    assert_eq!(prop(&saved, CELL, "border.tr2bl").as_deref(), Some("none"));
    assert_eq!(
        prop(&saved, "/slide[1]/table[1]/tr[1]/tc[2]", "fill").as_deref(),
        Some("#123456")
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    for xml in [
        xml.replace(
            "<t:table-row>",
            r#"<t:table-row t:number-rows-repeated="2">"#,
        ),
        xml.replace(
            "<t:table-cell ",
            r#"<t:table-cell t:number-columns-repeated="2" "#,
        ),
    ] {
        assert_eq!(
            flat(&xml)
                .set(CELL, props! { Key::wire("fill") => "000000" })
                .unwrap_err()
                .code(),
            Code::UnsupportedCapability
        );
    }
}

const FLAT_TABLE: &str = concat!(
    r#"<?xml version="1.0" encoding="UTF-8"?><office:document xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
    r#"xmlns:t="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:d="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" "#,
    r#"xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" "#,
    r#"xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.presentation">"#,
    r##"<office:automatic-styles><s:style s:name="shared" s:family="table-cell"><s:table-cell-properties f:background-color="#123456" f:padding="1cm"/></s:style></office:automatic-styles>"##,
    r#"<office:body><office:presentation><d:page d:name="A" d:master-page-name="Default"><d:frame svg:x="1cm" svg:y="1cm" svg:width="12cm" svg:height="4cm"><t:table t:name="Table"><t:table-column t:number-columns-repeated="2"/><t:table-row>"#,
    r#"<t:table-cell t:style-name="shared"><text:p>Left</text:p></t:table-cell><t:table-cell t:style-name="shared"/>"#,
    r#"</t:table-row></t:table></d:frame></d:page></office:presentation></office:body></office:document>"#
);

#[test]
fn impress_cell_overrides_stay_in_sync_on_the_copy() {
    use litchi_ops::Key;
    let xml = FLAT_TABLE.replace(r##"<s:table-cell-properties f:background-color="#123456" f:padding="1cm"/>"##, concat!(
        r##"<loext:graphic-properties d:fill="solid" d:fill-color="#123456" d:textarea-vertical-align="top" f:padding-left="1cm"/>"##,
        r#"<s:paragraph-properties f:border-top="none"/>"#
    )).replace("<office:document ", r#"<office:document xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" "#);
    let file = litchi_ops::open_bytes(xml.into_bytes()).unwrap();
    let changed = file.set(CELL, props! {
        Key::wire("fill") => "00FF00", Key::wire("valign") => "bottom",
        Key::wire("padding.left") => "2cm", Key::wire("border.top") => "3pt solid AABBCC",
        Key::wire("strike") => "double", Key::wire("font") => "Liberation Sans",
        Key::wire("size") => "14pt", Key::wire("italic") => true, Key::wire("underline") => true, Key::wire("color") => "0000FF"
    }).unwrap();
    let xml = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
    assert!(xml.contains(
        r##"d:fill-color="#00ff00" d:textarea-vertical-align="bottom" f:padding-left="2cm""##
    ));
    assert!(xml.contains(r##"<s:paragraph-properties f:border-top="3pt solid #AABBCC"/>"##));
    let saved = reopen(&changed);
    for (key, value) in [
        ("strike", "double"),
        ("font", "Liberation Sans"),
        ("size", "14pt"),
        ("italic", "true"),
        ("underline", "true"),
        ("color", "#0000FF"),
    ] {
        assert_eq!(prop(&saved, CELL, key).as_deref(), Some(value), "{key}");
    }
    assert_eq!(
        prop(&saved, "/slide[1]/table[1]/tr[1]/tc[2]", "fill").as_deref(),
        Some("#123456")
    );
}

#[test]
fn cell_replacement_formats_new_paragraphs_and_undoes_together() {
    use litchi_ops::Key;
    let file = litchi_ops::open_bytes(FLAT_TABLE.as_bytes().to_vec()).unwrap();
    let empty = "/slide[1]/table[1]/tr[1]/tc[2]";
    let commit = file
        .edit(|tx| {
            for cell in [CELL, empty] {
                tx.set(
                    cell,
                    props! {
                        Key::wire("text") => "New\ntext", Key::wire("align") => "center",
                        Key::wire("bold") => true, Key::wire("fill") => "CC0044"
                    },
                )?;
            }
            Ok(())
        })
        .unwrap();
    let saved = reopen(commit.file());
    for cell in [CELL, empty] {
        assert_eq!(text(&saved, cell), "New\ntext");
        assert_eq!(prop(&saved, cell, "align").as_deref(), Some("center"));
        assert_eq!(prop(&saved, cell, "bold").as_deref(), Some("true"));
        assert_eq!(prop(&saved, cell, "fill").as_deref(), Some("#CC0044"));
    }
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn table_resize_counts_repetitions_and_checks_the_frame() {
    use litchi_ops::Key;
    let xml = FLAT_TABLE.replace(
        "<t:table-row>",
        r#"<t:table-row t:number-rows-repeated="2">"#,
    );
    let file = litchi_ops::open_bytes(xml.into_bytes()).unwrap();
    let commit = file
        .edit(|tx| {
            tx.set(
                TABLE,
                props! {
                    Key::wire("rowHeight") => "4cm", Key::wire("colWidths") => "3cm,30mm",
                    Key::wire("width") => "60mm"
                },
            )?;
            Ok(())
        })
        .unwrap();
    let saved = reopen(commit.file());
    assert_eq!(prop(&saved, TABLE, "width").as_deref(), Some("6cm"));
    assert_eq!(prop(&saved, TABLE, "height").as_deref(), Some("8cm"));
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
    // Each repeated declaration covers two grid positions, so the
    // permitted difference is 2 * 360 + 1 EMU on either axis.
    for (key, value, extent, near, far) in [
        ("rowHeight", "4cm", "height", "2880721emu", "2880722emu"),
        ("colWidths", "3cm,3cm", "width", "2159279emu", "2159278emu"),
    ] {
        let grid = (Key::wire(key), value);
        let accepted = file
            .set(TABLE, [grid.clone(), (Key::wire(extent), near)])
            .unwrap();
        assert_eq!(
            prop(&reopen(&accepted), TABLE, extent).as_deref(),
            Some(near)
        );
        let conflict = (Key::wire(extent), far);
        for props in [[grid.clone(), conflict.clone()], [conflict, grid]] {
            let err = file.set(TABLE, props).unwrap_err();
            assert!(err.message().contains("conflict"), "{err}");
        }
    }
}

#[test]
fn libreoffice_reports_round_trip_and_copy_with_the_requested_width() {
    use litchi_ops::Key;
    let source = open("odf/odp/cellspan.odp");
    let mut reported = props::Props::new();
    for property in source.get(TABLE).unwrap().view().format().unwrap() {
        if !matches!(property.key(), "rows" | "cols") {
            reported.push(Key::wire(property.key().to_owned()), property.to_string());
        }
    }
    let same = source.set(TABLE, reported).unwrap();
    assert!(same.to_bytes().unwrap() == source.to_bytes().unwrap());

    let target = source
        .set(
            TABLE,
            props! { Key::wire("colWidths") => "2cm,2cm,2cm,2cm" },
        )
        .unwrap();
    let width = prop(&source, TABLE, "width").unwrap();
    let columns = prop(&source, TABLE, "colWidths").unwrap();
    let copied = reopen(
        &target
            .set(
                TABLE,
                props! {
                    Key::wire("width") => width.as_str(), Key::wire("colWidths") => columns.as_str()
                },
            )
            .unwrap(),
    );
    assert_eq!(prop(&copied, TABLE, "width"), Some(width));
    assert_eq!(prop(&copied, TABLE, "colWidths"), Some(columns));
}

#[test]
fn stored_row_height_supplies_missing_frame_height_and_rejects_bad_counts() {
    use litchi_ops::Key;
    let xml = FLAT_TABLE.replace(r#" svg:height="4cm""#, "")
        .replace("<t:table-row>", r#"<t:table-row t:style-name="row" t:number-rows-repeated="2">"#)
        .replace("</office:automatic-styles>", concat!(
            r#"<s:style s:name="row" s:family="table-row"><s:table-row-properties s:row-height="2cm"/></s:style>"#,
            "</office:automatic-styles>"
        ));
    let set = |xml: String| {
        litchi_ops::open_bytes(xml.into_bytes())
            .unwrap()
            .set(TABLE, props! { Key::wire("rowHeight") => "2cm" })
    };
    let saved = reopen(&set(xml.clone()).unwrap());
    assert_eq!(prop(&saved, TABLE, "height").as_deref(), Some("4cm"));
    for bad in ["0", "-1", "x"] {
        let err = set(xml.replace(r#"rows-repeated="2""#, &format!(r#"rows-repeated="{bad}""#)))
            .unwrap_err();
        assert!(
            err.message().contains("table:number-rows-repeated"),
            "{err}"
        );
    }
}

#[test]
fn cell_paint_inherits_mode_and_colour_independently() {
    use litchi_ops::Key;
    let file = |parent: &str, local: &str| {
        let xml=FLAT_TABLE.replace("<office:document ",r#"<office:document xmlns:l="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" "#)
            .replace("<office:automatic-styles>",&format!(r#"<office:styles><s:style s:name="base" s:family="table-cell"><l:graphic-properties {parent}/></s:style></office:styles><office:automatic-styles>"#))
            .replace(r#"s:name="shared""#,r#"s:name="shared" s:parent-style-name="base""#)
            .replace(r##"f:background-color="#123456" f:padding="1cm"/>"##,&format!(r#"/><l:graphic-properties {local}/>"#));
        litchi_ops::open_bytes(xml.into_bytes()).unwrap()
    };
    let color = r##"d:fill-color="#729fcf""##;
    let solid = r#"d:fill="solid""#;
    for (parent, local) in [(color, solid), (solid, color)] {
        let file = file(parent, local);
        assert_eq!(prop(&file, CELL, "fill").as_deref(), Some("#729FCF"));
        let same = file
            .set(CELL, props! {Key::wire("fill")=>"729FCF"})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
    for mode in ["none", "gradient", "hatch", "bitmap"] {
        let file = file(color, &format!(r#"d:fill="{mode}""#));
        assert_eq!(prop(&file, CELL, "fill"), None);
        let saved = reopen(
            &file
                .set(CELL, props! {Key::wire("fill")=>"729FCF"})
                .unwrap(),
        );
        assert_eq!(prop(&saved, CELL, "fill").as_deref(), Some("#729FCF"));
        assert_eq!(prop(&saved, "/slide[1]/table[1]/tr[1]/tc[2]", "fill"), None);
    }
}

#[test]
fn cell_edits_keep_legacy_text_targets_and_use_logical_column_defaults() {
    use litchi_ops::Key;
    let xml=FLAT_TABLE.replace(r#"<t:table-column t:number-columns-repeated="2"/>"#,concat!(
        r#"<t:table-column t:number-columns-repeated="2" t:default-cell-style-name="other"/>"#,
        r#"<t:table-column t:default-cell-style-name="shared"/>"#))
        .replace(r#"<t:table-cell t:style-name="shared"><text:p>Left</text:p></t:table-cell><t:table-cell t:style-name="shared"/>"#,concat!(
            r#"<t:table-cell t:number-columns-repeated="2"><text:p>Left</text:p></t:table-cell><t:table-cell/>"#,
            r#"<t:covered-table-cell><text:p/></t:covered-table-cell>"#));
    let file = litchi_ops::open_bytes(xml.into_bytes()).unwrap();
    let bold = file
        .set("/slide[1] tc", props! {Key::wire("bold")=>true})
        .unwrap();
    assert_eq!(prop(&bold, CELL, "bold").as_deref(), Some("true"));
    assert!(
        file.set(CELL, props! {Key::wire("strike")=>"single"})
            .is_err()
    );
    let target = "/slide[1]/table[1]/tr[1]/tc[2]";
    assert!(
        file.set(
            target,
            props! {Key::wire("fill")=>"00FF00",Key::wire("bold")=>true}
        )
        .is_err()
    );
    let saved = file
        .set(target, props! {Key::wire("valign")=>"bottom"})
        .unwrap();
    assert_eq!(prop(&saved, target, "fill").as_deref(), Some("#123456"));
}

#[test]
fn cell_shorthand_overlap_and_selector_style_reuse() {
    use litchi_ops::Key;
    let file = litchi_ops::open_bytes(FLAT_TABLE.as_bytes().to_vec()).unwrap();
    let saved = file
        .set("/slide[1] tc", props! {Key::wire("fill")=>"00FF00"})
        .unwrap();
    assert_eq!(
        String::from_utf8(saved.to_bytes().unwrap())
            .unwrap()
            .matches(r#"s:family="table-cell""#)
            .count(),
        2
    );
    for (all, side, value) in [
        ("padding", "margin.left", "1cm"),
        ("border.all", "border.left", "none"),
    ] {
        let err = file
            .set(CELL, props! {Key::wire(side)=>value,Key::wire(all)=>value})
            .unwrap_err();
        assert!(err.message().contains("overlap"), "{err}");
    }
}

#[test]
fn setting_reported_table_values_preserves_the_source() {
    use litchi_ops::Key;
    let xml=FLAT_TABLE
        .replace(r#"<t:table t:name="Table">"#,r#"<t:table t:name="Table" t:use-first-row-styles="1">"#)
        .replace(r##"f:background-color="#123456" f:padding="1cm""##,r##"f:background-color="#ABCDEF" f:padding="0.254cm" f:border-left="6.01pt solid #ff0000" f:border-right="0.035cm dash-dot #aaaabb" f:border-top="hidden" f:border-bottom="1pt groove #ff0000""##)
        .replace("</office:automatic-styles>",concat!(
            r#"<s:style s:name="Para" s:family="paragraph"><s:paragraph-properties f:text-align="start"/></s:style>"#,
            r#"<s:style s:name="Strike" s:family="text"><s:text-properties s:text-line-through-style="solid"/></s:style></office:automatic-styles>"#))
        .replace("<text:p>Left</text:p>",r#"<text:p text:style-name="Para"><text:span text:style-name="Strike">Left</text:span></text:p>"#);
    let file = litchi_ops::open_bytes(xml.into_bytes()).unwrap();
    let package = open("odf/odp/cellspan.odp")
        .set(TABLE, props! {Key::wire("rowHeight")=>"4cm"})
        .unwrap();
    for (doc, path, key) in [
        (&file, TABLE, "firstRow"),
        (&file, CELL, "fill"),
        (&file, CELL, "padding"),
        (&file, CELL, "border.left"),
        (&file, CELL, "border.right"),
        (&file, CELL, "border.top"),
        (&file, CELL, "border.bottom"),
        (&file, CELL, "align"),
        (&file, CELL, "strike"),
        (&package, TABLE, "colWidths"),
        (&package, TABLE, "rowHeight"),
    ] {
        let value = prop(doc, path, key).unwrap_or_else(|| panic!("missing {key}"));
        let same = doc
            .set(path, props! {Key::wire(key)=>value.as_str()})
            .unwrap();
        assert!(
            same.to_bytes().unwrap() == doc.to_bytes().unwrap(),
            "{key}={value}"
        );
    }
}
