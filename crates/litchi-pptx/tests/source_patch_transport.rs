//! A source-local change can be saved and undone even when the transport
//! grammar cannot describe the edit.
use std::sync::Arc;

use litchi_core::{OwnedSource, Position, edit::RefusalKind};
use litchi_pptx::{
    opened::{TextAssignment, TextBody, TextProperties, TextTarget},
    source::{Edit, Package, Patch},
    transition::{Kind, Transition},
};

fn sample() -> Package {
    let input = include_bytes!("../../../test-data/ooxml/pptx/sample.pptx");
    Package::from_read_at(Arc::new(OwnedSource::new(input.to_vec()))).unwrap()
}

fn stage(edit: &mut Edit, operation: &str) -> litchi_pptx::Result<()> {
    let zero = Position::new(0);
    let one = Position::new(1);
    let body = TextBody::Shape { shape: zero };
    let text = TextProperties::default().with_text("Second");
    let bold = TextProperties::default().with_bold(Some(true));
    let assignment = [TextAssignment::new(TextTarget::Shape { shape: zero }, bold)];
    match operation {
        "set_slide_transition" => {
            edit.set_slide_transition(0, Some(&Transition::new(Kind::Fade { black: None })))?;
        },
        "set_text_properties" => {
            edit.set_text_properties(0, &assignment)?;
        },
        "set_text_property_chunks" => {
            edit.set_text_property_chunks(0, &[&assignment])?;
        },
        "set_text_property_chunks_per_edit" => {
            edit.set_text_property_chunks_per_edit(0, &[&assignment])?;
        },
        "insert_paragraph" => edit.insert_paragraph(0, body, one, text)?,
        "insert_run" => edit.insert_run(0, body, zero, one, text)?,
        "plain" => {
            edit.set_text_properties(
                0,
                &[TextAssignment::new(TextTarget::Shape { shape: zero }, text)],
            )?;
        },
        "append" => {
            edit.add_text_box(0, "Garden", (1, 2, 90000, 190000))?;
        },
        "hide" => {
            edit.set_slide_hidden(0, true)?;
        },
        "insert" => {
            edit.insert_slide(one, "Blank")?;
        },
        _ => unreachable!(),
    }
    Ok(())
}

const LOCAL: &[&str] = &[
    "set_slide_transition",
    "set_text_properties",
    "insert_run",
    "insert_paragraph",
    "set_text_property_chunks",
    "set_text_property_chunks_per_edit",
];

fn assert_refused(patch: &Patch, operation: &str) {
    for current in [patch, &patch.inverse()] {
        let error = current.to_bytes().unwrap_err();
        let refusal = error.refusal().unwrap();
        assert_eq!(refusal.operation(), operation);
        assert_eq!(refusal.kind(), RefusalKind::UnsupportedOperation);
        assert!(error.to_string().contains(operation));
    }
}

#[test]
fn unprovable_edits_refuse_transport_but_keep_local_undo_and_save() {
    let source = sample();
    let input = source.to_bytes().unwrap();
    for &operation in LOCAL {
        let mut edit = source.edit().unwrap();
        stage(&mut edit, operation).unwrap();
        let (after, patch) = edit.commit().unwrap().into_parts();
        let saved = after.to_bytes().unwrap();
        assert!(input != saved);
        assert!(Package::from_read_at(Arc::new(OwnedSource::new(saved.clone()))).is_ok());
        assert!(
            source
                .apply(&patch)
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap()
                == saved
        );
        assert!(
            after
                .apply(&patch.inverse())
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap()
                == input
        );
        assert_refused(&patch, operation);
    }
}

#[test]
fn generated_source_edits_replay_both_ways_or_refuse_serialization() {
    let source = sample();
    let input = source.to_bytes().unwrap();
    let mut transported = 0;
    let mut refused = 0;
    for prefix in [None, Some("append"), Some("hide"), Some("insert")] {
        for &operation in LOCAL.iter().chain(["plain"].iter()) {
            let mut edit = source.edit().unwrap();
            if let Some(first) = prefix {
                stage(&mut edit, first).unwrap();
            }
            stage(&mut edit, operation).unwrap();
            let (after, patch) = match edit.commit() {
                Ok(commit) => commit.into_parts(),
                Err(error) if prefix == Some("insert") && operation != "plain" => {
                    let refusal = error.refusal().unwrap();
                    assert_eq!(refusal.kind(), RefusalKind::UnsupportedOperation);
                    assert_eq!(refusal.operation(), operation);
                    refused += 1;
                    continue;
                },
                Err(error) => panic!("{prefix:?} {operation}: {error}"),
            };
            let output = after.to_bytes().unwrap();
            if let Ok(encoded) = patch.to_bytes() {
                let forward = Patch::from_bytes(&encoded).unwrap();
                let inverse = Patch::from_bytes(&patch.inverse().to_bytes().unwrap()).unwrap();
                let replay = sample().apply(&forward).unwrap().into_package();
                assert!(replay.to_bytes().unwrap() == output);
                assert!(
                    after
                        .apply(&inverse)
                        .unwrap()
                        .into_package()
                        .to_bytes()
                        .unwrap()
                        == input
                );
                transported += 1;
            } else {
                assert_ne!(operation, "plain");
                assert_refused(&patch, operation);
                refused += 1;
            }
        }
    }
    assert!(transported >= 4 && refused >= LOCAL.len());
}

#[test]
fn cancelling_a_local_change_does_not_block_a_durable_edit() {
    let source = sample();
    let mut edit = source.edit().unwrap();
    stage(&mut edit, "set_slide_transition").unwrap();
    edit.set_slide_transition(0, None).unwrap();
    stage(&mut edit, "append").unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    let forward = Patch::from_bytes(&patch.to_bytes().unwrap()).unwrap();
    assert!(
        source
            .apply(&forward)
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap()
            == after.to_bytes().unwrap()
    );
}

#[test]
fn removals_name_the_untransportable_body_edit() {
    for (insert, remove) in [
        ("insert_run", "remove_run"),
        ("insert_paragraph", "remove_paragraph"),
    ] {
        let mut create = sample().edit().unwrap();
        stage(&mut create, insert).unwrap();
        let source = create.commit().unwrap().into_package();
        let input = source.to_bytes().unwrap();
        let mut edit = source.edit().unwrap();
        let zero = Position::new(0);
        let one = Position::new(1);
        let body = TextBody::Shape { shape: zero };
        if remove == "remove_run" {
            edit.remove_run(0, body, zero, one).unwrap();
        } else {
            edit.remove_paragraph(0, body, one).unwrap();
        }
        let (after, patch) = edit.commit().unwrap().into_parts();
        assert_refused(&patch, remove);
        assert!(
            after
                .apply(&patch.inverse())
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap()
                == input
        );
    }
}

#[test]
fn a_later_plain_splice_cannot_certify_an_earlier_transition() {
    let source = sample();
    let mut edit = source.edit().unwrap();
    stage(&mut edit, "set_slide_transition").unwrap();
    edit.set_shape_text(0, 0usize, "fresh").unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    assert_refused(&patch, "set_slide_transition");
    assert!(after.to_bytes().unwrap() != source.to_bytes().unwrap());
}

#[test]
fn a_local_marker_never_authorizes_an_invalid_text_change() {
    let source = sample();
    let mut edit = source.edit().unwrap();
    stage(&mut edit, "set_text_properties").unwrap();
    assert!(edit.set_shape_text(0, 1usize, "invalid\0text").is_err());
    let (after, patch) = edit.commit().unwrap().into_parts();
    assert_refused(&patch, "set_text_properties");
    assert!(after.to_bytes().unwrap() != source.to_bytes().unwrap());
}

#[test]
fn a_valid_text_edit_outside_the_patch_grammar_can_be_saved_in_either_order() {
    let source = sample();
    for local_first in [true, false] {
        let mut edit = source.edit().unwrap();
        if local_first {
            stage(&mut edit, "set_text_properties").unwrap();
        }
        edit.set_shape_text(0, 1usize, "A & B").unwrap();
        if !local_first {
            stage(&mut edit, "set_text_properties").unwrap();
        }
        let (after, patch) = edit.commit().unwrap().into_parts();
        assert_refused(
            &patch,
            if local_first {
                "set_text_properties"
            } else {
                "set_shape_text"
            },
        );
        assert!(
            source
                .apply(&patch)
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap()
                == after.to_bytes().unwrap()
        );
        assert!(
            after
                .apply(&patch.inverse())
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap()
                == source.to_bytes().unwrap()
        );
    }
}

fn paragraph_deck() -> Package {
    use litchi_pptx::builder::Builder;
    let mut builder = Builder::new().unwrap();
    for _ in 0..2 {
        let slide = builder.presentation().unwrap().add_slide().unwrap();
        for x in [200, 300, 500] {
            slide.add_text_box("Original", x, 0, 100, 200);
        }
    }
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    rewrite_slides(&bytes, |xml| {
        let body = concat!(
            "<p:txBody><a:bodyPr/><a:lstStyle/>",
            "<a:p><a:r><a:t>Original</a:t></a:r></a:p>",
            "<a:p><a:r><a:t>more</a:t></a:r></a:p></p:txBody>",
        );
        let mut output = String::new();
        for section in xml.split_inclusive("</p:txBody>") {
            if let Some((prefix, _)) = section.split_once("<p:txBody>") {
                output.push_str(prefix);
                output.push_str(body);
            } else {
                output.push_str(section);
            }
        }
        assert_eq!(output.matches(body).count(), 3);
        output
    })
}

fn rewrite_slides(input: &[u8], rewrite: impl Fn(&str) -> String) -> Package {
    rewrite_parts(
        input,
        |name| name.starts_with("ppt/slides/slide") && name.ends_with(".xml"),
        rewrite,
    )
}

fn rewrite_parts(
    input: &[u8],
    select: impl Fn(&str) -> bool,
    rewrite: impl Fn(&str) -> String,
) -> Package {
    use soapberry_zip::office::{
        ArchiveLimits, ArchiveReader, StreamingArchiveLimits, StreamingArchiveWriter,
    };
    let archive = ArchiveReader::new(input, ArchiveLimits::default()).unwrap();
    let mut writer = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
    for name in archive.file_names() {
        let mut bytes = archive.read(name).unwrap();
        if select(name) {
            bytes = rewrite(std::str::from_utf8(&bytes).unwrap()).into_bytes();
        }
        writer.write_stored(name, &bytes).unwrap();
    }
    let bytes = writer.finish().unwrap().into_inner();
    Package::from_read_at(Arc::new(OwnedSource::new(bytes))).unwrap()
}

fn edit_step(edit: &mut Edit, operation: &str) -> litchi_pptx::Result<()> {
    use litchi_pptx::opened::{ShapePropertiesReplacement, ShapeTextReplacement};

    let one = Position::new(1);
    let text = [ShapeTextReplacement::at(1, "fresh")];
    let bounds = [ShapePropertiesReplacement::new(one).with_bounds((5, 10, 500, 600))];
    match operation {
        "bold second" => {
            let bold = TextProperties::default().with_bold(Some(true));
            edit.set_text_properties(
                0,
                &[TextAssignment::new(TextTarget::Shape { shape: one }, bold)],
            )?;
        },
        "first" => {
            edit.set_shape_text(0, 0usize, "fresh")?;
        },
        "second" => {
            edit.set_shape_text(0, 1usize, "fresh")?;
        },
        "first multiline" => {
            edit.set_shape_text(0, 0usize, "Alpha\nBeta")?;
        },
        "multiline" => {
            edit.set_shape_text(0, 1usize, "Alpha\nBeta")?;
        },
        "text batch" => {
            edit.set_shape_texts(0, &text)?;
        },
        "text chunks" => {
            edit.set_shape_text_chunks(0, &[&text])?;
        },
        "bounds" => {
            edit.set_shape_properties(0, &bounds)?;
        },
        "bounds chunks" => {
            edit.set_shape_property_chunks(0, &[&bounds])?;
        },
        "remove first" => {
            edit.remove_shape(0, 0usize)?;
        },
        "remove second" => {
            edit.remove_shape(0, 1usize)?;
        },
        "remove" => {
            edit.remove_shape(0, 2usize)?;
        },
        "other slide" => {
            edit.set_shape_text(1, 0usize, "fresh")?;
        },
        _ => return stage(edit, operation),
    }
    Ok(())
}

fn check_sequence(source: &Package, steps: &[&str]) -> Vec<u8> {
    let input = source.to_bytes().unwrap();
    let mut edit = source.edit().unwrap();
    for &step in steps {
        edit_step(&mut edit, step).unwrap_or_else(|e| panic!("{steps:?} failed at {step}: {e}"));
    }
    let (after, patch) = edit.commit().unwrap().into_parts();
    let output = after.to_bytes().unwrap();
    assert!(
        source
            .apply(&patch)
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap()
            == output
    );
    assert!(
        after
            .apply(&patch.inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap()
            == input
    );
    if let Ok(bytes) = patch.to_bytes() {
        let forward = Patch::from_bytes(&bytes).unwrap();
        let inverse = Patch::from_bytes(&patch.inverse().to_bytes().unwrap()).unwrap();
        let applied = source.apply(&forward).unwrap().into_package();
        assert!(applied.to_bytes().unwrap() == output);
        assert!(
            applied
                .apply(&inverse)
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap()
                == input
        );
    } else {
        let local = steps
            .iter()
            .find(|op| LOCAL.contains(op) || **op == "bold second")
            .unwrap();
        let operation = if *local == "bold second" {
            "set_text_properties"
        } else {
            local
        };
        assert_refused(&patch, operation);
    }
    assert!(source.to_bytes().unwrap() == input);
    output
}

#[test]
fn transition_and_plain_text_compose_in_either_order() {
    let chart = include_bytes!("../../../test-data/ooxml/pptx/line-chart.pptx");
    let chart = Package::from_read_at(Arc::new(OwnedSource::new(chart.to_vec()))).unwrap();
    for source in [chart, paragraph_deck()] {
        let first = check_sequence(&source, &["first", "set_slide_transition"]);
        let second = check_sequence(&source, &["set_slide_transition", "first"]);
        assert!(first == second);
    }
}

#[test]
fn bold_and_text_on_the_same_two_paragraph_shape_compose_in_either_order() {
    let source = paragraph_deck();
    check_sequence(&source, &["bold second", "second"]);
    check_sequence(&source, &["second", "bold second"]);
}

#[test]
fn generated_local_edit_orders_preserve_save_undo_and_transport() {
    let source = paragraph_deck();
    for &local in LOCAL {
        for next in [
            "second",
            "multiline",
            "text batch",
            "text chunks",
            "bounds",
            "bounds chunks",
            "append",
            "remove",
            "hide",
            "other slide",
        ] {
            check_sequence(&source, &[local, next]);
            check_sequence(&source, &[next, local]);
        }
        check_sequence(&source, &[local, "append", "multiline"]);
        check_sequence(&source, &["append", "multiline", local]);
    }
}

#[test]
fn an_earlier_transition_cannot_mask_an_invalid_slide_property_step() {
    let source = rewrite_slides(&paragraph_deck().to_bytes().unwrap(), |xml| {
        xml.replacen(
            "<p:spTree>",
            r#"<p:spTree xmlns:unused="urn:&unresolved;">"#,
            1,
        )
    });
    let mut edit = source.edit().unwrap();
    stage(&mut edit, "set_slide_transition").unwrap();
    assert!(matches!(
        edit.set_slide_hidden(0, true),
        Err(litchi_pptx::Error::Xml(_))
    ));
    let (_, patch) = edit.commit().unwrap().into_parts();
    assert_refused(&patch, "set_slide_transition");
}

#[test]
fn formatting_and_appending_a_multiline_box_work_in_either_order() {
    let bytes = include_bytes!("../../../test-data/ooxml/pptx/shape-glow-effect.pptx");
    let source = Package::from_read_at(Arc::new(OwnedSource::new(bytes.to_vec()))).unwrap();
    for local_first in [false, true] {
        let mut edit = source.edit().unwrap();
        if local_first {
            stage(&mut edit, "set_text_properties").unwrap();
        }
        stage(&mut edit, "append").unwrap();
        edit_step(&mut edit, "multiline").unwrap();
        if !local_first {
            stage(&mut edit, "set_text_properties").unwrap();
        }
        let (after, patch) = edit.commit().unwrap().into_parts();
        assert_refused(&patch, "set_shape_text");
        assert!(
            source
                .apply(&patch)
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap()
                == after.to_bytes().unwrap()
        );
        assert!(
            after
                .apply(&patch.inverse())
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap()
                == bytes
        );
    }
}

#[test]
fn a_rewritten_text_scene_is_local_in_both_orders() {
    for (input, slide) in [
        (
            include_bytes!(
                "../../../test-data/libreoffice-core/sd/qa/unit/data/pptx/slide-section-test.pptx"
            )
            .as_slice(),
            0usize,
        ),
        (
            include_bytes!(
                "../../../test-data/office-interop/libreoffice-resaved/shapes-litchi.pptx"
            )
            .as_slice(),
            1usize,
        ),
    ] {
        let source = Package::from_read_at(Arc::new(OwnedSource::new(input.to_vec()))).unwrap();
        for local_first in [true, false] {
            let mut edit = source.edit().unwrap();
            if local_first {
                stage(&mut edit, "set_slide_transition").unwrap();
            }
            edit.set_shape_text(slide, 0usize, "fresh").unwrap();
            if !local_first {
                stage(&mut edit, "set_slide_transition").unwrap();
            }
            let (after, patch) = edit.commit().unwrap().into_parts();
            assert!(after.to_bytes().unwrap() != input);
            let operation = if slide == 0 && !local_first {
                "set_shape_text"
            } else {
                "set_slide_transition"
            };
            assert_refused(&patch, operation);
            assert!(
                after
                    .apply(&patch.inverse())
                    .unwrap()
                    .into_package()
                    .to_bytes()
                    .unwrap()
                    == input
            );
        }
    }
}

#[path = "source_patch_transport/formatting_removal.rs"]
mod formatting_removal;

#[test]
fn single_and_batch_text_refusals_name_the_called_operation() {
    let source = sample();
    for batch in [false, true] {
        let mut edit = source.edit().unwrap();
        let operation = if batch {
            edit.set_shape_texts(
                0,
                &[litchi_pptx::opened::ShapeTextReplacement::at(1, "A & B")],
            )
            .unwrap();
            "set_shape_texts"
        } else {
            edit.set_shape_text(0, 1usize, "A & B").unwrap();
            "set_shape_text"
        };
        let (_, patch) = edit.commit().unwrap().into_parts();
        assert_refused(&patch, operation);
    }
}

#[test]
fn formatting_empty_paragraphs_preserves_durable_sequences() {
    let decks: &[(&[u8], &[&str])] = &[
        (
            include_bytes!("../../../test-data/ooxml/pptx/shape-glow-effect.pptx"),
            &["ba", "bh", "ab", "hb"],
        ),
        (
            include_bytes!("../../../test-data/ooxml/pptx/curvedConnectors.pptx"),
            &["ba", "bh", "ab", "hb"],
        ),
        (
            include_bytes!("../../../test-data/ooxml/pptx/elbowConnectors.pptx"),
            &["ba", "bh", "ab", "hb"],
        ),
        (
            include_bytes!("../../../test-data/ooxml/pptx/connectorConnection.pptx"),
            &["rb"],
        ),
        (
            include_bytes!(
                "../../../test-data/libreoffice-core/sd/qa/unit/data/pptx/slide-sections.pptx"
            ),
            &["rb"],
        ),
    ];
    for &(bytes, sequences) in decks {
        let open = || Package::from_read_at(Arc::new(OwnedSource::new(bytes.to_vec()))).unwrap();
        let source = open();
        for &sequence in sequences {
            let mut edit = source.edit().unwrap();
            for op in sequence.chars() {
                match op {
                    'a' => stage(&mut edit, "append").unwrap(),
                    'h' => stage(&mut edit, "hide").unwrap(),
                    'r' => {
                        edit.remove_shape(0, 0usize).unwrap();
                    },
                    'b' => {
                        let assignment = TextAssignment::new(
                            TextTarget::Shape {
                                shape: Position::new(0),
                            },
                            TextProperties::default().with_bold(Some(true)),
                        );
                        assert_eq!(
                            edit.set_text_properties(0, &[assignment]).unwrap(),
                            0,
                            "{sequence}"
                        );
                    },
                    _ => unreachable!(),
                }
            }
            let (after, patch) = edit.commit().unwrap().into_parts();
            let forward = Patch::from_bytes(&patch.to_bytes().unwrap()).unwrap();
            let inverse = Patch::from_bytes(&patch.inverse().to_bytes().unwrap()).unwrap();
            assert!(
                open()
                    .apply(&forward)
                    .unwrap()
                    .into_package()
                    .to_bytes()
                    .unwrap()
                    == after.to_bytes().unwrap()
            );
            assert!(
                after
                    .apply(&inverse)
                    .unwrap()
                    .into_package()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
        }
    }
}

#[test]
fn local_transition_and_structural_change_must_be_replayable_before_commit() {
    let bytes = include_bytes!("../../../test-data/ooxml/pptx/smartart-dir.pptx");
    let source = Package::from_read_at(Arc::new(OwnedSource::new(bytes.to_vec()))).unwrap();
    for remove_first in [true, false] {
        let mut edit = source.edit().unwrap();
        if remove_first {
            edit.remove_shape(0, 0usize).unwrap();
        }
        stage(&mut edit, "set_slide_transition").unwrap();
        if !remove_first {
            edit.remove_shape(0, 0usize).unwrap();
        }
        let Err(error) = edit.commit() else {
            panic!("the topology proof excludes the local transition");
        };
        assert_eq!(
            error.refusal().unwrap().kind(),
            RefusalKind::UnsupportedOperation
        );
        assert!(source.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn unused_relationship_bindings_cannot_block_durable_removal() {
    let input = include_bytes!("../../../test-data/ooxml/pptx/shapes.pptx");
    for uri in [
        "urn:&missing;",
        "urn:&#0;",
        "urn:&#42",
        "urn:&#x110000;",
        "urn:&#117;nused",
        "urn:&amp;missing;",
        "urn:unused",
        "",
    ] {
        let source = rewrite_parts(
            input,
            |name| name == "ppt/slides/_rels/slide1.xml.rels",
            |xml| {
                xml.replacen(
                    "<Relationships ",
                    &format!(r#"<Relationships xmlns:unused="{uri}" "#),
                    1,
                )
            },
        );
        check_sequence(&source, &["remove first"]);
        check_sequence(&source, &["first", "remove second"]);
    }
}

#[test]
fn native_text_box_uses_the_first_tree_extension_boundary_and_replays() {
    use litchi_pptx::{Package as Eager, opened};
    let input = include_bytes!("../../../test-data/ooxml/pptx/shapes.pptx");
    for marker in [
        "</p:grpSpPr>",
        "</p:sp>",
        "</p:graphicFrame>",
        "</p:spTree>",
    ] {
        for extension in [
            "<p:extLst/>",
            r#"<p:extLst><p:ext uri="urn:v"><v:a xmlns:v="urn:v"/></p:ext></p:extLst>"#,
            "<p:extLst/><p:extLst/>",
        ] {
            let source = rewrite_parts(
                input,
                |name| name == "ppt/slides/slide1.xml",
                |xml| {
                    let replacement = if marker == "</p:spTree>" {
                        format!("{extension}{marker}")
                    } else {
                        format!("{marker}{extension}")
                    };
                    xml.replacen(marker, &replacement, 1)
                },
            );
            let open = |bytes| Eager::from_reader(std::io::Cursor::new(bytes)).unwrap();
            let original = open(source.to_bytes().unwrap());
            let mut edit = original.opened_presentation().unwrap().edit();
            assert_eq!(
                edit.add_text_box(0usize, "Garden", (1, 2, 90000, 190000))
                    .unwrap(),
                11
            );
            let (out, patch) = edit.commit().unwrap().into_parts();
            let decode = |p: &opened::Patch| {
                opened::Patch::from_bytes(&p.to_bytes().unwrap(), opened::Limits::default())
                    .unwrap()
            };
            let replayed = original
                .apply(&decode(&patch))
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap();
            assert!(replayed == out.to_bytes().unwrap());
            let reverted = open(replayed)
                .apply(&decode(&patch.inverse()))
                .unwrap()
                .into_package();
            // Reopening may change ZIP framing. The inverse must restore
            // every original package member with its exact XML or binary bytes.
            use soapberry_zip::office::{ArchiveLimits, ArchiveReader};
            let before = original.to_bytes().unwrap();
            let restored = reverted.to_bytes().unwrap();
            let left = ArchiveReader::new(&before, ArchiveLimits::default()).unwrap();
            let right = ArchiveReader::new(&restored, ArchiveLimits::default()).unwrap();
            assert_eq!(left.file_names().count(), right.file_names().count());
            for name in left.file_names() {
                assert!(
                    left.read(name).unwrap() == right.read(name).unwrap(),
                    "{name}"
                );
            }
        }
    }
}

#[test]
fn text_before_and_after_extension_lists_remains_durable() {
    use soapberry_zip::office::{ArchiveLimits, ArchiveReader};
    let input = include_bytes!("../../../test-data/ooxml/pptx/shapes.pptx");
    let slide = "ppt/slides/slide1.xml";
    for spelling in ["ma&#105;n", "ma&#x69;n"] {
        let payload = format!(
            r#"<a:extLst><a:ext uri="urn:vendor"><v:vendor xmlns:v="urn:vendor" xmlns:s="http://schemas.openxmlformats.org/drawingml/2006/{spelling}"><s:t>RETAIN</s:t></v:vendor></a:ext></a:extLst>"#
        );
        for place in ["bodyPr", "pPr", "rPr", "endParaRPr"] {
            let source = rewrite_parts(
                input,
                |name| name == slide,
                |xml| match place {
                    "bodyPr" => xml.replacen("</a:bodyPr>", &format!("{payload}</a:bodyPr>"), 1),
                    "pPr" => xml.replacen("<a:p>", &format!("<a:p><a:pPr>{payload}</a:pPr>"), 1),
                    _ => {
                        let pos = xml.find(&format!("<a:{place} ")).unwrap();
                        let end = pos + xml[pos..].find("/>").unwrap();
                        format!("{}>{payload}</a:{place}>{}", &xml[..end], &xml[end + 2..])
                    },
                },
            );
            for steps in [
                &["first"][..],
                &["first", "first"],
                &["append", "first"],
                &["first", "append"],
                &["first", "remove second"],
                &["first", "hide"],
            ] {
                let out = check_sequence(&source, steps);
                let file = ArchiveReader::new(&out, ArchiveLimits::default()).unwrap();
                let xml = String::from_utf8(file.read(slide).unwrap()).unwrap();
                assert!(
                    xml.contains("<a:t>fresh</a:t>") && xml.contains(&payload),
                    "{place}: {steps:?}"
                );
            }
        }
    }
}

#[test]
fn multiline_shape_text_with_an_extension_paragraph_replays() {
    use soapberry_zip::office::{ArchiveLimits, ArchiveReader};
    let input = include_bytes!("../../../test-data/ooxml/pptx/shapes.pptx");
    let slide = "ppt/slides/slide1.xml";
    let payload = r#"<p:extLst><p:ext uri="urn:x"><v:vendor xmlns:v="urn:vendor"><p:txBody><a:bodyPr/><a:p><a:r><a:t>RETAIN</a:t></a:r></a:p></p:txBody></v:vendor></p:ext></p:extLst>"#;
    let source = rewrite_parts(
        input,
        |name| name == slide,
        |xml| xml.replacen("</p:txBody>", &format!("</p:txBody>{payload}"), 1),
    );
    let out = check_sequence(&source, &["first multiline"]);
    let file = ArchiveReader::new(&out, ArchiveLimits::default()).unwrap();
    let xml = String::from_utf8(file.read(slide).unwrap()).unwrap();
    assert!(xml.contains("<a:t>Alpha</a:t>") && xml.contains("<a:t>Beta</a:t>"));
}

#[test]
fn native_edit_uses_the_lexical_text_bodies_in_alternate_content() {
    use litchi_pptx::{Package as Eager, opened};
    let input = include_bytes!("../../../test-data/ooxml/pptx/shapes.pptx");
    let source = rewrite_parts(
        input,
        |name| name == "ppt/slides/slide1.xml",
        |xml| {
            let start = xml.find("<p:txBody>").unwrap();
            let end = xml.find("</p:txBody>").unwrap() + "</p:txBody>".len();
            let body = |prefix: &str, uri: &str, text: &str| {
                xml[start..end]
                    .replace("p:txBody", &format!("{prefix}:txBody"))
                    .replace(
                        &format!("<{prefix}:txBody>"),
                        &format!(r#"<{prefix}:txBody xmlns:{prefix}="{uri}">"#),
                    )
                    .replace("Learning PPTX", text)
            };
            let choice = body(
                "h",
                "http://s&#x63;hemas.openxmlformats.org/presentationml/2006/main",
                "Choice",
            );
            let fallback = body(
                "b",
                "http://schemas.openxmlformats.org/presentationml/2006/main",
                "Fallback",
            );
            format!(
                r#"{}<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:drv="urn:unimplemented"><mc:Choice Requires="drv">{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>{}"#,
                &xml[..start],
                &xml[start..]
            )
        },
    );
    let original = Eager::from_reader(std::io::Cursor::new(source.to_bytes().unwrap())).unwrap();
    let mut edit = original.opened_presentation().unwrap().edit();
    edit.set_shape_text(0usize, 0usize, "fresh").unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    let decode = |p: &opened::Patch| {
        opened::Patch::from_bytes(&p.to_bytes().unwrap(), opened::Limits::default()).unwrap()
    };
    let replay = original.apply(&decode(&patch)).unwrap().into_package();
    assert!(replay.to_bytes().unwrap() == after.to_bytes().unwrap());
    let inverse = replay
        .apply(&decode(&patch.inverse()))
        .unwrap()
        .into_package();
    assert!(inverse.to_bytes().unwrap() == original.to_bytes().unwrap());
}

#[test]
fn unused_manifest_namespace_does_not_block_a_durable_slide_insertion() {
    let input = include_bytes!("../../../test-data/ooxml/pptx/shapes.pptx");
    let source = rewrite_parts(
        input,
        |part| part == "[Content_Types].xml",
        |xml| xml.replacen("<Types ", r#"<Types xmlns:unused="urn:&missing;" "#, 1),
    );
    check_sequence(&source, &["insert"]);
}

#[test]
fn a_break_inside_run_properties_keeps_the_original_text_patch_transport() {
    use litchi_pptx::{Package as Eager, opened};
    let input = include_bytes!("../../../test-data/ooxml/pptx/shapes.pptx");
    let source = rewrite_parts(
        input,
        |name| name == "ppt/slides/slide1.xml",
        |xml| {
            xml.replacen(
                "</a:r>",
                concat!(
                    r#"</a:r><a:r><a:rPr><a:extLst><a:ext uri="urn:demo">"#,
                    r#"<v:item xmlns:v="urn:vendor"><a:br/></v:item>"#,
                    "</a:ext></a:extLst></a:rPr><a:t>Second</a:t></a:r>"
                ),
                1,
            )
        },
    );
    let original = Eager::from_reader(std::io::Cursor::new(source.to_bytes().unwrap())).unwrap();
    let mut edit = original.opened_presentation().unwrap().edit();
    edit.set_shape_text(0usize, 0usize, "First").unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    let decode = |p: &opened::Patch| {
        opened::Patch::from_bytes(&p.to_bytes().unwrap(), opened::Limits::default()).unwrap()
    };
    let applied = original.apply(&decode(&patch)).unwrap().into_package();
    assert!(applied.to_bytes().unwrap() == after.to_bytes().unwrap());
    assert!(
        applied
            .apply(&decode(&patch.inverse()))
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap()
            == original.to_bytes().unwrap()
    );
}
