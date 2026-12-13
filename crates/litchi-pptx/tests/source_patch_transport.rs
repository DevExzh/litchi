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
            let (after, patch) = edit.commit().unwrap().into_parts();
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
fn an_unproven_local_change_keeps_existing_rewrite_guards() {
    let source = sample();
    let mut edit = source.edit().unwrap();
    stage(&mut edit, "set_text_properties").unwrap();
    assert!(edit.set_shape_text(0, 1usize, "A & B").is_err());
    let (after, patch) = edit.commit().unwrap().into_parts();
    assert_refused(&patch, "set_text_properties");
    assert!(after.to_bytes().unwrap() != source.to_bytes().unwrap());
}
