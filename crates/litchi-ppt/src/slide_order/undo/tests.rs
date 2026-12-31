//! Stored undo of several operations in one edit: every ordered pair and a
//! fixed random sample of triples must give back the original records.

use litchi_core::patch::{BlobLimits, Patch as Durable, PatchLimits, Reversible};

use super::{differences, other_streams, records_of};
use crate::Package;
use crate::package::edit::{Edit, Position, Result, SlideAdvance, SlideTransitionVisual, Target};
use crate::slide_order::Snapshot;

type Operation = (&'static str, fn(&mut Edit, &Deck) -> Result<()>);

struct Deck {
    file: &'static str,
    text: Target,
    /// A frame that can be removed: its slide and drawing identifier.
    frame: Option<(Position, u32)>,
    picture: Option<Target>,
}

const fn at(position: usize) -> Position {
    Position::new(position)
}

const fn target(slide: usize, shape: usize) -> Target {
    Target::new(at(slide), at(shape))
}

const DECKS: &[Deck] = &[
    Deck {
        file: "poi/test-data/slideshow/ole2-embedding-2003.ppt",
        text: target(0, 0),
        frame: Some((at(0), 2052)),
        picture: Some(target(0, 1)),
    },
    Deck {
        file: "ole/ppt/text_shapes.ppt",
        text: target(0, 2),
        frame: Some((at(0), 4102)),
        picture: None,
    },
    Deck {
        file: "poi/test-data/slideshow/WithLinks.ppt",
        text: target(0, 1),
        frame: None,
        picture: None,
    },
    Deck {
        file: "poi/test-data/slideshow/basic_test_ppt_file.ppt",
        text: target(0, 1),
        frame: None,
        picture: None,
    },
    Deck {
        file: "microsoft-office/powerpoint/powerpoint-media-objects.ppt",
        text: target(0, 0),
        frame: Some((at(3), 5122)),
        picture: Some(target(2, 1)),
    },
    Deck {
        file: "poi/test-data/slideshow/45543.ppt",
        text: target(0, 0),
        frame: Some((at(0), 1029)),
        picture: Some(target(0, 3)),
    },
    // The storage of its chart has the highest persist identifier.
    Deck {
        file: "ole/ppt/graph-freeform.ppt",
        text: target(0, 0),
        frame: None,
        picture: None,
    },
];

const OPERATIONS: &[Operation] = &[
    ("remove drawing", |e, d| {
        d.frame
            .map_or(Ok(()), |(slide, id)| e.remove_drawing(slide, id))
    }),
    ("hide", |e, _| e.set_slide_hidden(at(0), true)),
    ("show", |e, _| e.set_slide_hidden(at(0), false)),
    ("advance", |e, _| {
        e.set_slide_advance(at(0), SlideAdvance::automatic(1500).unwrap())
    }),
    ("transition", |e, _| {
        use crate::{TransitionDirection as D, TransitionSpeed as S, TransitionType as T};
        let cover = SlideTransitionVisual::new(T::Cover, D::FromLeft, S::Fast).unwrap();
        e.set_slide_transition_visual(at(0), cover)
    }),
    ("insert slide", |e, _| e.insert_slide(at(0))),
    ("append slide", |e, _| e.insert_slide(at(1))),
    ("remove slide", |e, _| e.remove_slide(at(0))),
    ("move slide", |e, _| e.move_slide(at(1), at(0))),
    ("duplicate slide", |e, _| e.duplicate_slide(at(0), at(1))),
    ("replace run", |e, d| {
        e.replace_run(d.text, 0..1, "Ω", &Default::default())
    }),
    ("insert run", |e, d| {
        e.replace_run(d.text, 0..0, "🦁", &Default::default())
    }),
    ("paragraph text", |e, d| {
        e.set_shape_text(d.text, "Another text")
    }),
    ("format", |e, d| {
        let bold = crate::text_edit::RunFormat {
            bold: Some(true),
            ..Default::default()
        };
        e.set_run_format(d.text, 0, 1, &bold)
    }),
    ("link", |e, d| {
        let click = crate::hyperlink::Click {
            target: crate::hyperlink::Target::Url("https://example.org/a".to_owned()),
            tooltip: None,
        };
        e.set_shape_hyperlink(d.text, Some(&click))
    }),
    ("picture", |e, d| {
        let image = include_bytes!("../../../../../test-data/equations/x-squared.png");
        d.picture
            .map_or(Ok(()), |frame| e.set_picture_sources(&[(frame, image)]))
    }),
    ("shape", |e, _| {
        let anchor = crate::Anchor::small(100, 100, 300, 300).unwrap();
        let kind = crate::writer::ShapeKind::Rectangle;
        e.append_shape(at(0), kind, anchor, "New".to_owned())
            .map(drop)
    }),
    ("fonts", |e, _| e.add_fonts(&["Futura"]).map(drop)),
    ("notes", |e, _| e.set_notes_text(at(0), "Other notes")),
    ("notes page", |e, _| e.add_notes_page(at(0), "New notes")),
];

fn limits() -> PatchLimits {
    PatchLimits::new(
        BlobLimits::new(300, 1 << 24, 1 << 27),
        1 << 27,
        64,
        16,
        4096,
        1 << 27,
    )
}

fn read(deck: &Deck) -> Vec<u8> {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    std::fs::read(root.join(deck.file)).unwrap()
}

/// What of the original records an undone presentation lacks.
fn changed(original: &[u8], undone: &[u8]) -> Option<String> {
    let original = Snapshot::from_bytes(original.to_vec()).unwrap();
    let undone = Snapshot::from_bytes(undone.to_vec()).unwrap();
    let (old, new) = (records_of(&original).unwrap(), records_of(&undone).unwrap());
    let owners: Vec<_> = differences(&old, &new).iter().map(|d| d.0).collect();
    if !owners.is_empty() {
        return Some(format!("{owners:?}"));
    }
    (other_streams(&original).unwrap() != other_streams(&undone).unwrap())
        .then(|| "streams".to_owned())
}

/// Whether the edit takes these operations; the undo faults go to `faults`.
fn check(
    deck: &Deck,
    source: &Package,
    data: &[u8],
    ops: &[Operation],
    faults: &mut Vec<String>,
) -> bool {
    let mut edit = source.edit().unwrap();
    for (_, operation) in ops {
        if operation(&mut edit, deck).is_err() {
            return false;
        }
    }
    let names: Vec<_> = ops.iter().map(|op| op.0).collect();
    let mut fault = |what: &str, why: String| {
        faults.push(format!("{} {names:?} {what}: {why}", deck.file));
    };
    let commit = match edit.commit() {
        Ok(commit) => commit,
        Err(_) => return false,
    };
    let saved = commit.package().to_bytes().unwrap();
    let done = Package::from_bytes(&saved).unwrap();
    let exact = done.apply(&commit.patch().inverse()).unwrap();
    assert_eq!(exact.package().to_bytes().unwrap(), data);
    let stored = match commit.patch().to_durable(limits()) {
        Ok(stored) => stored,
        // Notes pages name their refusal and keep the in-memory undo.
        Err(error) => {
            assert!(names.contains(&"notes page"), "{names:?}: {error}");
            return true;
        },
    };
    let wire = stored.to_deterministic_json().unwrap();
    let stored = Durable::<Reversible>::from_deterministic_json(&wire, limits()).unwrap();
    match source.apply_durable(&stored) {
        Ok(redone) if redone.package().to_bytes().unwrap() == saved => {},
        Ok(_) => fault("replay", "other bytes".to_owned()),
        Err(error) => fault("replay", format!("{:?}", std::error::Error::source(&error))),
    }
    for (order, undo) in [
        ("stored, inverted", stored.inverse()),
        (
            "inverted, stored",
            commit.patch().inverse().to_durable(limits()).unwrap(),
        ),
    ] {
        match done.apply_durable(&undo) {
            Ok(undone) => {
                if let Some(owners) = changed(data, &undone.package().to_bytes().unwrap()) {
                    fault(order, owners);
                }
            },
            Err(error) => fault(order, format!("{:?}", std::error::Error::source(&error))),
        }
    }
    true
}

fn check_deck(deck: &Deck) {
    let data = read(deck);
    let source = Package::from_bytes(&data).unwrap();
    let mut faults = Vec::new();
    let mut taken = 0;
    for &first in OPERATIONS {
        check(deck, &source, &data, &[first], &mut faults);
        for &second in OPERATIONS {
            taken += usize::from(check(deck, &source, &data, &[first, second], &mut faults));
        }
    }
    let mut state = 0x9e37_79b9_u32;
    let mut pick = || {
        state = state.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
        OPERATIONS[(state >> 16) as usize % OPERATIONS.len()]
    };
    for _ in 0..60 {
        taken += usize::from(check(
            deck,
            &source,
            &data,
            &[pick(), pick(), pick()],
            &mut faults,
        ));
    }
    assert!(
        faults.is_empty(),
        "{} faults\n{}",
        faults.len(),
        faults.join("\n")
    );
    assert!(taken > 60, "only {taken} combinations of {}", deck.file);
}

#[test]
fn copies_with_notes_and_embedded_objects_replay_with_the_same_ids() {
    let duplicate: Operation = ("duplicate slide", |e, _| e.duplicate_slide(at(0), at(1)));
    for deck in [&DECKS[0], &DECKS[3], &DECKS[6]] {
        let data = read(deck);
        let source = Package::from_bytes(&data).unwrap();
        let mut faults = Vec::new();
        assert!(
            check(deck, &source, &data, &[duplicate, duplicate], &mut faults),
            "{}",
            deck.file
        );
        assert!(faults.is_empty(), "{faults:?}");
    }
}

#[test]
fn objects_and_pictures() {
    check_deck(&DECKS[0]);
}

#[test]
fn plain_shapes() {
    check_deck(&DECKS[1]);
}

#[test]
fn linked_outline_text() {
    check_deck(&DECKS[2]);
}

#[test]
fn notes_pages() {
    check_deck(&DECKS[3]);
}

#[test]
fn media() {
    check_deck(&DECKS[4]);
}

#[test]
fn many_slides() {
    check_deck(&DECKS[5]);
}

#[test]
fn chart_storage() {
    check_deck(&DECKS[6]);
}

/// A replay publishes the same file, so later stored patches and the undo
/// fit it, although the released storage had the highest identifier.
#[test]
fn a_slide_inserted_beside_a_released_storage_keeps_its_identifier() {
    let source = Package::from_bytes(&read(&DECKS[6])).unwrap();
    let edits: [fn(&mut Edit) -> Result<()>; 2] = [
        |e| {
            e.remove_slide(at(0))?;
            e.insert_slide(at(0))
        },
        |e| {
            e.insert_slide(at(0))?;
            e.remove_slide(at(1))
        },
    ];
    for operations in edits {
        let mut edit = source.edit().unwrap();
        operations(&mut edit).unwrap();
        let first = edit.commit().unwrap();
        let stored = first.patch().to_durable(limits()).unwrap();
        let replayed = source.apply_durable(&stored).unwrap();
        let bytes = replayed.package().to_bytes().unwrap();
        assert_eq!(bytes, first.package().to_bytes().unwrap());
        let undone = replayed.package().apply_durable(&stored.inverse()).unwrap();
        let undone = undone.package().to_bytes().unwrap();
        assert_eq!(changed(&source.to_bytes().unwrap(), &undone), None);
        let mut edit = first.package().edit().unwrap();
        edit.insert_slide(at(1)).unwrap();
        let second = edit.commit().unwrap();
        let next = second.patch().to_durable(limits()).unwrap();
        assert_eq!(
            replayed
                .package()
                .apply_durable(&next)
                .unwrap()
                .package()
                .to_bytes()
                .unwrap(),
            second.package().to_bytes().unwrap()
        );
    }
}

#[test]
fn an_empty_list_of_record_states_is_refused() {
    let source = Package::from_bytes(&read(&DECKS[1])).unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_slide_hidden(at(0), true).unwrap();
    let commit = edit.commit().unwrap();
    let undo = commit.patch().to_durable(limits()).unwrap().inverse();
    let mut first = undo.operations()[0].clone();
    first
        .preconditions
        .insert(super::KEY.to_owned(), serde_json::json!([]));
    let altered = Durable::<Reversible>::new(
        limits(),
        "litchi-ppt",
        [super::ReversibleOperation::new(first.clone(), first)],
        super::BlobBundle::new(limits().blobs()),
        super::BlobBundle::new(limits().blobs()),
    )
    .unwrap();
    assert!(commit.package().apply_durable(&altered).is_err());
}

/// Moves and value edits need no payloads, so they fit where the record
/// states do not. An undo that needs them is refused when it is stored.
#[test]
fn without_room_only_a_working_undo_is_stored() {
    let no_blobs = PatchLimits::new(BlobLimits::new(0, 0, 0), 1 << 16, 64, 16, 4096, 1 << 15);
    let one_slide = |bytes| {
        PatchLimits::new(
            BlobLimits::new(1, bytes, bytes),
            1 << 24,
            64,
            16,
            4096,
            1 << 24,
        )
    };
    let stored = |deck: &Deck, limits, edits: fn(&mut Edit, &Deck) -> Result<()>| {
        let source = Package::from_bytes(&read(deck)).unwrap();
        let mut edit = source.edit().unwrap();
        edits(&mut edit, deck).unwrap();
        let commit = edit.commit().unwrap();
        let stored = commit.patch().to_durable(limits);
        if let Ok(stored) = &stored {
            commit.package().apply_durable(&stored.inverse()).unwrap();
        }
        stored.is_ok()
    };
    assert!(stored(&DECKS[4], no_blobs, |e, _| {
        e.set_slide_hidden(at(0), true)?;
        e.move_slide(at(0), at(1))?;
        e.move_slide(at(2), at(0))
    }));
    assert!(stored(&DECKS[4], one_slide(1 << 14), |e, _| e.remove_slide(at(0))));
    assert!(!stored(&DECKS[4], one_slide(1 << 14), |e, _| {
        e.move_slide(at(0), at(1))?;
        e.remove_slide(at(0))
    }));
}

/// The record states serve the presentation the edit left. A later edit of
/// the same slide keeps its own change, and the operation undoes its value.
#[test]
fn an_undo_after_a_later_edit_replays_the_operation() {
    let source = Package::from_bytes(&read(&DECKS[1])).unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_slide_hidden(at(0), true).unwrap();
    let hidden = edit.commit().unwrap();
    let mut edit = hidden.package().edit().unwrap();
    edit.set_shape_text(DECKS[1].text, "Later").unwrap();
    let later = edit.commit().unwrap();
    let undo = hidden.patch().to_durable(limits()).unwrap().inverse();
    let undone = later.package().apply_durable(&undo).unwrap();
    let view = Snapshot::from_bytes(undone.package().to_bytes().unwrap()).unwrap();
    assert!(!view.slide_hidden(at(0)).unwrap());
    let slides = undone.package().presentation().unwrap();
    let slide = slides.slide_at(0).unwrap().unwrap();
    assert_eq!(slide.shapes().unwrap()[2].text().unwrap(), "Later");
}
