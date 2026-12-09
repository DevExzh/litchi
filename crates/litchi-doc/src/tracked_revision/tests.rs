//! Focused regression tests for the tracked-revision semantic layer.

use super::transaction::{Error, Snapshot};
use super::{Limits, RevisionEditor, RevisionKind, RevisionMetadata};
use crate::builder::Builder;
use crate::package::Error as PackageError;
use crate::parts::fib::FileInformationBlock;
use crate::parts::protection::{ProtectionAuthorization, ProtectionPolicy};
use crate::writer::{CharacterFormatting, ParagraphFormatting, TextRevision};
use litchi_ole_common::object::{
    Edit as ObjectEditor, OpenOptions, Package as ObjectPackage, Targets,
};
use std::io::Cursor;

fn open_object(bytes: Vec<u8>, targets: Targets, limits: Limits) -> ObjectEditor {
    ObjectPackage::open_with_options(bytes, OpenOptions::new().targets(targets).limits(limits))
        .unwrap()
        .edit()
        .unwrap()
}

fn base_doc() -> Vec<u8> {
    let mut writer = Builder::new();
    writer
        .add_paragraph_runs(
            vec![
                ("kept ".to_string(), CharacterFormatting::default()),
                (
                    "old".to_string(),
                    CharacterFormatting {
                        deletion_revision: Some(
                            TextRevision::new("Existing").with_revision_save_id(7),
                        ),
                        ..Default::default()
                    },
                ),
                (" tail".to_string(), CharacterFormatting::default()),
            ],
            ParagraphFormatting::default(),
        )
        .unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    normalize_word2002_dop(output.into_inner())
}

fn normalize_word2002_dop(bytes: Vec<u8>) -> Vec<u8> {
    let mut package = open_object(bytes, Targets::default(), Limits::default());
    let word_path = ["WordDocument".to_string()];
    let word = package.stream(&word_path).unwrap();
    let fib = FileInformationBlock::parse(word).unwrap();
    let table_name = if fib.which_table_stream() {
        "1Table"
    } else {
        "0Table"
    };
    let table_path = [table_name.to_string()];
    let mut word = word.to_vec();
    let mut table = package.stream(&table_path).unwrap().to_vec();
    let (offset, length) = fib.get_table_pointer(31).unwrap();
    let offset = usize::try_from(offset).unwrap();
    let length = usize::try_from(length).unwrap();
    let dop = crate::parts::document_properties::DocumentProperties::writer_bytes(
        false, false, false, true,
    );
    if length < dop.len() {
        let insertion = offset + length;
        let extra = dop.len() - length;
        table.splice(insertion..insertion, std::iter::repeat_n(0, extra));
        let count = fib.table_pointer_count().unwrap();
        for index in 0..count {
            let pointer = 154 + index * 8;
            let current = usize::try_from(u32::from_le_bytes(
                word[pointer..pointer + 4].try_into().unwrap(),
            ))
            .unwrap();
            if current >= insertion {
                let shifted = u32::try_from(current + extra).unwrap();
                word[pointer..pointer + 4].copy_from_slice(&shifted.to_le_bytes());
            }
        }
    }
    table[offset..offset + dop.len()].copy_from_slice(&dop);
    let pointer = 154 + 31 * 8;
    word[pointer + 4..pointer + 8].copy_from_slice(&(dop.len() as u32).to_le_bytes());
    package.put_stream(&word_path, word).unwrap();
    package.put_stream(&table_path, table).unwrap();
    crate::package::object_edit_bytes(&package).unwrap()
}

#[test]
fn metadata_builder_is_composable() {
    let metadata = RevisionMetadata::new("Alice")
        .with_reason(0x2b)
        .with_revision_save_id(42);

    assert_eq!(metadata.author, "Alice");
    assert_eq!(metadata.reason, Some(0x2b));
    assert_eq!(metadata.revision_save_id, Some(42));
    assert_eq!(metadata.timestamp, None);
}

#[test]
fn revision_kinds_are_copyable_and_distinct() {
    let insertion = RevisionKind::Insertion;
    let deletion = insertion;

    assert_eq!(insertion, deletion);
    assert_ne!(insertion, RevisionKind::Deletion);
}

#[test]
fn transaction_supports_revision_metadata_crud_and_replacement() {
    let source = Snapshot::parse(&base_doc()).unwrap();
    let original = source.revisions().unwrap();
    let index = original
        .iter()
        .position(|revision| revision.author == "Existing")
        .unwrap();

    let mut transaction = source.edit().unwrap();
    let replacement = transaction
        .replace(
            index,
            RevisionMetadata::new("Replacement")
                .with_reason(0x2b)
                .with_revision_save_id(17),
        )
        .unwrap();
    assert_eq!(replacement.author, "Replacement");
    assert_eq!(replacement.reason, Some(0x2b));
    assert_eq!(replacement.revision_save_id, Some(17));

    let added = transaction
        .add(
            0,
            4,
            RevisionKind::Insertion,
            RevisionMetadata::new("Added"),
        )
        .unwrap();
    assert_eq!((added.start_cp, added.end_cp), (0, 4));
    let added_index = transaction
        .revisions()
        .unwrap()
        .iter()
        .position(|revision| revision.author == "Added")
        .unwrap();
    assert_eq!(transaction.remove(added_index).unwrap().author, "Added");

    let committed = transaction.commit().unwrap();
    assert!(committed.changed());
    let revisions = committed.snapshot().revisions().unwrap();
    assert!(revisions.iter().any(|revision| {
        revision.author == "Replacement"
            && revision.reason == Some(0x2b)
            && revision.revision_save_id == Some(17)
    }));
    assert!(!revisions.iter().any(|revision| revision.author == "Added"));
}

#[test]
fn failed_metadata_replacement_is_atomic_and_equal_replacement_is_a_noop() {
    let source = Snapshot::parse(&base_doc()).unwrap();
    let index = source
        .revisions()
        .unwrap()
        .iter()
        .position(|revision| revision.author == "Existing")
        .unwrap();
    let mut transaction = source.edit().unwrap();
    let before = transaction.revisions().unwrap();
    assert!(
        transaction
            .replace(index, RevisionMetadata::new("Invalid").with_reason(0x2c))
            .is_err()
    );
    assert_eq!(transaction.revisions().unwrap(), before);

    let current = before[index].clone();
    let mut metadata = RevisionMetadata::new(current.author.clone());
    if let Some(timestamp) = current.timestamp {
        metadata = metadata.with_timestamp(timestamp);
    }
    if let Some(reason) = current.reason {
        metadata = metadata.with_reason(reason);
    }
    if let Some(revision_save_id) = current.revision_save_id {
        metadata = metadata.with_revision_save_id(revision_save_id);
    }
    transaction.replace(index, metadata).unwrap();
    let committed = transaction.commit().unwrap();
    assert!(!committed.changed());
    assert!(committed.patch().is_noop());
    assert_eq!(committed.snapshot().bytes(), source.bytes());
}

#[test]
fn no_op_inverse_and_stale_source_checks_preserve_exact_bytes() {
    let source_bytes = base_doc();
    let source = Snapshot::parse(&source_bytes).unwrap();
    let mut transaction = source.edit().unwrap();
    let index = transaction
        .revisions()
        .unwrap()
        .iter()
        .position(|revision| revision.author == "Existing")
        .unwrap();
    transaction
        .replace(index, RevisionMetadata::new("Changed"))
        .unwrap();
    let committed = transaction.commit().unwrap();
    let applied = committed.patch().apply(&source).unwrap();
    assert_eq!(applied, *committed.snapshot());

    let reverted = committed.patch().inverse().apply(&applied).unwrap();
    assert_eq!(reverted.bytes(), source_bytes.as_slice());

    let mut other_editor = RevisionEditor::open(source_bytes, Limits::default()).unwrap();
    other_editor
        .add_text(
            0,
            "other",
            RevisionKind::Insertion,
            RevisionMetadata::new("Other"),
        )
        .unwrap();
    let other = Snapshot::parse(&other_editor.finish().unwrap()).unwrap();
    assert!(matches!(
        committed.patch().apply(&other),
        Err(Error::Conflict)
    ));
}

#[test]
fn replacement_retains_unmodeled_sprm_bytes() {
    let unknown = [0x01, 0x20, 0xa5];
    let mut group = unknown.to_vec();
    group.extend_from_slice(
        &super::codec::encode_revision(RevisionKind::Insertion, 1, &RevisionMetadata::new("Alice"))
            .unwrap(),
    );
    let replacement = super::codec::replace_revision_sprms(
        &group,
        RevisionKind::Insertion,
        Some((2, &RevisionMetadata::new("Bob"))),
    )
    .unwrap();
    assert_eq!(&replacement[..unknown.len()], &unknown);
}

#[test]
fn protected_revision_edit_requires_audited_policy_but_noop_is_readable() {
    let source_bytes = protected_doc();
    let snapshot = Snapshot::open(source_bytes.clone(), Limits::default()).unwrap();
    assert_eq!(snapshot.finish(), source_bytes);
    let mut transaction = snapshot.edit().unwrap();
    let error = transaction
        .add_text(
            0,
            "blocked",
            RevisionKind::Insertion,
            RevisionMetadata::new("Alice"),
        )
        .unwrap_err();
    assert!(matches!(
        error,
        Error::Invalid(PackageError::ProtectionDenied(_))
    ));

    let editor = RevisionEditor::open(source_bytes.clone(), Limits::default()).unwrap();
    assert_eq!(editor.finish().unwrap(), source_bytes);

    let mut editor = RevisionEditor::open(source_bytes.clone(), Limits::default()).unwrap();
    let error = editor
        .add_text(
            0,
            "blocked",
            RevisionKind::Insertion,
            RevisionMetadata::new("Alice"),
        )
        .unwrap_err();
    assert!(matches!(error, PackageError::ProtectionDenied(_)));

    let authorization =
        ProtectionAuthorization::audited("alice", "approved revision repair").unwrap();
    let policy = ProtectionPolicy::allow_protected(authorization);
    let mut editor =
        RevisionEditor::open_with_policy(source_bytes, Limits::default(), policy).unwrap();
    editor
        .add_text(
            0,
            "allowed",
            RevisionKind::Insertion,
            RevisionMetadata::new("Alice"),
        )
        .unwrap();
    assert_ne!(editor.finish().unwrap(), protected_doc());

    let authorization =
        ProtectionAuthorization::audited("alice", "approved snapshot revision repair").unwrap();
    let policy = ProtectionPolicy::allow_protected(authorization);
    let snapshot = Snapshot::open_with_policy(protected_doc(), Limits::default(), policy).unwrap();
    let mut transaction = snapshot.edit().unwrap();
    transaction
        .add_text(
            0,
            "allowed",
            RevisionKind::Insertion,
            RevisionMetadata::new("Alice"),
        )
        .unwrap();
    let committed = transaction.commit().unwrap();
    assert_ne!(committed.snapshot().bytes(), protected_doc().as_slice());
}

#[test]
fn protected_patch_cannot_cross_into_an_enforcing_destination() {
    let authorization =
        ProtectionAuthorization::audited("alice", "approved revision patch").unwrap();
    let allowed = Snapshot::open_with_policy(
        protected_doc(),
        Limits::default(),
        ProtectionPolicy::allow_protected(authorization),
    )
    .unwrap();
    let enforcing = Snapshot::open(allowed.bytes().to_vec(), Limits::default()).unwrap();

    let mut transaction = allowed.edit().unwrap();
    transaction
        .add_text(
            0,
            "allowed",
            RevisionKind::Insertion,
            RevisionMetadata::new("Alice"),
        )
        .unwrap();
    let commit = transaction.commit().unwrap();
    assert!(matches!(
        commit.patch().apply(&enforcing),
        Err(Error::Invalid(PackageError::ProtectionDenied(_)))
    ));

    let changed_enforcing =
        Snapshot::open(commit.snapshot().bytes().to_vec(), Limits::default()).unwrap();
    assert!(matches!(
        commit.patch().inverse().apply(&changed_enforcing),
        Err(Error::Invalid(PackageError::ProtectionDenied(_)))
    ));
}

fn protected_doc() -> Vec<u8> {
    let mut package = open_object(base_doc(), Targets::default(), Limits::default());
    let word_path = ["WordDocument".to_string()];
    let table_name = {
        let word = package.stream(&word_path).unwrap();
        let fib = FileInformationBlock::parse(word).unwrap();
        if fib.which_table_stream() {
            "1Table"
        } else {
            "0Table"
        }
        .to_owned()
    };
    let table_path = [table_name];
    let mut word = package.stream(&word_path).unwrap().to_vec();
    let mut table = package.stream(&table_path).unwrap().to_vec();
    let offset = u32::try_from(table.len()).unwrap();
    let mut dop = crate::parts::document_properties::DocumentProperties::writer_bytes(
        false, false, false, true,
    );
    dop[6] = 0x10;
    table.extend_from_slice(&dop);
    let pointer = 154 + 31 * 8;
    word[pointer..pointer + 4].copy_from_slice(&offset.to_le_bytes());
    word[pointer + 4..pointer + 8].copy_from_slice(&(dop.len() as u32).to_le_bytes());
    package.put_stream(&word_path, word).unwrap();
    package.put_stream(&table_path, table).unwrap();
    crate::package::object_edit_bytes(&package).unwrap()
}

/// Replaces a checked-in fixture's `Selsf` with a selection of the first
/// main-story character `unit`, flagged `flags`, and returns the new bytes and
/// that character's CP; `None` when the fixture has no such character or no
/// `Selsf`.
fn fixture_with_object_selection(name: &str, unit: u16, flags: u16) -> Option<(Vec<u8>, u32)> {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/ole/doc")
        .join(name);
    let bytes = std::fs::read(path).unwrap();
    let editor = RevisionEditor::open(bytes.clone(), Limits::default()).unwrap();
    let text = editor.main_story_text().unwrap();
    let cp = u32::try_from(text.encode_utf16().position(|value| value == unit)?).unwrap();
    let mut package = open_object(bytes, Targets::default(), Limits::default());
    let word_path = ["WordDocument".to_string()];
    let fib = FileInformationBlock::parse(package.stream(&word_path).unwrap()).unwrap();
    let table_path = [if fib.which_table_stream() {
        "1Table"
    } else {
        "0Table"
    }
    .to_string()];
    let (offset, length) = fib.get_table_pointer(30)?;
    if length != 36 {
        return None;
    }
    let offset = usize::try_from(offset).unwrap();
    let mut table = package.stream(&table_path).unwrap().to_vec();
    let selsf = &mut table[offset..offset + 36];
    selsf.fill(0);
    selsf[0..2].copy_from_slice(&flags.to_le_bytes());
    selsf[2] = 1;
    selsf[4..8].copy_from_slice(&cp.to_le_bytes());
    selsf[8..12].copy_from_slice(&(cp + 1).to_le_bytes());
    selsf[20..24].copy_from_slice(&cp.to_le_bytes());
    selsf[24..26].copy_from_slice(&1u16.to_le_bytes());
    package.put_stream(&table_path, table).unwrap();
    Some((crate::package::object_edit_bytes(&package).unwrap(), cp))
}

/// Text inserted at a selected inline picture (its 0x0001 character) or
/// floating shape (its 0x0008 anchor) is written in front of the object, so the
/// saved selection moves with the object and covers none of the new text;
/// rejecting the insertion restores the record.
#[test]
fn tracked_insertion_at_a_selected_object_moves_the_selection_with_the_object() {
    let fixtures = [
        "testPictures.doc",
        "FloatingPictures.doc",
        "picture.doc",
        "PngPicture.doc",
        "pictures_escher.doc",
        "image-comment-at-char.doc",
        "watermark.doc",
    ];
    for (unit, flags) in [(0x0001u16, 1u16 << 12), (0x0008, 1 << 8)] {
        let mut tested = 0;
        for name in fixtures {
            let Some((source, cp)) = fixture_with_object_selection(name, unit, flags) else {
                continue;
            };
            let mut editor = RevisionEditor::open(source, Limits::default()).unwrap();
            let recorded = editor.saved_selection().unwrap().unwrap();
            editor
                .add_text(
                    cp,
                    "Rev1",
                    RevisionKind::Insertion,
                    RevisionMetadata::new("Rev1"),
                )
                .unwrap_or_else(|error| panic!("{name}: {error}"));
            let moved = editor.saved_selection().unwrap().unwrap();
            assert_eq!(
                (moved.cp_first(), moved.cp_lim(), moved.cp_anchor()),
                (cp + 4, cp + 5, cp + 4),
                "{name} {unit:#06x}"
            );
            let text = editor
                .main_story_text()
                .unwrap()
                .encode_utf16()
                .collect::<Vec<_>>();
            assert_eq!(text[cp as usize + 4], unit, "{name} {unit:#06x}");

            let output = editor.clone().finish().unwrap();
            let mut reopened = RevisionEditor::open(output, Limits::default()).unwrap();
            let index = reopened
                .revisions()
                .unwrap()
                .iter()
                .position(|revision| revision.author == "Rev1")
                .unwrap();
            reopened.reject(index).unwrap();
            assert_eq!(
                reopened.saved_selection().unwrap().unwrap().bytes(),
                recorded.bytes(),
                "{name} {unit:#06x}"
            );
            tested += 1;
        }
        assert!(tested > 0, "no fixture has a main-story {unit:#06x}");
    }
}

/// MS-DOC 2.3.1 requires the main document's last character to be a paragraph
/// mark, so a tracked insertion at `ccpText` (after that mark) is refused, and
/// one in front of the mark extends the last paragraph.
#[test]
fn tracked_insertion_after_the_final_paragraph_mark_is_refused() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/ole/doc/NoHeadFoot.doc");
    let source = std::fs::read(path).unwrap();
    let mut editor = RevisionEditor::open(source.clone(), Limits::default()).unwrap();
    assert_eq!(editor.main_story_cp_len(), 180);
    assert!(editor.main_story_text().unwrap().ends_with('\r'));
    for cp in [180, 181] {
        let error = editor
            .add_text(
                cp,
                "x",
                RevisionKind::Insertion,
                RevisionMetadata::new("Rev1"),
            )
            .unwrap_err();
        assert!(matches!(error, PackageError::Corrupted(_)), "{cp}: {error}");
    }
    assert!(
        editor
            .add_text(
                180,
                "x",
                RevisionKind::Insertion,
                RevisionMetadata::new("Rev1"),
            )
            .unwrap_err()
            .to_string()
            .contains("final paragraph mark")
    );
    assert_eq!(editor.clone().finish().unwrap(), source);

    let inserted = editor
        .add_text(
            179,
            "x",
            RevisionKind::Insertion,
            RevisionMetadata::new("Rev1"),
        )
        .unwrap();
    assert_eq!((inserted.start_cp, inserted.end_cp), (179, 180));
    assert_eq!(editor.main_story_cp_len(), 181);
    assert!(editor.main_story_text().unwrap().ends_with("x\r"));
    let reopened = RevisionEditor::open(editor.finish().unwrap(), Limits::default()).unwrap();
    assert!(reopened.main_story_text().unwrap().ends_with("x\r"));
}

/// `base_doc` with `data` appended to its table stream and FIB pair `index`
/// pointing at it.
fn base_doc_with_table(index: usize, data: &[u8]) -> Vec<u8> {
    let mut package = open_object(base_doc(), Targets::default(), Limits::default());
    let word_path = ["WordDocument".to_string()];
    let mut word = package.stream(&word_path).unwrap().to_vec();
    let fib = FileInformationBlock::parse(&word).unwrap();
    assert!(fib.table_pointer_count().unwrap() > index);
    let table_path = [if fib.which_table_stream() {
        "1Table"
    } else {
        "0Table"
    }
    .to_string()];
    let mut table = package.stream(&table_path).unwrap().to_vec();
    let offset = u32::try_from(table.len()).unwrap();
    table.extend_from_slice(data);
    let pointer = 154 + index * 8;
    word[pointer..pointer + 4].copy_from_slice(&offset.to_le_bytes());
    word[pointer + 4..pointer + 8]
        .copy_from_slice(&u32::try_from(data.len()).unwrap().to_le_bytes());
    package.put_stream(&word_path, word).unwrap();
    package.put_stream(&table_path, table).unwrap();
    crate::package::object_edit_bytes(&package).unwrap()
}

fn plc(cps: &[u32], records: &[u8]) -> Vec<u8> {
    let mut data = cps
        .iter()
        .flat_map(|cp| cp.to_le_bytes())
        .collect::<Vec<_>>();
    data.extend_from_slice(records);
    data
}

fn reopened_document(bytes: Vec<u8>) -> crate::Document {
    crate::raw::Reader::from_reader(Cursor::new(bytes))
        .unwrap()
        .document()
        .unwrap()
}

/// A `PlcfTch` whose CPs run backwards is a stale cache Word ignores: it
/// reads as absent, stays as it is until text moves, and then becomes the
/// undefined cache MS-DOC 2.8.29 describes.
#[test]
fn a_stale_table_character_cache_is_marked_undefined_once_text_moves() {
    let stale = plc(&[0, 9, 4, 14], &[0; 12]);
    let source = base_doc_with_table(93, &stale);
    let document = reopened_document(source.clone());
    assert!(document.table_character_cache().unwrap().is_none());
    assert!(document.tolerance_report().defects().iter().any(|defect| {
        defect.defect
            == crate::leniency::Defect::AuxiliaryTable(
                crate::leniency::AuxiliaryTableDefect::TableCharacterCache,
            )
            && defect.context == 93
    }));

    let mut editor = RevisionEditor::open(source, Limits::default()).unwrap();
    let ccp = editor.main_story_cp_len();
    editor
        .add_text(
            2,
            "new",
            RevisionKind::Insertion,
            RevisionMetadata::new("Rev1"),
        )
        .unwrap();
    let document = reopened_document(editor.finish().unwrap());
    assert!(document.tolerance_report().is_clean());
    let cache = document.table_character_cache().unwrap().unwrap();
    let starts = cache
        .entries()
        .iter()
        .map(|entry| (entry.start_cp(), entry.info().is_unknown()))
        .collect::<Vec<_>>();
    assert_eq!(starts, [(0, false), (ccp + 3, true)]);
    assert_eq!(cache.terminal_cp(), ccp + 5);
}

/// A valid `PlcfTch` in the undefined form is no defect; a length-changing
/// edit shifts its CPs with the text and keeps its records.
#[test]
fn a_valid_table_character_cache_is_shifted_not_rewritten() {
    let ccp = RevisionEditor::open(base_doc(), Limits::default())
        .unwrap()
        .main_story_cp_len();
    let records = [0u32.to_le_bytes(), 1u32.to_le_bytes(), 7u32.to_le_bytes()].concat();
    let valid = plc(&[0, 3, ccp, ccp + 2], &records);
    let source = base_doc_with_table(93, &valid);
    let document = reopened_document(source.clone());
    assert!(document.tolerance_report().is_clean());
    assert!(document.table_character_cache().unwrap().is_some());

    let mut editor = RevisionEditor::open(source, Limits::default()).unwrap();
    editor
        .add_text(
            5,
            "new",
            RevisionKind::Insertion,
            RevisionMetadata::new("Rev1"),
        )
        .unwrap();
    let document = reopened_document(editor.finish().unwrap());
    assert!(document.tolerance_report().is_clean());
    let cache = document.table_character_cache().unwrap().unwrap();
    let entries = cache
        .entries()
        .iter()
        .map(|entry| entry.start_cp())
        .collect::<Vec<_>>();
    assert_eq!(entries, [0, 3, ccp + 3]);
    assert_eq!(cache.terminal_cp(), ccp + 5);
    let unknown = cache
        .entries()
        .iter()
        .map(|entry| entry.info().is_unknown())
        .collect::<Vec<_>>();
    assert_eq!(unknown, [false, true, true]);
}

/// A modeled CP table that does not parse no longer blocks the editor; it
/// keeps its bytes and only a length-changing edit is refused.
#[test]
fn a_malformed_modeled_cp_table_refuses_only_length_changes() {
    // A PlcfSpl whose CPs run backwards.
    let malformed = plc(&[0, 9, 4], &[0; 4]);
    let source = base_doc_with_table(55, &malformed);
    let editor = RevisionEditor::open(source.clone(), Limits::default()).unwrap();
    assert_eq!(editor.unmodeled_length_dependencies(), &[55]);

    // A tracked insertion would move text past the table: a typed refusal.
    let snapshot = Snapshot::open(source.clone(), Limits::default()).unwrap();
    let mut transaction = snapshot.edit().unwrap();
    let error = transaction
        .add_text(
            2,
            "new",
            RevisionKind::Insertion,
            RevisionMetadata::new("Rev1"),
        )
        .unwrap_err();
    let Error::Refused(refusal) = error else {
        panic!("expected a refusal, got {error}");
    };
    assert_eq!(
        refusal.kind(),
        litchi_core::edit::RefusalKind::UnsupportedContent
    );

    // Marking existing text keeps every CP, so it succeeds and leaves the
    // malformed table's bytes as they are.
    let mut editor = RevisionEditor::open(source, Limits::default()).unwrap();
    editor
        .add(0, 4, RevisionKind::Insertion, RevisionMetadata::new("Rev1"))
        .unwrap();
    let output = editor.finish().unwrap();
    let package = open_object(output, Targets::default(), Limits::default());
    let word = package.stream(&["WordDocument".to_string()]).unwrap();
    let fib = FileInformationBlock::parse(word).unwrap();
    let table_name = if fib.which_table_stream() {
        "1Table"
    } else {
        "0Table"
    };
    let table = package.stream(&[table_name.to_string()]).unwrap();
    let (offset, length) = fib.get_table_pointer(55).unwrap();
    assert_eq!(
        &table[offset as usize..(offset + length) as usize],
        malformed.as_slice()
    );
}

/// `base_doc` with the first paragraph's `PapxInFkp` replaced by `edit`,
/// which receives the FKP page and the paragraph's `BxPap` offset.
fn base_doc_with_first_papx(edit: impl FnOnce(&mut [u8], usize)) -> Vec<u8> {
    let mut package = open_object(base_doc(), Targets::default(), Limits::default());
    let word_path = ["WordDocument".to_string()];
    let mut word = package.stream(&word_path).unwrap().to_vec();
    let fib = FileInformationBlock::parse(&word).unwrap();
    let table_path = [if fib.which_table_stream() {
        "1Table"
    } else {
        "0Table"
    }
    .to_string()];
    let table = package.stream(&table_path).unwrap();
    let (offset, length) = fib.get_table_pointer(13).unwrap();
    let bte = &table[offset as usize..(offset + length) as usize];
    let count = (bte.len() - 4) / 8;
    let pn = u32::from_le_bytes(
        bte[(count + 1) * 4..(count + 1) * 4 + 4]
            .try_into()
            .unwrap(),
    ) & 0x003F_FFFF;
    let page = &mut word[pn as usize * 512..pn as usize * 512 + 512];
    let cpara = usize::from(page[511]);
    edit(page, (cpara + 1) * 4);
    package.put_stream(&word_path, word).unwrap();
    crate::package::object_edit_bytes(&package).unwrap()
}

/// A paragraph with no `PapxInFkp` (`bOffset` 0) has style 0 and no direct
/// properties (MS-DOC 2.9.23); a one-byte `GrpPrlAndIstd` holds the low byte
/// of its style index, as the reader takes it.
#[test]
fn paragraphs_without_a_full_style_index_read_as_their_style() {
    let without = base_doc_with_first_papx(|page, bx| page[bx] = 0);
    let editor = RevisionEditor::open(without, Limits::default()).unwrap();
    let mark = u32::try_from(
        editor
            .main_story_text()
            .unwrap()
            .encode_utf16()
            .position(|unit| unit == 0x000D)
            .unwrap(),
    )
    .unwrap();
    assert_eq!(editor.paragraph_grpprl(mark).unwrap(), [0, 0]);

    let one_byte = base_doc_with_first_papx(|page, bx| {
        let offset = usize::from(page[bx]) * 2;
        page[offset] = 1;
        page[offset + 1] = 0;
    });
    let editor = RevisionEditor::open(one_byte, Limits::default()).unwrap();
    assert_eq!(editor.paragraph_grpprl(mark).unwrap(), [0, 0]);
}

/// `base_doc`'s CLX, read from the table stream.
fn base_doc_clx() -> Vec<u8> {
    let bytes = base_doc();
    let package = open_object(bytes, Targets::default(), Limits::default());
    let word = package.stream(&["WordDocument".to_string()]).unwrap();
    let fib = FileInformationBlock::parse(word).unwrap();
    let table_name = if fib.which_table_stream() {
        "1Table"
    } else {
        "0Table"
    };
    let table = package.stream(&[table_name.to_string()]).unwrap();
    let (offset, length) = fib.get_table_pointer(33).unwrap();
    table[offset as usize..(offset + length) as usize].to_vec()
}

/// A fast-saved piece table (an `RgPrc`, or a `Pcd.prm` that is not zero)
/// is a typed refusal of the body editor, not a malformed file.
#[test]
fn piece_property_modifiers_are_refused_as_unsupported_content() {
    use crate::body_text::{Error as BodyError, Refusal, Snapshot};

    let clx = base_doc_clx();
    // One Prc holding sprmPJc, ahead of the Pcdt.
    let with_prc = [&[0x01, 0x03, 0x00, 0x03, 0x24, 0x01][..], &clx].concat();
    // The first Pcd's Prm0 applies sprmPJc (isprm 0x05) with operand 1.
    let mut with_prm = clx.clone();
    let pieces = (with_prm.len() - 5 - 4) / 12;
    let prm = 5 + (pieces + 1) * 4 + 6;
    with_prm[prm..prm + 2].copy_from_slice(&[0x0A, 0x01]);
    for clx in [with_prc, with_prm] {
        let source = base_doc_with_table(33, &clx);
        assert!(reopened_document(source.clone()).text().is_ok());
        let error = Snapshot::open(source, Limits::default()).unwrap_err();
        assert!(
            matches!(error, BodyError::Refused(Refusal::PropertyModifiers)),
            "{error}"
        );
        assert_eq!(
            Refusal::PropertyModifiers.kind(),
            litchi_core::edit::RefusalKind::UnsupportedContent
        );
    }
}

/// Text the editor appends to `WordDocument` gets PAPX FKP entries with the
/// properties of the paragraph it was written into, as Word writes them;
/// LibreOffice otherwise drops paragraph and list properties on import.
#[test]
fn appended_text_is_covered_by_its_paragraphs_papx() {
    use crate::body_text::Snapshot;
    use litchi_core::Position;

    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/doc/161786.doc");
    let real = std::fs::read(path).unwrap();
    let mut writer = Builder::new();
    for text in ["First paragraph", "Second paragraph", "Third paragraph"] {
        writer.add_paragraph(text).unwrap();
    }
    let mut synthetic = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut synthetic).unwrap();
    // An empty paragraph before a table: text written into it takes the
    // paragraph's properties, not those of the table cell that follows.
    let mut writer = Builder::new();
    writer.add_paragraph("").unwrap();
    let table = writer.add_table(1, 1).unwrap();
    writer.set_table_cell_text(table, 0, 0, "cell").unwrap();
    let mut before_table = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut before_table).unwrap();
    for source in [synthetic.into_inner(), before_table.into_inner(), real] {
        let before = RevisionEditor::open(source.clone(), Limits::default()).unwrap();
        assert_eq!(before.papx_coverage_gaps().unwrap(), (0, 0));

        // A length-changing and a same-length replacement of the first
        // paragraph.
        let first = Snapshot::open(source.clone(), Limits::default())
            .unwrap()
            .paragraphs(crate::body_text::Projection::All)
            .unwrap()[0]
            .text()
            .encode_utf16()
            .count();
        let same_length = (first > 0).then(|| "x".repeat(first));
        for text in std::iter::once("Replaced first paragraph".to_string()).chain(same_length) {
            let snapshot = Snapshot::open(source.clone(), Limits::default()).unwrap();
            let mut edit = snapshot.edit().unwrap();
            edit.replace_paragraph(Position::new(0), &text).unwrap();
            let output = edit.commit().unwrap().package().bytes().to_vec();
            let after = RevisionEditor::open(output, Limits::default()).unwrap();
            assert_eq!(after.papx_coverage_gaps().unwrap(), (0, 0), "{text}");
        }

        // A tracked insertion is covered the same way.
        let mut editor = RevisionEditor::open(source, Limits::default()).unwrap();
        editor
            .add_text(
                1,
                "new",
                RevisionKind::Insertion,
                RevisionMetadata::new("Rev1"),
            )
            .unwrap();
        let after = RevisionEditor::open(editor.finish().unwrap(), Limits::default()).unwrap();
        assert_eq!(after.papx_coverage_gaps().unwrap(), (0, 0));
    }
}

/// Several replacements are published together: every appended text range
/// keeps the properties of its own paragraph, and each `PlcfBtePapx` entry
/// is the first FC of its page (MS-DOC 2.8.6).
#[test]
fn replacements_in_several_paragraphs_are_covered_by_one_publication() {
    let mut writer = Builder::new();
    for text in ["First paragraph", "Second paragraph", "Third paragraph"] {
        writer.add_paragraph(text).unwrap();
    }
    let mut source = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut source).unwrap();
    let mut editor = RevisionEditor::open(source.into_inner(), Limits::default()).unwrap();
    assert_eq!(editor.papx_bin_table_mismatches().unwrap(), 0);
    editor
        .replace_plain_texts(&[(35, 36, "ZZ"), (17, 17, "Y"), (2, 3, "XX")])
        .unwrap();
    let after = RevisionEditor::open(editor.finish().unwrap(), Limits::default()).unwrap();
    assert_eq!(after.papx_bin_table_mismatches().unwrap(), 0);
    assert_eq!(after.papx_coverage_gaps().unwrap(), (0, 0));
    let text = crate::body_text::Snapshot::open(after.finish().unwrap(), Limits::default())
        .unwrap()
        .paragraphs(crate::body_text::Projection::All)
        .unwrap()
        .iter()
        .map(|paragraph| paragraph.text().to_owned())
        .collect::<Vec<_>>();
    assert_eq!(
        text,
        ["FiXXst paragraph", "SYecond paragraph", "ThZZrd paragraph"]
    );
}

/// A paragraph ends at a section mark (0x000C that closes a `PlcfSed`
/// section, MS-DOC 2.4.2): text inserted into it takes its own PAPX, not the
/// next paragraph's. A page break (0x000C inside a section) ends nothing.
#[test]
fn text_inserted_before_a_section_mark_takes_its_own_paragraphs_papx() {
    let centered = ParagraphFormatting {
        alignment: Some(1),
        ..Default::default()
    };
    let mut writer = Builder::new();
    writer.add_paragraph("one").unwrap();
    writer.add_section_break_at_cp(4).unwrap();
    writer
        .add_paragraph_with_format("two", CharacterFormatting::default(), centered.clone())
        .unwrap();
    writer.add_paragraph("pa\u{c}ge").unwrap();
    writer
        .add_paragraph_with_format("tail", CharacterFormatting::default(), centered)
        .unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    // The writer ends a section with a paragraph mark; Word writes a section
    // mark there, so turn the mark that closes the first section into one.
    let mut package = open_object(output.into_inner(), Targets::default(), Limits::default());
    let word_path = ["WordDocument".to_string()];
    let mut word = package.stream(&word_path).unwrap().to_vec();
    let needle = "one\r"
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect::<Vec<_>>();
    let at = word
        .windows(needle.len())
        .position(|window| window == needle.as_slice())
        .unwrap();
    word[at + 6] = 0x0C;
    package.put_stream(&word_path, word).unwrap();
    let source = crate::package::object_edit_bytes(&package).unwrap();

    let editor = RevisionEditor::open(source.clone(), Limits::default()).unwrap();
    let text = editor.main_story_text().unwrap();
    let units = text.encode_utf16().collect::<Vec<_>>();
    assert_eq!(
        units[3], 0x000C,
        "the builder writes a section mark: {text:?}"
    );
    let (one, section_mark) = editor.papx_and_end_at(3).unwrap();
    assert!(section_mark);
    let (two, _) = editor.papx_and_end_at(7).unwrap();
    assert_ne!(one, two);
    let page_break = units
        .iter()
        .enumerate()
        .skip(4)
        .find(|(_, unit)| **unit == 0x000C)
        .map(|(cp, _)| u32::try_from(cp).unwrap())
        .expect("page break");
    let (page, ends) = editor.papx_and_end_at(page_break).unwrap();
    assert!(!ends, "a page break inside a section ends no paragraph");

    // A tracked insertion into the first paragraph, and one before the page
    // break, keep the properties of the paragraph they join.
    let mut editor = RevisionEditor::open(source, Limits::default()).unwrap();
    editor
        .add_text(
            1,
            "new",
            RevisionKind::Insertion,
            RevisionMetadata::new("Rev1"),
        )
        .unwrap();
    editor
        .add_text(
            page_break + 3,
            "more",
            RevisionKind::Insertion,
            RevisionMetadata::new("Rev1"),
        )
        .unwrap();
    let after = RevisionEditor::open(editor.finish().unwrap(), Limits::default()).unwrap();
    assert_eq!(after.papx_and_end_at(1).unwrap().0, one);
    assert_eq!(after.papx_and_end_at(page_break + 3).unwrap().0, page);
    assert_eq!(after.papx_coverage_gaps().unwrap(), (0, 0));
}

/// Run insertions (a hyperlink field and an equation object) give the text
/// they write the PAPX of the paragraph they join.
#[test]
fn inserted_runs_are_covered_by_their_paragraphs_papx() {
    use litchi_core::Position;

    let mut writer = Builder::new();
    writer.add_paragraph("First paragraph").unwrap();
    writer.add_paragraph("Second paragraph").unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    let source = crate::Package::from_bytes(&output.into_inner()).unwrap();

    let mut edit = source.edit().unwrap();
    edit.insert_hyperlink(
        Position::new(1),
        3,
        &crate::body_text::HyperlinkInsert {
            instruction: r#"HYPERLINK "http://example.com/""#.to_string(),
            text: "link".to_string(),
        },
    )
    .unwrap();
    let bytes = edit.commit().unwrap().package().to_bytes().unwrap();
    let after = RevisionEditor::open(bytes, Limits::default()).unwrap();
    assert_eq!(after.papx_coverage_gaps().unwrap(), (0, 0));

    #[cfg(feature = "equation")]
    {
        let (content, _) = crate::EquationContent::from_latex(
            "x^2",
            &litchi_equation::MtefTarget::MathType,
            12.0,
            &litchi_equation::Limits::DEFAULT,
        )
        .unwrap();
        let mut edit = source.edit().unwrap();
        edit.insert_equation(Position::new(0), 5, crate::EquationKind::MathType, &content)
            .unwrap();
        let bytes = edit.commit().unwrap().package().to_bytes().unwrap();
        let after = RevisionEditor::open(bytes, Limits::default()).unwrap();
        assert_eq!(after.papx_coverage_gaps().unwrap(), (0, 0));
    }
}

/// A revision mark whose author index `SttbfRMark` does not hold reads with
/// an empty author, and the open records the index once.
#[test]
fn a_revision_author_index_past_sttbf_rmark_reads_with_an_empty_author() {
    // SttbfRMark with only its leading "Unknown" author.
    let mut sttbf = Vec::new();
    sttbf.extend_from_slice(&0xFFFFu16.to_le_bytes());
    sttbf.extend_from_slice(&1u16.to_le_bytes());
    sttbf.extend_from_slice(&0u16.to_le_bytes());
    sttbf.extend_from_slice(&7u16.to_le_bytes());
    sttbf.extend("Unknown".encode_utf16().flat_map(u16::to_le_bytes));
    let document = reopened_document(base_doc_with_table(51, &sttbf));
    let paragraphs = document.paragraphs().unwrap();
    let deleted = paragraphs
        .iter()
        .flat_map(|paragraph| paragraph.runs().unwrap())
        .find_map(|run| run.deletion_revision().cloned())
        .expect("the deleted run keeps its revision mark");
    assert_eq!(deleted.author, "");
    assert_eq!(deleted.author_index, 1);
    let recorded = document
        .tolerance_report()
        .defects()
        .iter()
        .filter(|defect| {
            defect.defect
                == crate::leniency::Defect::AuxiliaryTable(
                    crate::leniency::AuxiliaryTableDefect::RevisionMarkAuthorResolution,
                )
        })
        .map(|defect| defect.context)
        .collect::<Vec<_>>();
    assert_eq!(recorded, [1]);
}
