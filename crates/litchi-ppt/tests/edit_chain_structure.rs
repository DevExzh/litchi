//! The structure that `PowerPoint` checks before it opens a presentation. It
//! refuses a file whose persist directories name the offset of one object more
//! than once, and one with a slide that holds a grid spacing atom.

use litchi_core::patch::{BlobLimits, PatchLimits};
use litchi_ppt::Package;
use litchi_ppt::package::edit::{Position, Target};
use std::collections::{BTreeMap, BTreeSet};
use std::io::Cursor;
use std::path::{Path, PathBuf};

const PERSIST_DIRECTORY: u16 = 6002;
const USER_EDIT: u16 = 4085;

fn u32_at(data: &[u8], at: usize) -> u32 {
    u32::from_le_bytes(data[at..at + 4].try_into().unwrap())
}

/// The live record with the identifier `id`.
fn live_record(bytes: &[u8], id: u32) -> Vec<u8> {
    let offset = chain(bytes).live[&id] as usize;
    let mut ole =
        litchi_cfb::OleFile::open(Cursor::new(bytes), litchi_cfb::OleFileLimits::default())
            .unwrap();
    let document = ole.open_stream(&["PowerPoint Document"]).unwrap();
    document[offset..offset + 8 + record(&document, offset).1.len()].to_vec()
}

/// The type and payload of the record at `at`, which must be complete.
fn record(data: &[u8], at: usize) -> (u16, &[u8]) {
    let length = u32_at(data, at + 4) as usize;
    let kind = u16::from_le_bytes([data[at + 2], data[at + 3]]);
    (kind, &data[at + 8..at + 8 + length])
}

/// What the chain of edits from the Current User stream says.
#[derive(Default)]
struct Chain {
    edits: usize,
    live: BTreeMap<u32, u32>,
    repeated_offsets: usize,
}

fn chain(bytes: &[u8]) -> Chain {
    let mut ole =
        litchi_cfb::OleFile::open(Cursor::new(bytes), litchi_cfb::OleFileLimits::default())
            .unwrap();
    let document = ole.open_stream(&["PowerPoint Document"]).unwrap();
    let mut at = u32_at(&ole.open_stream(&["Current User"]).unwrap(), 16) as usize;
    let mut chain = Chain::default();
    let mut named = BTreeSet::new();
    while at != 0 {
        chain.edits += 1;
        let (kind, edit) = record(&document, at);
        assert_eq!(kind, USER_EDIT);
        let (kind, directory) = record(&document, u32_at(edit, 12) as usize);
        assert_eq!(kind, PERSIST_DIRECTORY);
        let mut word = 0;
        while word < directory.len() {
            let run = u32_at(directory, word);
            for index in 0..run >> 20 {
                word += 4;
                let offset = u32_at(directory, word);
                record(&document, offset as usize);
                chain.repeated_offsets += usize::from(!named.insert(offset));
                chain.live.entry((run & 0xF_FFFF) + index).or_insert(offset);
            }
            word += 4;
        }
        at = u32_at(edit, 8) as usize;
    }
    chain
}

fn test_data() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data")
}

/// Every PPT fixture that opens for editing.
fn fixtures() -> Vec<(String, Vec<u8>)> {
    let mut found = Vec::new();
    for directory in [
        "govdocs1/ppt",
        "microsoft-office/powerpoint",
        "office-interop/litchi-changed",
        "ole/ppt",
        "poi/test-data/slideshow",
        "unified-ops",
        "unified-ops/acceptance-fixtures",
    ] {
        for entry in std::fs::read_dir(test_data().join(directory)).unwrap() {
            let path = entry.unwrap().path();
            if path.extension().is_some_and(|extension| extension == "ppt") {
                let bytes = std::fs::read(&path).unwrap();
                found.push((path.display().to_string(), bytes));
            }
        }
    }
    found.sort();
    found
}

/// How many slides of a presentation hold a grid spacing atom, which has
/// eight zero bytes when Litchi wrote it.
fn grids(bytes: &[u8]) -> usize {
    const GRID: [u8; 16] = [0, 0, 13, 4, 8, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
    chain(bytes)
        .live
        .keys()
        .map(|&id| live_record(bytes, id))
        .filter(|record| record[2..4] == 1006_u16.to_le_bytes())
        .filter(|record| record.windows(16).any(|window| window == GRID))
        .count()
}

/// The faults that `validate` reports for `PowerPoint`.
fn faults(bytes: &[u8]) -> Vec<String> {
    let source = std::sync::Arc::new(litchi_core::OwnedSource::new(bytes.to_vec()));
    litchi_ppt::validation::validate_source(source, litchi_ppt::validation::Limits::default())
        .unwrap()
        .issues()
        .iter()
        .map(|issue| issue.code().to_string())
        .filter(|code| code.ends_with("listed_twice") || code.ends_with("grid_spacing"))
        .collect()
}

/// One edit of each kind that rewrites or adds persist objects.
fn commit(bytes: &[u8], kind: usize) -> Option<litchi_ppt::package::edit::Commit> {
    let package = Package::from_bytes(bytes).ok()?;
    let mut edit = package.edit().ok()?;
    match kind {
        0 => edit
            .set_shape_text(Target::new(Position::new(0), Position::new(0)), "changed")
            .ok()?,
        1 => edit.insert_slide(Position::new(0)).ok()?,
        2 => edit
            .duplicate_slide(Position::new(0), Position::new(1))
            .ok()?,
        3 => edit.set_slide_hidden(Position::new(0), true).ok()?,
        4 => edit.move_slide(Position::new(0), Position::new(1)).ok()?,
        _ => edit.remove_slide(Position::new(0)).ok()?,
    }
    let commit = edit.commit().ok()?;
    (!commit.patch().is_noop()).then_some(commit)
}

fn edited(bytes: &[u8], kind: usize) -> Option<Vec<u8>> {
    commit(bytes, kind).map(|commit| commit.package().to_bytes().unwrap())
}

#[test]
fn every_edit_names_each_object_offset_once() {
    let mut edits = [0; 6];
    for (name, source) in fixtures() {
        let mut current = source;
        for (kind, count) in edits.iter_mut().enumerate() {
            let Some(next) = edited(&current, kind) else {
                continue;
            };
            let chain = chain(&next);
            assert_eq!(chain.repeated_offsets, 0, "{name}: edit {kind}");
            *count += 1;
            // The next kind edits the result, so files with several edits are
            // checked too.
            current = next;
        }
    }
    assert!(edits.iter().all(|count| *count >= 20), "{edits:?}");
}

#[test]
fn a_file_with_repeated_offsets_is_read_as_before_and_repaired_by_an_edit() {
    let path = test_data().join("unified-ops/ppt-lazy-native-fixture.ppt");
    let source = std::fs::read(path).unwrap();
    let before = chain(&source);
    assert!(before.repeated_offsets > 0 && before.edits > 1);
    assert_eq!(
        faults(&source),
        [
            "ppt.record.slide_grid_spacing",
            "ppt.record.object_listed_twice"
        ]
    );
    let after = chain(&edited(&source, 3).expect("the fixture can be edited"));
    assert_eq!(after.repeated_offsets, 0);
    assert!(before.live.keys().eq(after.live.keys()));
    let changed = before
        .live
        .iter()
        .filter(|(id, offset)| after.live[*id] != **offset)
        .count();
    assert_eq!(changed, 1, "only the edited slide moves");
}

#[test]
fn an_edit_takes_the_grid_spacing_out_of_every_slide() {
    let mut kinds = BTreeSet::new();
    for name in ["photo-album", "table-gradient", "table-options"] {
        let path = test_data().join(format!("ole/ppt/{name}.ppt"));
        let source = std::fs::read(path).unwrap();
        assert!(grids(&source) > 0, "{name}");
        let twice = chain(&source).repeated_offsets > 0;
        assert_eq!(faults(&source).len(), 1 + usize::from(twice), "{name}");
        let package = Package::from_bytes(&source).unwrap();
        for kind in 0..6 {
            let Some(commit) = commit(&source, kind) else {
                continue;
            };
            kinds.insert(kind);
            let after = commit.package().to_bytes().unwrap();
            // A removed slide is not in the slide list, where it would matter.
            let removed = usize::from(kind == 5);
            assert_eq!(grids(&after), removed, "{name}: edit {kind}");
            assert_eq!(faults(&after), [""; 0], "{name}: edit {kind}");
            // Undo brings the source back, and a stored patch does the same.
            let undone = commit
                .package()
                .apply(&commit.patch().inverse())
                .unwrap_or_else(|error| panic!("{name}: undo {kind}: {error}"));
            assert_eq!(undone.package().to_bytes().unwrap(), source);
            let blobs = BlobLimits::new(1_000, 1 << 24, 1 << 26);
            let stored = commit
                .patch()
                .to_durable(PatchLimits::new(blobs, 1 << 20, 64, 8, 4_096, 8 << 20))
                .unwrap_or_else(|error| panic!("{name}: store {kind}: {error}"));
            let replayed = package
                .apply_durable(&stored)
                .unwrap_or_else(|error| panic!("{name}: replay {kind}: {error}"));
            assert_eq!(replayed.package().to_bytes().unwrap(), after);
            let undone = replayed
                .package()
                .apply_durable(&stored.inverse())
                .unwrap_or_else(|error| panic!("{name}: stored undo {kind}: {error}"));
            let slides = |package: &Package| package.presentation().unwrap().slide_count();
            assert_eq!(slides(undone.package()), slides(&package), "{name}");
            let undone = undone.package().to_bytes().unwrap();
            let grid = ["ppt.record.slide_grid_spacing"];
            assert_eq!(faults(&undone), grid, "{name}: stored undo {kind}");
        }
        // An edit that changes nothing leaves the file as it is.
        let mut edit = package.edit().unwrap();
        edit.set_slide_hidden(Position::new(0), false).unwrap();
        if package.presentation().unwrap().slide_count() > 1 {
            edit.move_slide(Position::new(0), Position::new(1)).unwrap();
            edit.move_slide(Position::new(1), Position::new(0)).unwrap();
        }
        let commit = edit.commit().unwrap();
        assert!(commit.patch().is_noop());
        assert_eq!(commit.package().to_bytes().unwrap(), source);
    }
    // These presentations have one slide, so none is moved.
    assert_eq!(kinds.len(), 5);
}

#[test]
fn slides_of_a_new_presentation_hold_no_grid_spacing() {
    let mut writer = litchi_ppt::writer::Builder::new();
    let plain = writer.add_slide().unwrap();
    writer.add_textbox(plain, 10, 10, 200, 40, "Plain").unwrap();
    let discussed = writer.add_slide().unwrap();
    writer
        .add_comment(
            discussed,
            litchi_ppt::writer::SlideComment::new("Ann", "Look here", 0, 0),
        )
        .unwrap();
    let mut output = Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut output).unwrap();
    let bytes = output.into_inner();
    let types = |record: &[u8]| {
        const KNOWN: [u16; 3] = [1037, 5000, 12000];
        KNOWN.map(|kind| {
            record
                .windows(4)
                .any(|window| window[2..] == kind.to_le_bytes() && window[1] == 0)
        })
    };
    // The document, its master and two slides.
    assert_eq!(chain(&bytes).live.len(), 4);
    assert!(types(&live_record(&bytes, 1))[0], "the document has a grid");
    assert_eq!(types(&live_record(&bytes, 3)), [false, false, false]);
    assert_eq!(types(&live_record(&bytes, 4)), [false, true, true]);
}

#[test]
fn adding_non_outline_content_preserves_a_late_object_list() {
    use litchi_ppt::{Anchor, RecordType, writer::ShapeKind};

    // Start with the older placement and a clear fNonOutlineData flag.
    let mut bytes = std::fs::read(test_data().join("ole/ppt/graph-freeform.ppt")).unwrap();
    let slide_list = [15, 0, 240, 15, 28, 0, 0, 0, 0, 0, 243, 3, 20, 0, 0, 0];
    let at = bytes
        .windows(slide_list.len())
        .position(|w| w == slide_list)
        .unwrap();
    bytes[at + 20] &= !4;

    let source = Package::from_bytes(&bytes).unwrap();
    let original = source.presentation().unwrap();
    let before = &original.live_document_ref().unwrap().children;
    assert_eq!(before[before.len() - 2].record_type, RecordType::ExObjList);
    let mut edit = source.edit().unwrap();
    edit.append_shape(
        Position::new(0),
        ShapeKind::TextBox,
        Anchor::small(10, 20, 500, 400).unwrap(),
        "Added".into(),
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    let saved = commit.package().presentation().unwrap();
    let after = &saved.live_document_ref().unwrap().children;
    assert_eq!(before.len(), after.len());
    for (old, new) in before.iter().zip(after) {
        assert_eq!(old.record_type_raw, new.record_type_raw);
        if old.record_type == RecordType::SlideListWithText && old.instance == 0 {
            let mut expected = old.data.to_vec();
            expected[12] |= 4;
            assert_eq!(&*new.data, expected);
        } else if old.record_type != RecordType::PPDrawingGroup {
            assert_eq!(old, new);
        }
    }
    let restored = commit.package().apply(&commit.patch().inverse()).unwrap();
    assert_eq!(restored.package().to_bytes().unwrap(), bytes);
}
