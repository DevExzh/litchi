//! Tracked deletions in the other DOC stories.
use super::{BatchMode, Props, set, text};
use litchi_cfb::{OleFile, OleFileLimits};
use litchi_doc::parts::fkp::ChpxFkp;
use litchi_doc::writer::{
    ChpxFkpBuilder, CommentEntry, FloatingPosition, FootnoteEntry, Kind, Shape, TextRevision,
};
use litchi_doc::{Builder, CharacterFormatting, DateTime, Package};
use litchi_ops::open_bytes;
use std::io::Cursor;

const HIDDEN: &str = "del😀";
const STORIES: [&str; 4] = ["/header[1]", "/footer[1]", "/footnote[1]", "/endnote[1]"];

fn source(left: &str, right: &str) -> Vec<u8> {
    marked(left, right, "del")
}

fn marked(left: &str, right: &str, kind: &str) -> Vec<u8> {
    let body = format!("{left}{HIDDEN}{right}");
    let mut writer = Builder::new();
    let change = TextRevision::new("Ada").with_timestamp(DateTime {
        year: 2025,
        month: 3,
        day: 7,
        hour: 11,
        minute: 23,
        weekday: 5,
    });
    writer
        .add_paragraph_runs(
            vec![
                (
                    "seed".into(),
                    CharacterFormatting {
                        preserved_properties_for_revision: (kind == "format")
                            .then(|| Box::new(CharacterFormatting::default())),
                        bold: (kind == "format").then_some(true),
                        insertion_revision: (kind == "ins").then_some(change.clone()),
                        deletion_revision: (kind == "del").then_some(change),
                        formatting_revision: (kind == "format")
                            .then(|| litchi_doc::writer::FormattingRevision::new("Ada")),
                        ..Default::default()
                    },
                ),
                (" plain".into(), Default::default()),
            ],
            Default::default(),
        )
        .unwrap();
    writer.set_odd_header(&body);
    writer.set_odd_footer(&body);
    writer.add_footnote(FootnoteEntry::new(5, &body, 1));
    writer.add_endnote(FootnoteEntry::new(6, &body, 1));
    writer.add_comment(CommentEntry::new(7, &body, "Amy", "A"));
    writer
        .insert_floating_text_box(
            Shape::new(Kind::Rectangle, 2000, 1000).unwrap(),
            FloatingPosition::new(1440, 1440),
            &body,
        )
        .unwrap();
    let mut bytes = writer.build().unwrap().to_bytes().unwrap();
    // The builder writes revision properties in the body only. Copy the
    // seed's CHPX to the marked text in the other stories on the same page.
    let mut ole = OleFile::open(Cursor::new(&bytes), OleFileLimits::default()).unwrap();
    let word = ole.open_stream(&["WordDocument"]).unwrap();
    let table = ole.open_stream(&["1Table"]).unwrap();
    let number = |s: &[u8], i| u32::from_le_bytes(s[i..i + 4].try_into().unwrap()) as usize;
    let bte = number(&word, 154 + 12 * 8);
    let at = number(&table, bte + 8) * 512;
    let page = &word[at..at + 512];
    let original = ChpxFkp::parse(page, &word).unwrap();
    let mark = &original.entries()[0].grpprl;
    let needle: Vec<_> = HIDDEN.encode_utf16().flat_map(u16::to_le_bytes).collect();
    let mut chpx = ChpxFkpBuilder::new();
    for entry in original.entries() {
        let mut start = entry.fc;
        let span = &word[start as usize..entry.end_fc as usize];
        if let Some(offset) = span.windows(needle.len()).position(|w| w == needle) {
            let from = start + offset as u32;
            if start < from {
                chpx.add_entry(start, from, entry.grpprl.clone());
            }
            start = from + needle.len() as u32;
            chpx.add_entry(from, start, mark.clone());
        }
        if start < entry.end_fc {
            chpx.add_entry(start, entry.end_fc, entry.grpprl.clone());
        }
    }
    let pages = chpx.generate_pages().unwrap();
    assert_eq!(pages.pages.len(), 1);
    bytes
        .chunks_exact_mut(512)
        .find(|p| *p == page)
        .unwrap()
        .copy_from_slice(&pages.pages[0]);
    bytes
}

fn check_hidden(bytes: &[u8]) {
    let doc = Package::from_bytes(bytes).unwrap().document();
    let paragraphs = doc.paragraphs().unwrap();
    let marks: Vec<_> = paragraphs
        .iter()
        .flat_map(|p| p.iter_runs())
        .filter_map(|run| run.deletion_revision())
        .collect();
    assert_eq!(marks.len(), 7);
    assert!(marks.iter().all(|m| {
        m.author == "Ada"
            && m.timestamp
                .is_some_and(|d| d.year == 2025 && d.minute == 23)
    }));
    let deleted: Vec<_> = doc
        .deleted_ranges()
        .iter()
        .map(|r| doc.text_in_range(*r))
        .collect();
    assert_eq!(
        deleted,
        ["seed", HIDDEN, HIDDEN, HIDDEN, HIDDEN, HIDDEN, HIDDEN]
    );
}

#[test]
fn story_assignments_preserve_deletions() {
    for (left, right) in [
        ("", "right😀"),
        ("😀left", "right😀"),
        ("left😀", ""),
        ("", ""),
    ] {
        let original = source(left, right);
        check_hidden(&original);
        let file = open_bytes(original.clone()).unwrap();
        for story in STORIES {
            for path in [story.to_string(), format!("{story}/p[1]")] {
                let old = text(&file, &path);
                assert_eq!(old, format!("{left}{right}"), "{path}");
                assert_eq!(
                    file.set(path.as_str(), Props::from_wire([("text", old.as_str())]))
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    original
                );
                let beside = format!("{left}X{right}");
                for value in ["changed😀", "", beside.as_str()] {
                    let item = set(&path, Props::from_wire([("text", value.to_owned())]));
                    let single = file
                        .apply(&item)
                        .unwrap_or_else(|err| panic!("{path} {old} -> {value}: {err}"));
                    let saved = single.file().to_bytes().unwrap();
                    assert_eq!(text(single.file(), &path), value, "{path}");
                    check_hidden(&saved);
                    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                        let result = file.batch(std::slice::from_ref(&item), mode).unwrap();
                        assert_eq!(result.file().to_bytes().unwrap(), saved);
                        assert_eq!(
                            result
                                .patch()
                                .inverse()
                                .apply(result.file())
                                .unwrap()
                                .to_bytes()
                                .unwrap(),
                            original
                        );
                    }
                }
            }
        }
    }
}

fn checked_edit(original: &[u8], item: litchi_ops::BatchItem<'_>) -> litchi_ops::File {
    let file = open_bytes(original.to_vec()).unwrap();
    let single = file.apply(&item).unwrap();
    let saved = single.file().to_bytes().unwrap();
    assert_ne!(saved, original);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch(std::slice::from_ref(&item), mode).unwrap();
        assert_eq!(result.file().to_bytes().unwrap(), saved);
        let undone = result.patch().inverse().apply(result.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), original);
    }
    open_bytes(saved).unwrap()
}

#[test]
fn remove_whole_stories_including_their_deletions() {
    let original = source("a", "b");
    let file = open_bytes(original.clone()).unwrap();
    for path in STORIES {
        let mut item = litchi_ops::BatchItem::new("remove");
        item.path = Some(path.into());
        let saved = checked_edit(&original, item);
        assert!(saved.get(path).is_err(), "{path}");
        assert_eq!(saved.query("revision").unwrap().count(), 6);
        for other in STORIES {
            if path != other {
                assert_eq!(text(&saved, other), "ab");
            }
        }
        let p = format!("{path}/p[1]");
        let err = file.remove(p.as_str()).unwrap_err();
        assert!(err.message().contains("tracked"), "{p}: {err}");
    }
}

#[test]
fn native_story_ranges_cannot_erase_a_deletion() {
    let original = source("a", "b");
    let package = Package::from_bytes(&original).unwrap();
    let doc = package.document();
    for &range in &doc.deleted_ranges()[1..] {
        let mut edit = package.edit().unwrap();
        assert!(
            edit.replace_story_text(range, "erase").is_err(),
            "{range:?}"
        );
    }
}

#[test]
fn read_only_stories_name_the_key() {
    for (left, right) in [("", "tail"), ("left😀", "right"), ("head", ""), ("", "")] {
        let original = source(left, right);
        let file = open_bytes(original.clone()).unwrap();
        for path in [
            "/comments/comment[1]",
            "/comments/comment[1]/p[1]",
            "/body/textbox[1]",
        ] {
            assert_eq!(text(&file, path), format!("{left}{right}"), "{path}");
            let err = file
                .set(path, Props::from_wire([("TeXt", "X")]))
                .unwrap_err();
            assert_eq!(err.property_wire(), Some("TeXt"), "{path}: {err}");
            assert_eq!(err.code(), litchi_ops::Code::UnsupportedProperty);
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                use litchi_ops::{
                    ItemResult,
                    batch::{Options, Unsupported},
                };
                let items = [
                    set(path, Props::from_wire([("TeXt", "X")])),
                    set("/header[1]", Props::from_wire([("text", "changed")])),
                ];
                let result = file
                    .batch_with(
                        &items,
                        &Options::new().mode(mode).unsupported(Unsupported::Warn),
                    )
                    .unwrap();
                let ItemResult::Applied(applied) = &result.value()[0] else {
                    panic!("expected a warning")
                };
                assert_eq!(applied.warnings[0].property_wire(), Some("TeXt"));
                assert_eq!(text(result.file(), "/header[1]"), "changed");
                check_hidden(&result.file().to_bytes().unwrap());
            }
        }
        assert_eq!(file.to_bytes().unwrap(), original);
    }
}

#[test]
fn run_insertions_and_removals_beside_deletions_preserve_the_mark() {
    use litchi_ops::{Key, NewNode, Placement};
    for (left, right) in [("", "tail"), ("left😀", "right"), ("head", ""), ("", "")] {
        let file = open_bytes(source(left, right)).unwrap();
        for path in STORIES {
            let p = format!("{path}/p[1]");
            for at in [Placement::Start, Placement::End] {
                let added = file
                    .add(
                        p.as_str(),
                        NewNode::wire("run")
                            .prop(Key::wire("text"), "Z")
                            .prop(Key::wire("bold"), true)
                            .at(at),
                    )
                    .unwrap();
                check_hidden(&added.file.to_bytes().unwrap());
                let removed = added.file.remove(added.path.to_string().as_str()).unwrap();
                let removed = open_bytes(removed.to_bytes().unwrap()).unwrap();
                assert_eq!(text(&removed, path), format!("{left}{right}"));
                check_hidden(&removed.to_bytes().unwrap());
            }
        }
    }
}

#[test]
#[cfg(feature = "conversion")]
fn dropped_text_box_deletion_is_named() {
    use litchi_convert::{Category, Location, Story};
    let file = open_bytes(source("start", "end")).unwrap();
    let converted = file.convert_to(litchi_core::FileFormat::Docx).unwrap();
    assert!(
        converted
            .report
            .findings_in(Category::TrackedChanges)
            .any(|finding| matches!(
                finding.location,
                Location::Paragraph {
                    story: Story::TextBox,
                    ..
                }
            )),
        "{:?}",
        converted.report.findings()
    );
}

#[test]
fn each_story_revision_has_a_readable_path() {
    let file = open_bytes(source("start", "end")).unwrap();
    let paths = file
        .query("revision[@type=del][@author=Ada]")
        .unwrap()
        .map(|item| item.unwrap().positional_path().to_string())
        .collect::<Vec<_>>();
    assert_eq!(paths.len(), 7);
    for (index, path) in paths.iter().enumerate() {
        assert_eq!(path, &format!("/revision[{}]", index + 1));
        if index > 0 {
            assert_eq!(text(&file, path), HIDDEN);
        }
    }
}

const NOTE: &[u8] = include_bytes!(
    "../../../../test-data/libreoffice-core/sw/qa/extras/ww8import/data/changes-in-footnote.doc"
);

#[test]
fn removing_a_note_reference_run_names_the_tracked_text() {
    let file = open_bytes(NOTE.to_vec()).unwrap();
    let err = file.remove("/body/p[1]/r[2]").unwrap_err();
    assert!(err.message().contains("tracked text"), "{err}");
    assert_eq!(file.to_bytes().unwrap(), NOTE);
}

const TARGETS: [&str; 6] = [
    "/footnote[1]",
    "/header[1]",
    "/footer[1]",
    "/comments/comment[1]",
    "/endnote[1]",
    "/body/textbox[1]",
];

#[test]
fn review_one_story_preserves_body_and_other_stories() {
    for kind in ["del", "ins", "format"] {
        let original = marked("😀", "b", kind);
        for action in ["accept", "reject"] {
            let keeps = kind == "format" || (action == "accept") == (kind == "ins");
            for (i, path) in TARGETS.iter().enumerate() {
                let rev = format!("/revision[{}]", i + 2);
                let saved =
                    checked_edit(&original, set(&rev, Props::from_wire([("AcTion", action)])));
                assert_eq!(text(&saved, "/revision[1]"), "seed");
                assert_eq!(saved.query("revision").unwrap().count(), 6);
                if kind == "format" {
                    let native = Package::from_bytes(&saved.to_bytes().unwrap()).unwrap();
                    let doc = native.document();
                    let runs = doc.paragraphs().unwrap();
                    let bold = runs
                        .iter()
                        .flat_map(|p| p.iter_runs())
                        .filter(|r| {
                            r.text().unwrap() == HIDDEN && r.properties().is_bold == Some(true)
                        })
                        .count();
                    assert_eq!(bold, if action == "accept" { 6 } else { 5 });
                }
                for other in TARGETS {
                    let visible = if *path == other { keeps } else { kind != "del" };
                    assert_eq!(
                        text(&saved, other),
                        if visible { "😀del😀b" } else { "😀b" },
                        "{kind} {action} {path} -> {other}"
                    );
                }
            }
        }
    }
}

#[test]
fn review_all_uses_the_original_ranges() {
    let original = source("a", "b");
    for path in [
        "/revision",
        "/revision[@author=ada][@type=del]",
        "/revision[@type=del][@author=Ada]",
    ] {
        let saved = checked_edit(
            &original,
            set(path, Props::from_wire([("action", "accept")])),
        );
        assert_eq!(saved.query("revision").unwrap().count(), 0);
        for story in TARGETS {
            assert_eq!(text(&saved, story), "ab");
        }
    }
}

#[test]
fn rejected_formatting_from_word_leaves_no_revision() {
    let file = super::word_review();
    let formats = file.query("revision[@type=format]").unwrap().count();
    let all = file.query("revision").unwrap().count();
    assert!(formats > 0 && all > formats);
    for (path, left) in [("/revision[@type=format]", all - formats), ("/revision", 0)] {
        let edited = super::word_review()
            .set(path, Props::from_wire([("action", "reject")]))
            .unwrap();
        assert_eq!(edited.query("revision").unwrap().count(), left, "{path}");
    }
}

#[test]
fn a_protected_document_refuses_reviews_for_its_protection() {
    use litchi_doc::parts::document_properties::ProtectionSettings;
    let deleted = CharacterFormatting {
        deletion_revision: Some(TextRevision::new("Ada")),
        ..Default::default()
    };
    let mut writer = Builder::new();
    writer
        .add_paragraph_runs(
            vec![
                ("gone".into(), deleted),
                ("kept".into(), Default::default()),
            ],
            Default::default(),
        )
        .unwrap();
    writer
        .set_protection(ProtectionSettings {
            comments_or_read_only: true,
            ..Default::default()
        })
        .unwrap();
    let file = open_bytes(writer.build().unwrap().to_bytes().unwrap()).unwrap();
    for path in ["/revision[1]", "/revision"] {
        let error = file
            .set(path, Props::from_wire([("action", "accept")]))
            .unwrap_err();
        assert!(error.message().contains("protected"), "{}", error.message());
        assert!(error.suggestion().is_some());
    }
}

#[test]
fn mixed_changes_in_one_footnote() {
    let original = NOTE;
    for (filter, action, deleted, inserted, count) in [
        ("/revision[@type=ins]", "reject", false, false, 1),
        ("/revision[@type=del]", "reject", true, true, 1),
        ("/revision", "reject", true, false, 0),
        ("/revision", "accept", false, true, 0),
    ] {
        let saved = checked_edit(
            original,
            set(filter, Props::from_wire([("action", action)])),
        );
        let note = text(&saved, "/footnote[1]");
        assert_eq!(note.contains("dolor sit amet"), deleted);
        assert_eq!(note.contains("newly added text here"), inserted);
        assert_eq!(saved.query("revision").unwrap().count(), count);
    }
}

#[test]
fn deleted_reference_leaves_an_addressable_definition_until_review() {
    use litchi_doc::tracked_revision::{RevisionKind, RevisionMetadata};
    for endnote in [false, true] {
        let mut writer = Builder::new();
        writer.add_paragraph("before after").unwrap();
        for (at, body, n) in [(1, "keep", 1), (6, "pending", 2)] {
            let note = FootnoteEntry::new(at, body, n);
            if endnote {
                writer.add_endnote(note);
            } else {
                writer.add_footnote(note);
            }
        }
        let bytes = writer.build().unwrap().to_bytes().unwrap();
        let package = Package::from_bytes(&bytes).unwrap();
        let doc = package.document();
        let (name, notes) = if endnote {
            ("endnote", doc.endnotes().unwrap())
        } else {
            ("footnote", doc.footnotes().unwrap())
        };
        let at = notes[1].reference_position;
        let mut edit = package.edit_tracked_revisions().unwrap();
        edit.add(
            at,
            at + 1,
            RevisionKind::Deletion,
            RevisionMetadata::new("Ada"),
        )
        .unwrap();
        let original = edit.commit().unwrap().package().to_bytes().unwrap();
        let file = open_bytes(original.clone()).unwrap();
        let path = format!("/{name}[2]");
        assert_eq!(text(&file, &path), "pending");
        let property = |file: &litchi_ops::File| {
            file.get(path.as_str())
                .unwrap()
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == "referenceDeleted")
                .map(|p| p.to_string())
        };
        assert_eq!(property(&file).as_deref(), Some("true"));
        let restored = checked_edit(
            &original,
            set("/revision[1]", Props::from_wire([("action", "reject")])),
        );
        assert_eq!(text(&restored, &path), "pending");
        assert_eq!(property(&restored), None);
        let mut remove = litchi_ops::BatchItem::new("remove");
        remove.path = Some(path.clone().into());
        for item in [
            remove,
            set("/revision[1]", Props::from_wire([("action", "accept")])),
        ] {
            let saved = checked_edit(&original, item);
            assert_eq!(text(&saved, &format!("/{name}[1]")), "keep");
            assert!(saved.get(path.as_str()).is_err());
            assert_eq!(saved.query("revision").unwrap().count(), 0);
            assert_eq!(text(&saved, "/body/p[1]"), text(&file, "/body/p[1]"));
        }
    }
}

#[test]
fn native_review_requires_a_nonempty_current_selection() {
    use litchi_doc::body_text::RevisionDisposition::Reject;
    let original = source("a", "b");
    let package = Package::from_bytes(&original).unwrap();
    let mut edit = package.edit().unwrap();
    let mut changes = package.document().all_story_revisions().unwrap();
    assert!(edit.dispose_revision_ranges(&[], Reject).is_err());
    let first = changes.first_mut().unwrap();
    first.start_cp += 1;
    assert!(edit.dispose_revision_ranges(&changes, Reject).is_err());
    let last = changes.last_mut().unwrap();
    last.end_cp = u32::MAX;
    assert!(edit.dispose_revision_range(last, Reject).is_err());
    assert_eq!(
        edit.commit().unwrap().package().to_bytes().unwrap(),
        original
    );
}
