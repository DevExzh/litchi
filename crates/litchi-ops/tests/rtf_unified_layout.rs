#![cfg(feature = "rtf")]

use litchi_core::Position;
use litchi_core::selector::{Path, Scope};
use litchi_ops::error::Source;
use litchi_ops::query::Query;
use litchi_ops::transaction::{Error, LimitKind, SemanticLimits};
use litchi_ops::{BatchItem, BatchMode, Code, File, NewNode, Props, open_bytes, props};
use litchi_rtf::edit::{ParagraphAlignmentUpdate, ParagraphLayoutPatch, ParagraphLayoutUpdate};

const INPUT: &[u8] = br"{\rtf1\ansi First\par Second\par Third}";
fn file() -> File {
    open_bytes(INPUT).unwrap()
}
fn property(file: &File, path: &str, name: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|property| property.key() == name)
        .unwrap()
        .to_string()
}
fn query(selector: &str) -> Query<'_> {
    Query::parse(selector)
        .unwrap()
        .with_scope(Scope::Path(Box::new(Path::parse("/body").unwrap())))
}
fn all_props() -> Props<'static> {
    Props::new()
        .with(litchi_ops::Key::wire("spaceBefore"), "6pt")
        .with(litchi_ops::Key::wire("spaceAfter"), "3pt")
        .with(litchi_ops::Key::wire("indent"), "12pt")
        .with(litchi_ops::Key::wire("rightIndent"), "4pt")
        .with(litchi_ops::Key::wire("firstLineIndent"), "-2pt")
        .with(litchi_ops::Key::wire("keepNext"), true)
        .with(litchi_ops::Key::wire("keepLines"), true)
        .with(litchi_ops::Key::wire("pageBreakBefore"), true)
}
fn native_delta() -> ParagraphLayoutPatch {
    ParagraphLayoutPatch::new()
        .with_space_before(120)
        .with_space_after(60)
        .with_left_indent(240)
        .with_right_indent(80)
        .with_first_line_indent(-40)
        .with_keep_with_next(true)
        .with_keep_together(true)
        .with_page_break_before(true)
}

#[test]
fn every_layout_property_reads_native_values_and_drives_predicates() {
    let input =
        br"{\rtf1\ansi\sb120\sa60\li240\ri80\fi-40\keep\keepn\pagebb First\par\pard Second}";
    let source = open_bytes(input.as_slice()).unwrap();
    for (name, value, default) in [
        ("spaceBefore", "6pt", "0pt"),
        ("spaceAfter", "3pt", "0pt"),
        ("indent", "12pt", "0pt"),
        ("rightIndent", "4pt", "0pt"),
        ("firstLineIndent", "-2pt", "0pt"),
        ("keepNext", "true", "false"),
        ("keepLines", "true", "false"),
        ("pageBreakBefore", "true", "false"),
    ] {
        assert_eq!(property(&source, "/body/p[1]", name), value, "{name}");
        assert_eq!(property(&source, "/body/p[2]", name), default, "{name}");
        let paths = source
            .query(format!("p[{name}={value}]").as_str())
            .unwrap()
            .map(|node| node.unwrap().path().to_string())
            .collect::<Vec<_>>();
        assert_eq!(paths, ["/body/p[1]"], "{name}");
    }
}

#[test]
fn compound_layout_matches_native_bytes_and_preserves_unselected_paragraphs() {
    let source = file();
    let changed = source.set("/body/p[2]", all_props()).unwrap();
    let native = litchi_rtf::Package::from_bytes(INPUT).unwrap();
    let mut edit = native.edit();
    edit.patch_body_paragraph_layouts(&[ParagraphLayoutUpdate::new(
        Position::new(1),
        native_delta(),
    )])
    .unwrap();
    assert_eq!(
        changed.to_bytes().unwrap(),
        edit.commit().unwrap().package().to_bytes().unwrap()
    );
    let reopened = open_bytes(changed.to_bytes().unwrap()).unwrap();
    assert_eq!(property(&reopened, "/body/p[2]", "firstLineIndent"), "-2pt");
    assert_eq!(property(&reopened, "/body/p[1]", "spaceBefore"), "0pt");
    assert_eq!(property(&reopened, "/body/p[3]", "keepLines"), "false");
    assert_eq!(source.to_bytes().unwrap(), INPUT);
}

#[test]
fn alignment_and_layout_fanout_share_one_native_publication_and_exact_history() {
    let source = file();
    let commit = source
        .edit(|edit| {
            edit.set(
                query("p"),
                all_props().with(litchi_ops::Key::wire("align"), "center"),
            )
        })
        .unwrap();
    let native = litchi_rtf::Package::from_bytes(INPUT).unwrap();
    let mut edit = native.edit();
    edit.set_body_paragraph_alignments(
        &[0, 1, 2].map(|p| {
            ParagraphAlignmentUpdate::new(Position::new(p), litchi_rtf::Alignment::Center)
        }),
    )
    .unwrap();
    edit.patch_body_paragraph_layouts(
        &[0, 1, 2].map(|p| ParagraphLayoutUpdate::new(Position::new(p), native_delta())),
    )
    .unwrap();
    assert_eq!(
        commit.file().to_bytes().unwrap(),
        edit.commit().unwrap().package().to_bytes().unwrap()
    );
    assert_eq!(
        commit
            .file()
            .query("p[keepNext=true][align=center]")
            .unwrap()
            .count(),
        3
    );
    assert_eq!(commit.diagnostics().operations(), 1);
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        INPUT
    );
    assert_eq!(
        commit.patch().apply(&file()).unwrap().to_bytes().unwrap(),
        commit.file().to_bytes().unwrap()
    );
    let reopened = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(&reopened)
            .unwrap()
            .to_bytes()
            .unwrap(),
        INPUT
    );
    assert!(matches!(
        commit.patch().apply(commit.file()).unwrap_err().leaf(),
        Source::Transaction(Error::PatchConflict)
    ));
}

#[test]
fn clearing_layout_preserves_mixed_runs_and_true_noops_keep_exact_bytes() {
    let input = br"{\rtf1\ansi\sb120\keep\b First\b0 rest\par\sb120\keep Second}";
    let source = open_bytes(input.as_slice()).unwrap();
    let commit = source
        .edit(|edit| edit.set(query("p"), props! {litchi_ops::Key::wire("spaceBefore")=>"0pt",litchi_ops::Key::wire("keepLines")=>false}))
        .unwrap();
    assert_eq!(
        commit
            .file()
            .query("p[spaceBefore=0pt][keepLines=false]")
            .unwrap()
            .count(),
        2
    );
    let native = litchi_rtf::Package::from_bytes(&commit.file().to_bytes().unwrap()).unwrap();
    let runs: Vec<_> = native
        .body()
        .runs()
        .map(|run| (run.text().to_string(), run.format().bold()))
        .collect();
    assert!(
        runs.iter()
            .any(|(text, bold)| text.contains("First") && *bold)
    );
    assert!(
        runs.iter()
            .any(|(text, bold)| text.contains("rest") && !*bold)
    );
    let noop = commit
        .file()
        .edit(|edit| edit.set(query("p"), props! {litchi_ops::Key::wire("spaceBefore")=>"0pt",litchi_ops::Key::wire("keepLines")=>false}))
        .unwrap();
    assert!(!noop.diagnostics().changed());
    assert_eq!(
        noop.file().to_bytes().unwrap(),
        commit.file().to_bytes().unwrap()
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(noop.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        input
    );
}

#[test]
fn typed_lengths_and_flags_reject_invalid_input_and_native_text_conflicts_are_atomic() {
    let source = file();
    for properties in [
        Props::new().with(litchi_ops::Key::wire("spaceBefore"), "-1pt"),
        Props::new().with(litchi_ops::Key::wire("spaceAfter"), true),
        Props::new().with(litchi_ops::Key::wire("indent"), "999999999999999pt"),
        Props::new().with(litchi_ops::Key::wire("keepNext"), "maybe"),
    ] {
        assert_eq!(
            source.set("/body/p[1]", properties).unwrap_err().code(),
            Code::InvalidValue
        );
    }
    let changed = source
        .set(
            "/body/p[1]",
            props! {litchi_ops::Key::wire("indent")=>"1in",litchi_ops::Key::wire("rightIndent")=>"-0.5in"},
        )
        .unwrap();
    assert_eq!(property(&changed, "/body/p[1]", "indent"), "72pt");
    assert_eq!(property(&changed, "/body/p[1]", "rightIndent"), "-36pt");
    let error = source
        .set(
            "/body/p[1]",
            props! {litchi_ops::Key::wire("spaceBefore")=>"2pt",litchi_ops::Key::wire("text")=>"replacement"},
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert!(matches!(
        error.leaf(),
        Source::RtfEdit(litchi_rtf::edit::Error::Refused(refusal)) if refusal.kind() == litchi_core::edit::RefusalKind::UnsupportedOperation && refusal.reason() == "paragraph-layout updates cannot compose with body text or character changes"
    ));
    let added = source
        .add(
            "/body",
            NewNode::wire("p").prop(litchi_ops::Key::wire("keepNext"), true),
        )
        .unwrap();
    assert_eq!(property(&added.file, "/body/p[4]", "keepNext"), "true");
    assert_eq!(source.to_bytes().unwrap(), INPUT);
}

#[test]
fn layout_fanout_limits_count_native_deltas_and_alignment_separately() {
    let source = file();
    for (limits, kind) in [
        (
            SemanticLimits::builder()
                .max_expanded_targets(2)
                .unwrap()
                .build()
                .unwrap(),
            LimitKind::ExpandedTargets,
        ),
        (
            SemanticLimits::builder()
                .max_operations(5)
                .unwrap()
                .build()
                .unwrap(),
            LimitKind::Operations,
        ),
        (
            SemanticLimits::builder()
                .max_staged_bytes(1)
                .unwrap()
                .build()
                .unwrap(),
            LimitKind::StagedBytes,
        ),
        (
            SemanticLimits::builder()
                .max_snapshot_bytes(1)
                .unwrap()
                .build()
                .unwrap(),
            LimitKind::SnapshotBytes,
        ),
    ] {
        let error = source
            .edit_with_options(
                litchi_ops::EditOptions::new().semantic_limits(limits),
                |edit| {
                    edit.set(
                        query("p"),
                        all_props().with(litchi_ops::Key::wire("align"), "right"),
                    )
                },
            )
            .unwrap_err();
        assert!(
            matches!(error.leaf(),Source::Transaction(Error::Limit{kind:actual,..}) if *actual==kind),
            "{error:?}"
        );
    }
    let limits = SemanticLimits::builder()
        .max_operations(3)
        .unwrap()
        .build()
        .unwrap();
    let changed = source
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |edit| edit.set(query("p"), all_props()),
        )
        .unwrap();
    assert_eq!(
        changed.file().query("p[keepLines=true]").unwrap().count(),
        3
    );
    assert_eq!(source.to_bytes().unwrap(), INPUT);
}

#[test]
fn batches_and_sequential_layout_predicates_preserve_atomicity() {
    let item = |value: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some("/body/p[1]".into());
        item.props = Some(Props::new().with(litchi_ops::Key::wire("spaceBefore"), value));
        item
    };
    let source = file();
    assert_eq!(
        source
            .batch([item("6pt"), item("invalid")], BatchMode::Atomic)
            .unwrap_err()
            .item(),
        Some(1)
    );
    let best = source
        .batch([item("6pt"), item("invalid")], BatchMode::BestEffort)
        .unwrap();
    assert_eq!(property(best.file(), "/body/p[1]", "spaceBefore"), "6pt");
    let changed = source
        .edit(|edit| {
            edit.set(
                "/body/p[2]",
                props! {litchi_ops::Key::wire("keepNext")=>true},
            )?;
            edit.set(
                query("p[keepNext=true]"),
                props! {litchi_ops::Key::wire("pageBreakBefore")=>true},
            )
        })
        .unwrap();
    assert_eq!(
        changed
            .file()
            .query("p[pageBreakBefore=true]")
            .unwrap()
            .count(),
        1
    );
    assert_eq!(
        property(changed.file(), "/body/p[2]", "pageBreakBefore"),
        "true"
    );
}

#[test]
fn layout_respects_protection_and_preserves_origin_for_atomic_save() {
    let input = br"{\rtf1\ansi\readprot\enforceprot1 First}";
    let protected = open_bytes(input.as_slice()).unwrap();
    let noop = protected
        .set(
            "/body/p[1]",
            props! {litchi_ops::Key::wire("keepNext")=>false},
        )
        .unwrap();
    assert_eq!(noop.to_bytes().unwrap(), input);
    assert_eq!(
        protected
            .set(
                "/body/p[1]",
                props! {litchi_ops::Key::wire("keepNext")=>true}
            )
            .unwrap_err()
            .code(),
        Code::DocumentProtected
    );
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("layout.rtf");
    std::fs::write(&path, INPUT).unwrap();
    litchi_ops::open(&path)
        .unwrap()
        .set("/body/p[2]", all_props())
        .unwrap()
        .save()
        .unwrap();
    assert_eq!(
        property(
            &litchi_ops::open(&path).unwrap(),
            "/body/p[2]",
            "spaceAfter"
        ),
        "3pt"
    );
    assert_eq!(std::fs::read_dir(dir.path()).unwrap().count(), 1);
}

#[test]
fn direct_pagination_overrides_style_and_numbering_in_either_order() {
    use litchi_ops::Key;
    const FIRST: &str = "/body/p[1]";
    let raw = br"{\rtf1\ansi{\stylesheet{\s0 Normal;}{\s1\keep\keepn\pagebb\widctlpar Heading;}}\pard First\par\pard\s1 Second\par}";
    let source = open_bytes(raw.as_slice()).unwrap();
    let flags = ["keepNext", "keepLines", "pageBreakBefore", "widowControl"];
    let all = |on| {
        flags
            .into_iter()
            .fold(Props::new(), |props, key| props.with(Key::wire(key), on))
    };
    let check = |file: &File, on: bool| {
        for key in flags {
            assert_eq!(property(file, FIRST, key), on.to_string(), "{key}");
            // Word reads the direct controls of the paragraph, even if
            // the style declaration has different values.
            assert_eq!(property(file, "/body/p[2]", key), "false");
        }
    };
    let styled = source
        .set(FIRST, props! {Key::wire("style") => "Heading"})
        .unwrap();
    check(&styled, true);
    for style_first in [false, true] {
        let mut props = if style_first {
            Props::new().with(Key::wire("style"), "Heading")
        } else {
            Props::new()
        };
        for key in flags {
            props = props.with(Key::wire(key), false);
        }
        if !style_first {
            props = props.with(Key::wire("style"), "Heading");
        }
        check(&source.set(FIRST, props).unwrap(), false);
    }
    let list = styled
        .set(
            FIRST,
            props! {Key::wire("listStyle")=>"ordered",Key::wire("outlineLvl")=>1},
        )
        .unwrap();
    let off = list.set(FIRST, all(false)).unwrap();
    check(&off, false);
    assert_eq!(
        off.set(FIRST, all(false)).unwrap().to_bytes().unwrap(),
        off.to_bytes().unwrap()
    );
    let actions = [true, false, true].map(|on| {
        let mut item = BatchItem::new("set");
        item.path = Some(FIRST.into());
        item.props = Some(all(on));
        item
    });
    let batch = off.batch(&actions, BatchMode::Atomic).unwrap();
    check(batch.file(), true);
    assert_eq!(
        batch
            .patch()
            .inverse()
            .apply(batch.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        off.to_bytes().unwrap()
    );
    let blank = litchi_ops::create(litchi_core::FileFormat::Rtf).unwrap();
    let dump = batch.file().dump().unwrap();
    let replay = blank.batch(dump.into_items(), BatchMode::Atomic).unwrap();
    for file in [batch.file(), replay.file()] {
        check(file, true);
        assert_eq!(property(file, FIRST, "listStyle"), "ordered");
        assert_eq!(property(file, FIRST, "outlineLvl"), "1");
    }
}

#[test]
fn oversized_paragraph_dumps_replay_the_body_text_with_a_warning() {
    let blank = litchi_ops::create(litchi_core::FileFormat::Rtf).unwrap();
    for text in [
        "a".repeat(litchi_rtf::SourceLimits::DEFAULT_MAX_EVENTS),
        r"\pard\keepn abc\par ".repeat(SemanticLimits::default().max_operations() / 2),
    ] {
        let input = format!(r"{{\rtf1\ansi {text}}}");
        let original = open_bytes(input.as_bytes()).unwrap();
        let dump = original.dump().unwrap();
        assert_eq!(dump.warnings().len(), 1);
        let replay = blank.batch(dump.into_items(), BatchMode::Atomic).unwrap();
        assert_eq!(original.text().unwrap(), replay.file().text().unwrap());
    }
}

#[test]
fn oversized_plain_text_stops_on_a_character_boundary_and_warns() {
    let budget = SemanticLimits::default().max_staged_bytes()
        - std::mem::size_of::<litchi_rtf::edit::ParagraphTextReplacement>();
    let input = format!(r"{{\rtf1\ansi A\par {}\u8364?}}", "b".repeat(budget - 3));
    let original = open_bytes(input.as_bytes()).unwrap();
    let dump = original.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("omitting the rest"))
    );
    let blank = litchi_ops::create(litchi_core::FileFormat::Rtf).unwrap();
    let replay = blank.batch(dump.into_items(), BatchMode::Atomic).unwrap();
    let text = replay.file().text().unwrap();
    assert_eq!(text.len(), budget - 1);
    assert!(text.starts_with("A\nb"));
}
