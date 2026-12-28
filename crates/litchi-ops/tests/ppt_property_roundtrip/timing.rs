//! The Office fixture has three effects, one per body paragraph.
use super::{TEXT, open, set};
use litchi_ops::{BatchItem, File, Key, NewNode, Placement, Props};
pub(super) const BODY: &str = "/slide[2]/shape[2]";
const FIRST: &str = "/slide[2]/shape[2]/paragraph[1]";

pub(super) fn ranges(file: &File) -> Vec<(u32, u32)> {
    let package = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let pres = package.presentation().unwrap();
    let slide = pres.slide_at(1).unwrap().unwrap();
    // Inspect the live slide. Prior revisions remain in the compound file.
    let word = |bytes: &[u8]| u32::from_le_bytes(bytes.try_into().unwrap());
    slide
        .record()
        .data
        .as_slice()
        .windows(28)
        .filter(|r| {
            r[..8] == [0, 0, 0xfb, 0x2a, 20, 0, 0, 0]
                && word(&r[8..12]) == 2
                && word(&r[16..20]) == 5122
        })
        .map(|r| (word(&r[20..24]), word(&r[24..28])))
        .collect()
}

#[test]
fn inserted_text_preserves_the_original_animation_targets() {
    let source = open(TEXT);
    let original = [(0, 21), (21, 42), (42, 60)];
    assert_eq!(ranges(&source), original);
    for (at, text, expected) in [
        (Placement::Start, "Prefix", [(7, 28), (28, 49), (49, 67)]),
        (
            Placement::after(FIRST).unwrap(),
            "😀",
            [(0, 21), (24, 45), (45, 63)],
        ),
        (Placement::End, "Last", original),
    ] {
        let change = source
            .edit(|tx| {
                tx.add(
                    BODY,
                    NewNode::wire("paragraph")
                        .prop(Key::wire("text"), text)
                        .at(at),
                )
            })
            .unwrap();
        assert_eq!(ranges(change.file()), expected);
        assert!(
            change
                .patch()
                .inverse()
                .apply(change.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == source.to_bytes().unwrap()
        );
    }
}

#[test]
fn changed_paragraph_lengths_move_the_corresponding_effects() {
    let source = open(TEXT);
    let shorter = set(&source, FIRST, &["text=Short"]);
    assert_eq!(ranges(&shorter), [(0, 6), (6, 27), (27, 45)]);
    // The shortest script preserves an e in One.
    let split = set(&source, FIRST, &["text=One\nTwo"]);
    assert_eq!(ranges(&split), [(0, 4), (8, 29), (29, 47)]);
    let other = set(
        &source,
        "/slide[2]/shape[1]/paragraph[1]",
        &["text=Another title"],
    );
    assert_eq!(ranges(&other), ranges(&source));
}

#[test]
fn find_across_animated_paragraphs_keeps_the_intermediate_boundaries() {
    let source = open(TEXT);
    let mut item = BatchItem::new("set");
    item.path = Some(BODY.into());
    item.props = Some(Props::from_wire([("find", "bullet"), ("replace", "😀")]));
    let result = source.apply(&item).unwrap();
    assert_eq!(result.value().matched(), Some(3));
    assert_eq!(ranges(result.file()), [(0, 17), (17, 34), (34, 48)]);
}

#[test]
fn moving_or_removing_text_keeps_each_surviving_target() {
    let source = open(TEXT);
    let moved = set(
        &source,
        BODY,
        &["text=Third bullet: tea\rSecond bullet: pears\rFirst bullet: apples"],
    );
    assert_eq!(ranges(&moved), [(39, 60), (18, 39), (0, 18)]);
    let restored = set(
        &moved,
        BODY,
        &["text=First bullet: apples\rSecond bullet: pears\rThird bullet: tea"],
    );
    assert_eq!(ranges(&restored), ranges(&source));
    let prefixed = source
        .add(
            BODY,
            NewNode::wire("p")
                .at(Placement::Start)
                .prop(Key::wire("text"), "Prefix"),
        )
        .unwrap()
        .file;
    let without = set(
        &prefixed,
        BODY,
        &["text=First bullet: apples\rSecond bullet: pears\rThird bullet: tea"],
    );
    assert_eq!(ranges(&without), ranges(&source));
}

#[test]
fn replacing_the_body_keeps_only_effects_with_surviving_marks_or_text() {
    let source = open(TEXT);
    for (value, expected) in [
        ("text=甲", &[(0, 2)][..]),
        ("text=甲\r乙", &[(0, 2), (2, 4)]),
        ("text=甲\r乙\r丙", &[(0, 2), (2, 4), (4, 6)]),
    ] {
        assert_eq!(ranges(&set(&source, BODY, &[value])), expected, "{value}");
    }
}

#[test]
fn deleting_a_paragraph_removes_only_its_lost_effect() {
    let source = open(TEXT);
    let result = set(
        &source,
        BODY,
        &["TeXt=Second bullet: pears\rThird bullet: tea"],
    );
    assert_eq!(ranges(&result), [(0, 21), (21, 39)]);
}

#[test]
fn the_implicit_last_mark_moves_with_a_run() {
    let source = open(TEXT);
    let added = source
        .add(FIRST, NewNode::wire("run").prop(Key::wire("text"), "⚙"))
        .unwrap();
    assert_eq!(ranges(&added.file), [(0, 22), (22, 43), (43, 61)]);
    let updated = set(
        &source,
        "/slide[2]/shape[2]/paragraph[3]/run[1]",
        &["text=Last"],
    );
    assert_eq!(ranges(&updated), [(0, 21), (21, 42), (42, 47)]);
}

#[test]
fn removing_an_unanimated_suffix_restores_the_implicit_mark() {
    let source = open(TEXT);
    let extended = source
        .add(
            BODY,
            NewNode::wire("p").prop(Key::wire("text"), "Unanimated"),
        )
        .unwrap()
        .file;
    let restored = set(
        &extended,
        BODY,
        &["text=First bullet: apples\rSecond bullet: pears\rThird bullet: tea"],
    );
    assert_eq!(ranges(&restored), ranges(&source));
}

#[test]
fn repeated_effects_on_local_text_keep_the_legacy_build() {
    let source = open("poi/test-data/slideshow/45543.ppt");
    let after = source
        .add(
            "/slide[1]/shape[2]",
            NewNode::wire("paragraph")
                .at(Placement::Start)
                .prop(Key::wire("text"), "Prefix"),
        )
        .unwrap()
        .file;
    let inspect = |file: &File, start: u32, end: u32| {
        let pkg = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let reader = pkg.presentation().unwrap();
        let slide = reader.slide_at(0).unwrap().unwrap();
        let expected: Vec<_> = [2u32, 1, 1028, start, end]
            .into_iter()
            .flat_map(u32::to_le_bytes)
            .collect();
        assert_eq!(
            slide
                .record()
                .data
                .as_slice()
                .windows(20)
                .filter(|b| *b == expected)
                .count(),
            3
        );
        litchi_ppt::animation::Hash10::from_animations(slide.animations().unwrap()).unwrap()
    };
    assert_eq!(inspect(&source, 2, 6), inspect(&after, 9, 13));
    // Two empty paragraphs precede the only nonempty paragraph in this
    // placeholder. Replacing the body keeps its three effects.
    let filled = set(&source, "/slide[1]/shape[2]", &["text=Filled"]);
    assert_eq!(inspect(&source, 2, 6), inspect(&filled, 0, 7));
}

/// Change only the first timing target in the Office fixture.
fn word_effect() -> File {
    let mut bytes = open(TEXT).to_bytes().unwrap().to_vec();
    let target: Vec<_> = [2u32, 1, 5122, 0, 21]
        .into_iter()
        .flat_map(u32::to_le_bytes)
        .collect();
    let pos = bytes
        .windows(target.len())
        .position(|w| w == target)
        .unwrap();
    bytes[pos + 12..pos + 16].copy_from_slice(&6u32.to_le_bytes());
    bytes[pos + 16..pos + 20].copy_from_slice(&12u32.to_le_bytes());
    let file = litchi_ops::open_bytes(bytes).unwrap();
    assert_eq!(ranges(&file)[0], (6, 12));
    file
}

#[test]
fn changes_on_both_sides_keep_the_effect_on_the_same_word() {
    let source = word_effect();
    for (replacement, expected) in [("S", (6, 12)), ("ss", (7, 13)), ("😀😀", (9, 15))] {
        let mut item = BatchItem::new("set");
        item.path = Some(FIRST.into());
        item.props = Some(Props::from_wire([("find", "s"), ("replace", replacement)]));
        let result = source.apply(&item).unwrap();
        assert_eq!(result.value().matched(), Some(2));
        assert_eq!(ranges(result.file())[0], expected);
    }
}

#[test]
fn a_direct_paragraph_edit_keeps_an_interior_effect() {
    let source = word_effect();
    let kept = set(&source, FIRST, &["text=First! bullet: plum"]);
    assert_eq!(ranges(&kept)[0], (7, 13));
    let replaced = set(&source, FIRST, &["text=A sentence"]);
    assert_eq!(ranges(&replaced), [(3, 6), (11, 32), (32, 50)]);
}

#[test]
fn a_replacement_can_itself_contain_the_animated_word() {
    let source = targeted("xbulletx", [(1, 7); 3]);
    assert_eq!(ranges(&source)[0], (1, 7));
    let mut item = BatchItem::new("set");
    item.path = Some(FIRST.into());
    item.props = Some(Props::from_wire([("find", "x"), ("replace", "bullet")]));
    let result = source.apply(&item).unwrap();
    assert_eq!(result.value().matched(), Some(2));
    assert_eq!(ranges(result.file())[0], (6, 12));
}

/// Give each of the Office fixture's three effects a separate text range.
fn targeted(text: &str, spans: [(u32, u32); 3]) -> File {
    // Keep the original third bullet intact until all three effects
    // have moved to the test text. Then remove the unused suffix.
    let seed = retarget(&open(TEXT), [(42, 60); 3]);
    let file = set(&seed, BODY, &[&format!("text={text}\rThird bullet: tea")]);
    let file = set(&retarget(&file, spans), BODY, &[&format!("text={text}")]);
    assert_eq!(ranges(&file), spans);
    file
}

pub(super) fn retarget(file: &File, spans: [(u32, u32); 3]) -> File {
    let mut bytes = file.to_bytes().unwrap().to_vec();
    let header = [
        0, 0, 0xfb, 0x2a, 20, 0, 0, 0, 2, 0, 0, 0, 1, 0, 0, 0, 2, 20, 0, 0,
    ];
    let mut limit = bytes.len();
    for (a, b) in spans.into_iter().rev() {
        let off = bytes[..limit]
            .windows(header.len())
            .rposition(|w| w == header)
            .unwrap();
        bytes[off + 20..off + 24].copy_from_slice(&a.to_le_bytes());
        bytes[off + 24..off + 28].copy_from_slice(&b.to_le_bytes());
        limit = off;
    }
    let result = litchi_ops::open_bytes(bytes).unwrap();
    assert_eq!(ranges(&result), spans);
    result
}

fn replace_and_check(source: &File, find: &str, replace: &str, expected: &[(u32, u32)]) {
    let mut item = BatchItem::new("set");
    item.path = Some(BODY.into());
    item.props = Some(Props::from_wire([("find", find), ("replace", replace)]));
    let outcome = source.apply(&item).unwrap();
    assert_eq!(ranges(outcome.file()), expected);
    let package = litchi_ppt::Package::from_bytes(&outcome.file().to_bytes().unwrap()).unwrap();
    let view = package.presentation().unwrap();
    let slide = view.slide_at(1).unwrap().unwrap();
    let timing = slide.animation_extension().unwrap().unwrap();
    assert_eq!(timing.time_node.is_some(), !expected.is_empty());
    if let Some(root) = &timing.time_node {
        // Each word in this fixture has one behaviour under the same
        // click group. Removing its target must remove its group too.
        let effects = &root.children[0].children[0].children[0].children;
        assert_eq!(effects.len(), expected.len());
        assert!(effects.iter().all(|e| e.children[0].behavior.is_some()));
    }
    let undo = outcome.patch().inverse().apply(outcome.file()).unwrap();
    assert!(undo.to_bytes().unwrap() == source.to_bytes().unwrap());
}

#[test]
fn a_matched_paragraph_cannot_move_onto_an_equal_neighbour() {
    let source = targeted("red x\rred xx\rred xxx", [(6, 9), (6, 9), (13, 16)]);
    replace_and_check(&source, "x", "xx", &[(7, 10), (7, 10), (16, 19)]);
}

#[test]
fn deleting_a_match_removes_only_the_effect_that_lost_its_text() {
    let source = targeted("left red / red tail", [(5, 8), (11, 14), (15, 19)]);
    replace_and_check(&source, " / red", "", &[(5, 8), (9, 13)]);
    replace_and_check(&source, " / red", "🍊", &[(5, 8), (11, 15)]);
}

#[test]
fn deleting_every_timed_word_does_not_leave_empty_effects() {
    let source = targeted("a a a", [(0, 1), (2, 3), (4, 5)]);
    replace_and_check(&source, "a", "", &[]);
    let source = targeted("left red / red tail", [(5, 8), (11, 14), (15, 19)]);
    replace_and_check(&source, "red", "", &[(9, 13)]);
    replace_and_check(&source, "red", "🦊", &[(13, 17)]);
}

#[test]
fn shared_prefix_precedes_paragraph_matching() {
    let source = word_effect();
    for (path, expected) in [(FIRST, (6, 16)), (BODY, (6, 7))] {
        let changed = set(&source, path, &["text=First big bullet: plum"]);
        assert_eq!(ranges(&changed)[0], expected);
    }
}

#[test]
fn a_chinese_range_keeps_its_characters_beside_an_unchanged_word() {
    let source = targeted("今天很开心 结束", [(3, 5); 3]);
    for path in [BODY, FIRST, "/slide[2]/shape[2]/paragraph[1]/run[1]"] {
        let result = set(&source, path, &["text=明天很开心 结束"]);
        assert_eq!(ranges(&result), [(3, 5); 3], "{path}");
    }
}

#[test]
fn an_erased_word_loses_its_effect_in_every_text_path() {
    let source = targeted("left red / red tail", [(5, 8), (11, 14), (15, 19)]);
    for path in [BODY, FIRST, "/slide[2]/shape[2]/paragraph[1]/run[1]"] {
        let mut request = BatchItem::new("set");
        request.path = Some(path.into());
        request.props = Some(Props::from_wire([("text", "left red tail")]));
        for mode in [
            litchi_ops::batch::BatchMode::Atomic,
            litchi_ops::batch::BatchMode::BestEffort,
        ] {
            let outcome = source.batch([&request], mode).unwrap();
            assert_eq!(ranges(outcome.file()), [(5, 8), (9, 13)], "{path}");
            let undo = outcome.patch().inverse().apply(outcome.file()).unwrap();
            assert!(undo.to_bytes().unwrap() == source.to_bytes().unwrap());
        }
    }
    let lost = targeted("alpha beta gamma", [(6, 10); 3]);
    assert!(ranges(&set(&lost, FIRST, &["text=alpha gamma"])).is_empty());
}

#[test]
fn clearing_visible_text_drops_the_effect_even_when_the_mark_remains() {
    let source = open(TEXT);
    // PowerPoint keeps these two effects after deleting the first
    // paragraph's characters without deleting its mark.
    let surviving = [(1, 22), (22, 40)];
    replace_and_check(&source, "First bullet: apples", "", &surviving);
    for path in [FIRST, "/slide[2]/shape[2]/paragraph[1]/run[1]"] {
        assert_eq!(ranges(&set(&source, path, &["text="])), surviving);
    }
    let same = set(&source, BODY, &["text=gone\rgone\rgone"]);
    replace_and_check(&same, "gone", "", &[]);
    assert!(ranges(&set(&source, BODY, &["text="])).is_empty());
}

#[test]
fn a_preexisting_empty_effect_survives_an_edit_of_another_paragraph() {
    let source = targeted(
        "\rFirst bullet: apples\rSecond bullet: pears\rThird bullet: tea",
        [(0, 1), (1, 22), (22, 43)],
    );
    replace_and_check(&source, "First bullet: apples", "", &[(0, 1), (2, 23)]);
}

#[test]
fn splitting_before_an_animated_word_and_joining_again_keeps_the_range() {
    let source = targeted(
        "First bullet: apples\rSecond bullet: pears\rThird bullet: tea",
        [(14, 21), (21, 42), (42, 60)],
    );
    let split = set(&source, FIRST, &["text=First bullet:\napples"]);
    assert_eq!(ranges(&split), ranges(&source));
    let joined = set(
        &split,
        BODY,
        &["text=First bullet: apples\rSecond bullet: pears\rThird bullet: tea"],
    );
    assert_eq!(ranges(&joined), ranges(&source));
}

#[test]
fn a_cross_paragraph_effect_retains_the_surviving_middle() {
    let source = targeted("XQ\rй\rQ🌵", [(1, 6), (0, 1), (6, 8)]);
    let expected = [(2, 4), (0, 1), (4, 6)];
    replace_and_check(&source, "Q", "", &expected);
    assert_eq!(ranges(&set(&source, BODY, &["text=X\rй\r🌵"])), expected);
}

#[test]
fn the_paragraph_mark_distinguishes_a_full_effect_from_all_its_words() {
    let source = open(TEXT);
    let words = retarget(&source, [(0, 20), (21, 42), (42, 60)]);
    let expected = [(0, 3), (3, 24), (24, 42)];
    for (file, spans) in [(&source, &expected[..]), (&words, &expected[1..])] {
        replace_and_check(file, "First bullet: apples", "海星", spans);
        assert_eq!(ranges(&set(file, FIRST, &["text=海星"])), spans);
    }
}

#[test]
fn all_edited_bullet_orders_follow_the_character_or_paragraph_script() {
    let source = open(TEXT);
    for order in [
        [0, 1, 2],
        [0, 2, 1],
        [1, 0, 2],
        [1, 2, 0],
        [2, 0, 1],
        [2, 1, 0],
    ] {
        for mask in 0..8 {
            let bullets = [
                "First bullet: apples",
                "Second bullet: pears",
                "Third bullet: tea",
            ];
            let lines = order.map(|i| {
                format!(
                    "{}{}",
                    bullets[i],
                    if mask & (1 << i) == 0 { "" } else { "!" }
                )
            });
            let mut at = 0;
            let mut expected = [(0, 0); 3];
            for (i, line) in order.into_iter().zip(&lines) {
                let end = at + line.encode_utf16().count() as u32 + 1;
                expected[i] = (at, end);
                at = end;
            }
            let edited = set(&source, BODY, &[&format!("text={}", lines.join("\r"))]);
            // A rotation needs only a deletion and insertion. The short
            // script takes precedence and does not align the removed line.
            let expected = match order {
                [1, 2, 0] => &expected[1..],
                [2, 0, 1] => &expected[..2],
                _ => &expected[..],
            };
            assert_eq!(ranges(&edited), expected, "{lines:?}");
        }
    }
}

#[test]
fn long_direct_edits_and_exact_matches_keep_the_same_three_words() {
    let mut tokens: Vec<_> = (0..512).map(|i| format!("w{i:03}")).collect();
    tokens[10] = "amber".into();
    tokens[256] = "开心".into();
    tokens[502] = "cobalt".into();
    let old = format!("Q {} Q", tokens.join(" "));
    let edited = old.replace('Q', "ABCDE");
    let mut before = [(52, 57), (1283, 1285), (2511, 2517)];
    let mut after = [(56, 61), (1287, 1289), (2515, 2521)];
    for _ in 0..2 {
        let source = targeted(&old, before);
        replace_and_check(&source, "Q", "ABCDE", &after);
        for path in [FIRST, BODY] {
            let direct = set(&source, path, &[&format!("text={edited}")]);
            assert_eq!(ranges(&direct), after);
        }
        before.reverse();
        after.reverse();
    }
}

#[test]
fn removed_effects_warn_on_the_responsible_command_in_all_modes() {
    use litchi_ops::batch::{BatchMode, ItemResult, Options, Unsupported};
    let source = open(TEXT);
    let op = |path: &'static str, fields: Vec<(&'static str, &'static str)>| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire(fields));
        item
    };
    let before = op("/slide[2]/shape[1]", vec![("x", "2cm")]);
    let next = op(BODY, vec![("y", "3cm")]);
    for request in [
        op(
            BODY,
            vec![("text", "Second bullet: pears\rThird bullet: tea")],
        ),
        op(FIRST, vec![("text", "")]),
        op("/slide[2]/shape[2]/paragraph[1]/run[1]", vec![("text", "")]),
        op(
            BODY,
            vec![("find", "First bullet: apples"), ("replace", "")],
        ),
    ] {
        let check = |warnings: &[litchi_ops::Error], item| {
            assert_eq!(warnings.len(), 1);
            assert_eq!(warnings[0].item(), Some(item));
            let message = warnings[0].message();
            for part in ["slide 2", "shape 5122", "First bullet: apples"] {
                assert!(message.contains(part), "{message}");
            }
        };
        let single = source.apply(&request).unwrap();
        check(&single.value().warnings, 0);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            for options in [
                Options::new(),
                Options::new().unsupported(Unsupported::Warn),
            ] {
                let result = source
                    .batch_with([&before, &request, &next], &options.mode(mode))
                    .unwrap();
                for (i, entry) in result.value().iter().enumerate() {
                    let ItemResult::Applied(applied) = entry else {
                        panic!("expected success")
                    };
                    if i == 1 {
                        check(&applied.warnings, i)
                    } else {
                        assert!(applied.warnings.is_empty());
                    }
                }
                let undo = result.patch().inverse().apply(result.file()).unwrap();
                assert!(undo.to_bytes().unwrap() == source.to_bytes().unwrap());
            }
        }
    }
}

#[test]
fn one_warning_per_effect_with_a_bounded_unicode_sample() {
    let word = "🦊".repeat(100);
    let file = targeted(&word, [(0, 200); 3]);
    let mut item = BatchItem::new("set");
    item.path = Some(BODY.into());
    item.props = Some(Props::from_wire([("text", "abc")]));
    let result = file.apply(item).unwrap();
    assert!(ranges(result.file()).is_empty());
    let warnings = &result.value().warnings;
    assert_eq!(warnings.len(), 3);
    for warning in warnings {
        assert!(warning.message().contains("🦊…"));
        assert!(!warning.message().contains(&word));
    }
}

#[test]
fn skipped_assignments_and_lost_effects_have_independent_warnings() {
    use litchi_ops::batch::{BatchMode, ItemResult, Options, Unsupported};
    let source = open(TEXT);
    let mut request = BatchItem::new("set");
    request.path = Some(BODY.into());
    request.props = Some(Props::from_wire([
        ("TeXt", "Second bullet: pears\rThird bullet: tea"),
        ("UnknownEffectKey", "ignored"),
    ]));
    let check = |warnings: &[litchi_ops::Error]| {
        assert_eq!(warnings.len(), 2, "{warnings:?}");
        assert_eq!(warnings[0].property_wire(), Some("UnknownEffectKey"));
        assert!(warnings[1].message().contains("First bullet: apples"));
    };
    let warn = Options::new().unsupported(Unsupported::Warn);
    check(&source.apply_with(&request, &warn).unwrap().value().warnings);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let changed = source.batch_with([&request], &warn.mode(mode)).unwrap();
        let ItemResult::Applied(applied) = &changed.value()[0] else {
            panic!("failed edit")
        };
        check(&applied.warnings);
        assert_eq!(ranges(changed.file()), [(0, 21), (21, 39)]);
    }
}
