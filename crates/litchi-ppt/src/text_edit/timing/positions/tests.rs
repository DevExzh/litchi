use std::ops::Range;

fn follow(old: &[u16], new: &[u16], ranges: &[(usize, usize)]) -> Vec<Option<(usize, usize)>> {
    super::follow_matches(old, new, ranges, &[]).unwrap_or_else(|| vec![None; ranges.len()])
}

fn units(parts: &[&str]) -> Vec<u16> {
    parts.join("\r").encode_utf16().collect()
}

fn moved(old: &[&str], new: &[&str], timed: &[usize]) -> Vec<Option<usize>> {
    let spans = |list: &[&str]| {
        let mut at = 0;
        list.iter()
            .map(|s| {
                let start = at;
                at += s.encode_utf16().count() + 1;
                (start, at)
            })
            .collect::<Vec<_>>()
    };
    let (before, after) = (spans(old), spans(new));
    let targets = timed.iter().map(|&i| before[i]).collect::<Vec<_>>();
    follow(&units(old), &units(new), &targets)
        .into_iter()
        .map(|r| r.and_then(|pair| after.iter().position(|&span| span == pair)))
        .collect()
}

// Exercise paragraph pairing independently. A short character script
// can instead represent a move as a deletion and an insertion.
fn paired(old: &[&str], new: &[&str]) -> Vec<Option<usize>> {
    let (mut x, mut y) = (units(old), units(new));
    x.push(13);
    y.push(13);
    let mut result = vec![None; old.len()];
    for (a, b) in super::pairs::paragraphs(&x, &y) {
        let index = |s: &[u16]| s.iter().filter(|&&c| c == 13).count();
        result[index(&x[..a.start])] = Some(index(&y[..b.start]));
    }
    result
}

fn all(old: &[&str], new: &[&str]) -> Vec<Option<usize>> {
    moved(old, new, &(0..old.len()).collect::<Vec<_>>())
}

#[test]
fn separate_insertions_and_removals_keep_every_survivor() {
    let base = ["apples", "pears", "tea"];
    for gaps in 1u8..16 {
        let mut body = Vec::new();
        for i in 0..4 {
            if gaps & (1 << i) != 0 {
                body.push(["W", "X", "Y", "Z"][i]);
            }
            body.extend(base.get(i));
        }
        let places: Vec<_> = base
            .iter()
            .map(|p| body.iter().position(|q| q == p))
            .collect();
        assert_eq!(all(&base, &body), places, "{body:?}");
        let timed: Vec<_> = places.iter().flatten().copied().collect();
        let back = moved(&body, &base, &timed);
        assert_eq!(back, [Some(0), Some(1), Some(2)], "{body:?}");
    }
}

#[test]
fn repeated_neighbours_do_not_stop_a_move() {
    let orders = [
        [0, 1, 2],
        [0, 2, 1],
        [1, 0, 2],
        [1, 2, 0],
        [2, 0, 1],
        [2, 1, 0],
    ];
    let base = ["apples", "pears", "tea"];
    for order in orders {
        for count in 0..4 {
            let mut old = base.to_vec();
            let mut new: Vec<_> = order.iter().map(|&i| base[i]).collect();
            old.extend(vec!["X"; count]);
            new.extend(vec!["X"; count]);
            for (i, place) in paired(&old, &new).into_iter().take(3).enumerate() {
                assert_eq!(new[place.unwrap()], base[i], "{new:?}");
            }
        }
    }
}

#[test]
fn equal_copies_keep_the_same_identity_regardless_of_which_one_is_timed() {
    let old = ["a", "a", "b"];
    let new = ["a", "b"];
    for indices in [&[0][..], &[1], &[0, 1], &[1, 0]] {
        let expected: Vec<_> = indices.iter().map(|&i| (i == 0).then_some(0)).collect();
        assert_eq!(moved(&old, &new, indices), expected);
    }
}

#[test]
fn only_surviving_characters_keep_a_partial_effect() {
    let old = units(&["x", "one two three"]);
    // "two"
    for (new, expected) in [("one two four", (6, 9)), ("the one two three", (10, 13))] {
        let text = units(&["x", new]);
        assert_eq!(follow(&old, &text, &[(6, 9)]), [Some(expected)], "{new}");
    }
    assert_eq!(
        follow(&old, &units(&["x", "one 2 three"]), &[(6, 9)]),
        [None]
    );
    // The shortest script keeps just the t from "two".
    assert_eq!(
        follow(&old, &units(&["x", "other"]), &[(6, 9)]),
        [Some((3, 4))]
    );
    // A range without the mark excludes new text at the boundary.
    let longer = units(&["x", "one two three four"]);
    assert_eq!(follow(&old, &longer, &[(2, 15)]), [Some((2, 15))]);
}

#[test]
fn a_range_over_paragraphs_keeps_its_ends_in_sequence() {
    let old = units(&["a", "b", "c"]);
    let ends = [(0, 4)];
    assert_eq!(
        follow(&old, &units(&["a", "new", "b", "c"]), &ends),
        [Some((0, 8))]
    );
    assert_eq!(
        follow(&old, &units(&["b", "a", "c"]), &ends),
        [Some((0, 4))]
    );
    assert_eq!(
        follow(&old, &units(&["x", "a", "b", "c"]), &[(3, 3)]),
        [None]
    );
    assert_eq!(follow(&old, &old, &[(4, 7)]), [None]);
}

/// A small generator with a fixed sequence.
struct Random(u64);

impl Random {
    fn below(&mut self, range: Range<usize>) -> usize {
        self.0 ^= self.0 << 13;
        self.0 ^= self.0 >> 7;
        self.0 ^= self.0 << 17;
        range.start + (self.0 % range.len() as u64) as usize
    }
}

#[test]
fn random_edits_of_unique_words_follow_the_text() {
    let mut rng = Random(0x9e37_79b9_7f4a_7c15);
    for _ in 0..5_000 {
        let names: Vec<_> = (0..20).map(|i| format!("text{i}")).collect();
        let count = rng.below(1..8);
        let old: Vec<&str> = names[..count].iter().map(String::as_str).collect();
        let mut new = old.clone();
        let mut fresh = 10;
        for _ in 0..rng.below(1..5) {
            let at = rng.below(0..new.len());
            match rng.below(0..5) {
                0 => {
                    new.insert(at, &names[fresh]);
                    fresh += 1;
                },
                1 if new.len() > 1 => {
                    new.remove(at);
                },
                2 => {
                    let part = new.remove(at);
                    let to = rng.below(0..new.len() + 1);
                    new.insert(to, part);
                },
                3 => new.insert(at, "repeated"),
                _ => {
                    new[at] = &names[fresh];
                    fresh += 1;
                },
            }
        }
        for (i, place) in paired(&old, &new).into_iter().enumerate() {
            let survivor = new.iter().position(|p| *p == old[i]);
            assert!(survivor.is_none() || survivor == place, "{old:?} {new:?}");
        }
    }
}

#[test]
fn a_local_edit_only_changes_its_own_middle() {
    let mut rng = Random(7);
    let words = ["a", "b", "c", ""];
    for _ in 0..2000 {
        let old: Vec<&str> = (0..rng.below(2..7))
            .map(|_| words[rng.below(0..4)])
            .collect();
        let at = rng.below(0..old.len());
        let mut new = old.clone();
        new[at] = "changed";
        let timed: Vec<_> = (0..old.len())
            .filter(|&i| i != at && !old[i].is_empty())
            .collect();
        let destinations = moved(&old, &new, &timed);
        for (i, j) in timed.iter().zip(destinations) {
            assert_eq!(j, Some(*i), "{old:?} {new:?}");
        }
    }
}

#[test]
fn a_long_replacement_keeps_only_the_paragraph_marks() {
    let from = "abc\r".repeat(20_000);
    let to = "def\r".repeat(9_000);
    let moved = follow(
        &units(&[&from]),
        &units(&[&to]),
        &[(100, 103), (70_000, 70_003), (100, 104)],
    );
    assert_eq!(moved, [None, None, Some((100, 104))]);
}

#[test]
fn a_changed_word_does_not_take_an_unchanged_neighbours_position() {
    let old = units(&["one two and two"]);
    let new = units(&["one six and two"]);
    assert_eq!(
        follow(&old, &new, &[(4, 7), (12, 15)]),
        [None, Some((12, 15))]
    );
}

#[test]
fn exact_matches_distinguish_the_middle_copy_from_a_shortest_script() {
    let before = units(&["xbulletx"]);
    let after = units(&["bulletbulletbullet"]);
    assert_eq!(follow(&before, &after, &[(1, 7)]), [Some((0, 6))]);
    let matches = [(0, 1, 6), (7, 8, 18)];
    assert_eq!(
        super::follow_matches(&before, &after, &[(1, 7)], &matches).unwrap(),
        [Some((6, 12))]
    );
}

#[test]
fn exact_positions_follow_matches_even_when_paragraphs_become_equal() {
    let old = units(&["red x", "red xx", "red xxx"]);
    let new = units(&["red xx", "red xxxx", "red xxxxxx"]);
    let edits = [
        (4, 5, 6),
        (10, 11, 13),
        (11, 12, 15),
        (17, 18, 22),
        (18, 19, 24),
        (19, 20, 26),
    ];
    assert_eq!(
        super::follow_matches(&old, &new, &[(6, 9), (6, 9), (13, 16)], &edits).unwrap(),
        [Some((7, 10)), Some((7, 10)), Some((16, 19))]
    );
}

#[test]
fn edits_follow_the_same_marked_character_model() {
    let mut rng = Random(0x751b_b813_ffa0);
    for _ in 0..500 {
        let replacement = ["", "🍏", "🌱", "测试"][rng.below(0..4)];
        let (mut old, mut new) = (Vec::new(), Vec::new());
        let mut edits = Vec::new();
        let mut ranges = Vec::new();
        let mut expected = Vec::new();
        // Every surviving character has its own mark. The fixed flanks
        // make each sampled range a strict part of the paragraph.
        for _ in 0..rng.below(1..5) {
            old.extend([13, 13, 65]);
            new.extend([13, 13, 65]);
            let mut marks = Vec::new();
            for _ in 0..rng.below(3..16) {
                let token = ["今", "天", "心", "🦊", "今", "x"][rng.below(0..6)];
                let (start, out) = (old.len(), new.len());
                old.extend(token.encode_utf16());
                if token == "x" {
                    new.extend(replacement.encode_utf16());
                    edits.push((start, old.len(), new.len()));
                } else {
                    new.extend(token.encode_utf16());
                }
                marks.push((start, old.len(), (token != "x").then_some((out, new.len()))));
            }
            old.extend([90, 9]);
            new.extend([90, 9]);
            for _ in 0..10 {
                let a = rng.below(0..marks.len());
                let b = rng.below(a..marks.len());
                ranges.push((marks[a].0, marks[b].1));
                let mut kept = marks[a..=b].iter().filter_map(|m| m.2);
                expected.push(
                    kept.next()
                        .map(|first| (first.0, kept.next_back().unwrap_or(first).1)),
                );
            }
        }
        for matches in [edits.as_slice(), &[]] {
            assert_eq!(
                super::follow_matches(&old, &new, &ranges, matches).unwrap(),
                expected,
                "{:?} -> {:?} {matches:?}",
                String::from_utf16_lossy(&old),
                String::from_utf16_lossy(&new)
            );
        }
    }
}

#[test]
fn a_common_prefix_counts_even_when_it_ends_inside_a_word() {
    for (before, after, keep, expected) in [
        (
            "First bullet: apples",
            "First big bullet: plum",
            "bullet",
            Some((6, 16)),
        ),
        ("cat on mat", "candle cat on floor", "cat", Some((0, 10))),
        ("sun and red", "today red arrived", "red", Some((11, 17))),
        ("🦊 animal", "🦄 🦊 creature", "🦊", Some((3, 5))),
        ("茶杯 🍏", "茶壶 茶杯 🍎", "茶杯", Some((0, 5))),
        (
            "left cafe\u{301} right",
            "start cafe\u{301} end",
            "cafe\u{301}",
            Some((6, 11)),
        ),
        ("one 👩‍💻 here", "start 👩‍💻 there", "👩‍💻", Some((6, 11))),
        ("red finish", "finish red", "red", None),
    ] {
        let span = |s: &str| {
            let start = s.split_once(keep).unwrap().0.encode_utf16().count();
            (start, start + keep.encode_utf16().count())
        };
        assert_eq!(
            follow(&units(&[before]), &units(&[after]), &[span(before)]),
            [expected],
            "{before} -> {after}"
        );
    }
}

#[test]
fn a_marked_suffix_keeps_its_paragraph_mark() {
    let from = units(&["long suffix", "body"]);
    let to = units(&["🦊 suffix", "body"]);
    assert_eq!(
        follow(&from, &to, &[(5, 12), (11, 12)]),
        [Some((3, 10)), Some((9, 10))]
    );
}

#[test]
fn inserted_words_preserve_the_marks_on_every_original_word() {
    let mut rng = Random(0x43218e45c5a);
    let choices = ["red", "red", "字", "🦄", "cafe\u{301}", "👩‍💻", "tea"];
    let additions = ["new", "φ", "猫", "🦊", "XYZ"];
    for _ in 0..500 {
        let mut old = String::from("\r");
        let mut new = old.clone();
        let (mut spans, mut expected) = (Vec::new(), Vec::new());
        for _ in 0..rng.below(1..5) {
            if old.ends_with('\r') {
                old.push_str("• ");
                new.push_str("• ");
            }
            let word = choices[rng.below(0..choices.len())];
            if rng.below(0..2) == 0 {
                new.push_str(additions[rng.below(0..additions.len())]);
                new.push(' ');
            }
            let span = |s: &str| {
                let start = s.encode_utf16().count();
                (start, start + word.encode_utf16().count())
            };
            spans.push(span(&old));
            expected.push(Some(span(&new)));
            let gap = [" ", "  ", "\t", "\r", "\r\r"][rng.below(0..5)];
            for text in [&mut old, &mut new] {
                text.push_str(word);
                text.push_str(gap);
            }
        }
        old.push_str("\t\t");
        new.push_str("\t\t");
        let mapped = follow(&units(&[&old]), &units(&[&new]), &spans);
        assert_eq!(mapped, expected, "{old:?} -> {new:?}");
    }
}

#[test]
fn changes_inside_words_align_each_gap_in_unicode_characters() {
    for (old, new, span, expected) in [
        ("今天很开心 结束", "明天很开心 结束", (3, 5), (3, 5)),
        ("x bullet x test", "open bullet end test", (2, 8), (5, 11)),
        (
            "开始 今天真好 完",
            "新的开始 现在今天真好 完",
            (3, 5),
            (7, 9),
        ),
        ("一二三四五六", "七二八四九六", (1, 4), (1, 4)),
    ] {
        assert_eq!(
            follow(&units(&[old]), &units(&[new]), &[span]),
            [Some(expected)],
            "{old}"
        );
    }
}

#[test]
fn replacements_are_included_only_between_two_surviving_characters() {
    let old = units(&["A甲乙茶Z", "A甲乙茶Z"]);
    let new = units(&["A甲🦊茶Z", "A甲🦊茶Z"]);
    let edits = [(2, 3, 4), (8, 9, 11)];
    let spans = [
        (1, 3),
        (2, 4),
        (1, 4),
        (2, 3),
        (7, 9),
        (8, 10),
        (7, 10),
        (8, 9),
    ];
    let expected = [
        Some((1, 2)),
        Some((4, 5)),
        Some((1, 5)),
        None,
        Some((8, 9)),
        Some((11, 12)),
        Some((8, 12)),
        None,
    ];
    for matches in [&edits[..], &[]] {
        assert_eq!(
            super::follow_matches(&old, &new, &spans, matches).unwrap(),
            expected
        );
    }
}

#[test]
fn a_trailing_mark_alone_cannot_keep_an_erased_word_alive() {
    let old = units(&["head red"]);
    let new = units(&["head"]);
    for edits in [vec![], vec![(4, 8, 4)]] {
        assert_eq!(
            super::follow_matches(&old, &new, &[(5, 9), (0, 9)], &edits).unwrap(),
            [None, Some((0, 5))]
        );
    }
}

#[test]
fn long_edits_keep_ranges_in_both_effect_orders() {
    let a = format!("A{}开心{}B", "x".repeat(400), "y".repeat(400));
    let b = format!("C{}שלום{}D", "y".repeat(400), "z".repeat(400));
    let from = units(&[&a, &b, "terminal"]);
    let to = units(&[
        &a.replace('A', "Z").replace('B', "W"),
        &b.replace('C', "V").replace('D', "K"),
        "terminal",
    ]);
    let mut targets = [(401, 403), (1206, 1210), (1612, 1620)];
    for _ in 0..2 {
        assert_eq!(follow(&from, &to, &targets), targets.map(Some));
        targets.swap(0, 1);
    }
    let mut rng = Random(35);
    let middle = "好".repeat(1042);
    let from = units(&[&format!("A{middle}B")]);
    let to = units(&[&format!("X{middle}Y")]);
    let spans: Vec<_> = (0..100)
        .map(|_| {
            let start = rng.below(1..1043);
            (start, rng.below(start + 1..1044))
        })
        .collect();
    assert_eq!(
        follow(&from, &to, &spans),
        spans.into_iter().map(Some).collect::<Vec<_>>()
    );
}

#[test]
fn marked_characters_keep_their_span_through_splits_and_joins() {
    let mut rng = Random(0xd3a5_7207_0885);
    let words = ["今天", "茶", "𐐷", "🌵", "茶", "й", "ن"];
    for _ in 0..500 {
        let (mut old, mut new, mut marks) = (Vec::new(), Vec::new(), Vec::new());
        // Label the words so a one-word line cannot be confused with
        // another intact paragraph moving to the same destination.
        for index in 0..rng.below(3..18) {
            let label = 0x4e10 + index as u16;
            old.push(label);
            new.push(label);
            let word = words[rng.below(0..words.len())];
            for c in word.chars() {
                let (a, b) = (old.len(), new.len());
                let mut pair = [0; 2];
                let units = c.encode_utf16(&mut pair);
                old.extend_from_slice(units);
                new.extend_from_slice(units);
                marks.push((a, old.len(), b, new.len()));
            }
            let gap = [" ", "\r", "\u{2000}", "\t"];
            old.extend(gap[rng.below(0..4)].encode_utf16());
            new.extend(gap[rng.below(0..4)].encode_utf16());
        }
        // Each word survives in order. Only the separators between
        // the two marked endpoints can change the length of the span.
        let mut ranges = Vec::new();
        let mut expected = Vec::new();
        for _ in 0..12 {
            let a = rng.below(0..marks.len());
            let b = rng.below(a..marks.len());
            ranges.push((marks[a].0, marks[b].1));
            expected.push(Some((marks[a].2, marks[b].3)));
        }
        assert_eq!(follow(&old, &new, &ranges), expected, "{old:?} -> {new:?}");
    }
}

#[test]
fn an_effect_never_crosses_a_paragraph_reordered_into_its_middle() {
    let old = units(&[
        "First bullet: apples",
        "Second bullet: pears",
        "Third bullet: tea",
    ]);
    let new = units(&[
        "Third bullet: tea",
        "Second bullet: pears",
        "First bullet: apples",
    ]);
    assert_eq!(
        follow(&old, &new, &[(0, 21), (21, 42), (42, 60), (6, 12)]),
        [
            Some((39, 60)),
            Some((18, 39)),
            Some((0, 18)),
            Some((45, 51))
        ]
    );
    let old = units(&["a", "b", "c"]);
    let new = units(&["a", "c", "b"]);
    assert_eq!(
        follow(&old, &new, &[(0, 4), (1, 3)]),
        [Some((0, 2)), Some((1, 2))]
    );
}

#[test]
fn moved_paragraphs_isolate_the_edited_bullet_and_its_words() {
    let old = units(&[
        "First bullet: apples",
        "Second bullet: pears",
        "Third bullet: tea",
    ]);
    let new = units(&[
        "Third bullet: tea",
        "Edited second bullet: pears",
        "First bullet: apples",
    ]);
    assert_eq!(
        follow(&old, &new, &[(0, 21), (21, 42), (42, 60), (36, 41)]),
        [
            Some((46, 67)),
            Some((18, 46)),
            Some((0, 18)),
            Some((40, 45))
        ]
    );
}

#[test]
fn long_edits_match_the_exact_offsets_of_replacements() {
    let mut tokens: Vec<_> = (0..512).map(|i| format!("w{i:03}")).collect();
    let words = ["amber", "开心", "cobalt"];
    for (i, word) in [10, 256, 502].into_iter().zip(words) {
        tokens[i] = word.into();
    }
    let body = tokens.join(" ");
    let long = format!(
        "{} amber {} 开心 {} cobalt {}",
        "a".repeat(4996),
        "b".repeat(4996),
        "c".repeat(4996),
        "d".repeat(4993)
    );
    assert_eq!(long.encode_utf16().count(), 20_000);
    for text in [&body, &long] {
        let (left, right) = text.split_once(" 开心").unwrap();
        for input in [
            format!("Q {text} Q"),
            format!("Q {left} Q 开心{right} Q"),
            format!("Q {text}"),
            format!("{left} Q 开心{right}"),
            format!("{text} Q"),
        ] {
            let old = units(&[&input]);
            let spans = |s: &str| {
                words.map(|w| {
                    let start = s.split_once(w).unwrap().0.encode_utf16().count();
                    (start, start + w.encode_utf16().count())
                })
            };
            for n in [0, 1, 5, 500] {
                let replaced = input.replace('Q', &"Z".repeat(n));
                let new = units(&[&replaced]);
                let edits: Vec<_> = old
                    .iter()
                    .enumerate()
                    .filter(|&(_, c)| *c == 81)
                    .enumerate()
                    .map(|(i, (a, _))| (a, a + 1, a - i + (i + 1) * n))
                    .collect();
                let mut targets = spans(&input);
                let mut expected = spans(&replaced).map(Some);
                for _ in 0..2 {
                    assert_eq!(
                        super::follow_matches(&old, &new, &targets, &edits).unwrap(),
                        expected
                    );
                    assert_eq!(
                        follow(&old, &new, &targets),
                        expected,
                        "{} units, {n}",
                        old.len()
                    );
                    targets.reverse();
                    expected.reverse();
                }
            }
        }
    }
}

#[test]
fn long_unspaced_edits_keep_the_interior_runs() {
    let body = format!("Q{}Q{}Q", "x".repeat(9_999), "y".repeat(9_998));
    let old = units(&[&body]);
    assert_eq!(old.len(), 20_000);
    for n in [0, 1, 5, 500] {
        let new = units(&[&body.replace('Q', &"Z".repeat(n))]);
        let changes = [
            (0, 1, n),
            (10_000, 10_001, 9_999 + 2 * n),
            (19_999, 20_000, new.len()),
        ];
        let mut ranges = [(1, 42), (9_996, 10_006), (19_980, 19_999)];
        for _ in 0..2 {
            let exact = super::follow_matches(&old, &new, &ranges, &changes).unwrap();
            assert!(exact.iter().all(Option::is_some));
            // The single changed token is wholly replaced when the
            // character script is over the limit. Known matches still work.
            let expected = if n > super::myers::LIMIT {
                vec![None; 3]
            } else {
                exact
            };
            assert_eq!(follow(&old, &new, &ranges), expected, "length {n}");
            ranges.reverse();
        }
    }
}

#[test]
fn moving_a_bullet_keeps_the_edits_on_both_sides_of_its_old_position() {
    let old = units(&[
        "First bullet: apples",
        "Second bullet: pears",
        "Third bullet: tea",
    ]);
    let new = units(&[
        "Second bullet: pears",
        "First bullet: plum",
        "Third bullet: pie",
    ]);
    assert_eq!(
        follow(&old, &new, &[(0, 21), (21, 42), (42, 60), (6, 12)]),
        [
            Some((21, 40)),
            Some((0, 21)),
            Some((40, 58)),
            Some((27, 33))
        ]
    );
}

#[test]
fn removing_an_empty_line_cannot_split_an_effect_on_the_preceding_lines() {
    let old = units(&["Alpha", "Beta", "End", ""]);
    let new = units(&["Alpha Beta", "End"]);
    assert_eq!(
        follow(&old, &new, &[(6, 14), (11, 15)]),
        [Some((6, 14)), Some((11, 15))]
    );
}

#[test]
fn joins_and_splits_preserve_both_occurrences_of_a_repeated_word() {
    for word in ["red", "🌵", "𐐷"] {
        let n = word.encode_utf16().count();
        let spans = [(0, n), (n + 1, n + 4), (n + 5, 2 * n + 5)];
        let separate = units(&[word, "sky", word]);
        let joined = units(&[&format!("{word} sky"), word]);
        assert_eq!(follow(&separate, &joined, &spans), spans.map(Some));
        assert_eq!(follow(&joined, &separate, &spans), spans.map(Some));
    }
}

#[test]
fn two_short_edits_preserve_a_long_unspaced_interior() {
    let body = format!(
        "Q{}mercury{}venus{}mars{}Q",
        "abc".repeat(350),
        "def".repeat(350),
        "ghi".repeat(350),
        "jkl".repeat(350)
    );
    let old = units(&[&body]);
    let new = units(&[&body.replace('Q', "ZZZ")]);
    let spans = [(1051, 1058), (2108, 2113), (3163, 3167)];
    let expected = [Some((1053, 1060)), Some((2110, 2115)), Some((3165, 3169))];
    assert_eq!(follow(&old, &new, &spans), expected);
    let exact = [(0, 1, 3), (old.len() - 1, old.len(), new.len())];
    assert_eq!(
        super::follow_matches(&old, &new, &spans, &exact).unwrap(),
        expected
    );
    assert_eq!(
        follow(&units(&["QplanetQ"]), &units(&["ZZZplanetZZZ"]), &[(1, 7)]),
        [Some((3, 9))]
    );
}

#[test]
fn two_or_three_edited_bullets_keep_their_original_identity() {
    let old = units(&[
        "First bullet: apples",
        "Second bullet: pears",
        "Third bullet: tea",
    ]);
    for (middle, want) in [
        ("Second bullet: pears", [(40, 62), (19, 40), (0, 19)]),
        ("Second bullet: pears!", [(41, 63), (19, 41), (0, 19)]),
    ] {
        let new = units(&["Third bullet: tea!", middle, "First bullet: apples!"]);
        assert_eq!(
            follow(&old, &new, &[(0, 21), (21, 42), (42, 60)]),
            want.map(Some)
        );
    }
}

#[test]
fn doubling_numbered_words_does_not_rescan_the_remainder() {
    use super::myers::{LIMIT, WORK};
    use std::fmt::Write;
    let mut previous = 0;
    for n in [512, 1024, 2048, 4096] {
        let (mut old, mut new) = (String::from("X"), String::from("Y"));
        for i in 1..=n {
            write!(old, " {i:05}").unwrap();
            if i < n {
                write!(new, " {:05}", i + 1).unwrap();
            }
            write!(new, " {i:05}").unwrap();
        }
        old.push_str(" A");
        new.push_str(" B");
        WORK.set(0);
        let len = old.len() + new.len();
        // The inline word script itself exceeds the distance limit.
        assert_eq!(follow(&units(&[&old]), &units(&[&new]), &[(2, 7)]), [None]);
        let work = WORK.get();
        assert!(work > len && work <= LIMIT * len);
        assert!(previous == 0 || work <= previous * 2 + 64, "{n}: {work}");
        previous = work;
        println!("{n} words: {work} units of work");
    }
}

#[test]
fn matching_uses_word_multiplicity_and_skips_dense_postings() {
    let old = ["red red red blue", "red blue blue blue"];
    let new = ["red blue blue blue!", "red red red blue!"];
    assert_eq!(paired(&old, &new), [Some(1), Some(0)]);
    let dense = ["red red red only"; 5];
    let changed = ["red red red new"; 5];
    assert_eq!(
        paired(&dense, &changed),
        (0..5).map(Some).collect::<Vec<_>>()
    );
}

#[test]
fn reordered_white_space_preserves_unmoved_word_ranges() {
    for (old, new, spans) in [
        (
            "𐐷\r\rred red\rred\r𐐷\rred",
            "𐐷\rred\r\rred\tred 𐐷 red",
            [(0, 2), (8, 11), (16, 18)],
        ),
        (
            "🌵\r\r蓝\t蓝 🌵\tred\r\r🌵",
            "🌵\r\r蓝 蓝\r🌵\rred\r🌵",
            [(6, 7), (11, 14), (0, 2)],
        ),
    ] {
        assert_eq!(
            follow(&units(&[old]), &units(&[new]), &spans),
            spans.map(Some)
        );
    }
}
