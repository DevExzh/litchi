use std::ops::Range;

fn follow(old: &[u16], new: &[u16], ranges: &[(usize, usize)]) -> Vec<Option<(usize, usize)>> {
    super::follow_matches(old, new, ranges, &[]).unwrap()
}

fn units(parts: &[&str]) -> Vec<u16> {
    parts.join("\r").encode_utf16().collect()
}

/// The range of each paragraph with its mark.
fn spans(parts: &[&str]) -> Vec<(usize, usize)> {
    let mut at = 0;
    parts
        .iter()
        .map(|p| {
            let start = at;
            at += p.encode_utf16().count() + 1;
            (start, at)
        })
        .collect()
}

/// The new paragraph of the effect on each paragraph in `timed`. Panics if
/// an effect is not on exactly one whole paragraph.
fn moved(old: &[&str], new: &[&str], timed: &[usize]) -> Vec<Option<usize>> {
    let (from, to) = (spans(old), spans(new));
    let ranges: Vec<_> = timed.iter().map(|&i| from[i]).collect();
    follow(&units(old), &units(new), &ranges)
        .into_iter()
        .map(|r| r.map(|r| to.iter().position(|t| *t == r).expect("one paragraph")))
        .collect()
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
            for (i, place) in moved(&old, &new, &[0, 1, 2]).into_iter().enumerate() {
                assert_eq!(new[place.unwrap()], base[i], "{new:?}");
            }
        }
    }
}

#[test]
fn a_changed_paragraph_takes_the_text_in_its_place() {
    // Split, joined, shortened to nothing and rewritten texts.
    for (old, new, expected) in [
        ("a|b|c", "a|One|Two|c", "0 1 3"),
        ("a|b|c", "a b|c", "0 0 1"),
        ("a|b|c", "a||c", "0 1 2"),
        ("a|b|c", "Fruit", "0 0 0"),
        ("a|b|c", "", "0 0 0"),
        ("a|b|c", "1|2|3|4", "0 1 2"),
        // Removed paragraphs lose their effect.
        ("a|b|c", "b|c", "- 0 1"),
        ("a|b|c", "b|c|new", "- 0 1"),
        // A text equal to a neighbour is not a removal.
        ("a|b|c", "b|b|c", "0 1 2"),
        ("a|b|c", "a|a|c", "0 1 2"),
        ("a|b|c|d", "b|b|c|e", "0 1 2 3"),
        // The neighbours changed places as well.
        ("a|b|c", "B|c|a", "2 0 1"),
        ("a|b|c", "c|a|B", "1 2 0"),
        // Blank lines do not stop the search.
        ("||a", "Filled", "0 0 0"),
        ("a||c", "New|Title|", "0 2 1"),
        ("|a||c", "", "0 0 0 0"),
        ("a||c", "A||C", "0 1 2"),
    ] {
        let split = |s: &'static str| s.split('|').collect::<Vec<_>>();
        let places: Vec<_> = expected.split(' ').map(|p| p.parse().ok()).collect();
        assert_eq!(all(&split(old), &split(new)), places, "{old} -> {new}");
    }
}

#[test]
fn an_equal_neighbour_without_an_effect_is_removed_first() {
    assert_eq!(moved(&["a", "a", "b"], &["a", "b"], &[1]), [Some(0)]);
    assert_eq!(moved(&["a", "a", "b"], &["a", "b"], &[0]), [Some(0)]);
    assert_eq!(
        moved(&["a", "a", "b"], &["a", "b"], &[0, 1]),
        [Some(0), None]
    );
    assert_eq!(
        moved(&["a", "a", "a"], &["a"], &[1, 2]),
        [Some(0), None],
        "one free neighbour takes one effect"
    );
}

#[test]
fn a_part_of_a_paragraph_keeps_its_place_or_takes_the_whole() {
    let old = units(&["x", "one two three"]);
    // "two"
    for (new, expected) in [
        ("one two four", (6, 9)),
        ("the one two three", (10, 13)),
        ("one 2 three", (2, 14)),
        ("other", (3, 4)), // The t from two remains.
    ] {
        let text = units(&["x", new]);
        assert_eq!(follow(&old, &text, &[(6, 9)]), [Some(expected)], "{new}");
    }
    // "one two three" without its mark is the whole paragraph.
    let longer = units(&["x", "one two three four"]);
    assert_eq!(follow(&old, &longer, &[(2, 15)]), [Some((2, 21))]);
}

#[test]
fn a_range_over_paragraphs_keeps_its_ends_in_sequence() {
    let old = units(&["a", "b", "c"]);
    let ends = [(0, 4)];
    assert_eq!(
        follow(&old, &units(&["a", "new", "b", "c"]), &ends),
        [Some((0, 8))]
    );
    assert_eq!(follow(&old, &units(&["b", "a", "c"]), &ends), [None]);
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
fn random_edits_of_unique_paragraphs_follow_the_text() {
    let mut rng = Random(0x9e37_79b9_7f4a_7c15);
    for _ in 0..5_000 {
        let names: Vec<_> = (0..20).map(|i| format!("text {i}")).collect();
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
        for (i, place) in all(&old, &new).into_iter().enumerate() {
            let survivor = new.iter().position(|p| *p == old[i]);
            assert!(survivor.is_none() || survivor == place, "{old:?} {new:?}");
        }
    }
}

#[test]
fn one_changed_paragraph_never_moves_another_effect() {
    // With few different texts nearly every body has repetitions.
    let words = ["a", "b", "c", ""];
    let mut rng = Random(7);
    for _ in 0..20_000 {
        let old: Vec<_> = (0..rng.below(1..7))
            .map(|_| words[rng.below(0..4)])
            .collect();
        let at = rng.below(0..old.len());
        let mut new = old.clone();
        new[at] = words[rng.below(0..4)];
        let kept: Vec<_> = (0..old.len()).map(Some).collect();
        assert_eq!(all(&old, &new), kept, "{old:?} {new:?}");
        // Neither a split nor an added paragraph can lose an effect.
        new.insert(rng.below(at..at + 2), words[rng.below(0..4)]);
        assert!(
            all(&old, &new).iter().all(Option::is_some),
            "{old:?} {new:?}"
        );
    }
}

#[test]
fn very_long_bodies_are_matched_with_bounded_work() {
    let names: Vec<_> = (0..20_000).map(|i| (i % 9_000).to_string()).collect();
    let old: Vec<&str> = names.iter().map(String::as_str).collect();
    let mut new = old.clone();
    new.rotate_left(5);
    new.insert(10_000, "added");
    new.insert(19_000, "added");
    new.push("last");
    let timed: Vec<_> = (8_000..8_010).collect();
    for (i, place) in timed.iter().zip(moved(&old, &new, &timed)) {
        assert_eq!(new[place.unwrap()], old[*i]);
    }
}

#[test]
fn a_changed_word_does_not_take_an_unchanged_neighbours_position() {
    let old = units(&["one two and two"]);
    let new = units(&["one six and two"]);
    assert_eq!(
        follow(&old, &new, &[(4, 7), (12, 15)]),
        [Some((0, 16)), Some((12, 15))]
    );
}

#[test]
fn surrounding_edits_keep_the_middle_copy_of_a_word() {
    let before = units(&["xbulletx"]);
    let after = units(&["bulletbulletbullet"]);
    assert_eq!(follow(&before, &after, &[(1, 7)]), [Some((6, 12))]);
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
fn matched_ranges_follow_a_marked_character_model() {
    let mut rng = Random(0x751b_b813_ffa0);
    let letters = ["a", "🍏", "茶", "a", "b", "\t", "\r", " ", "\r"];
    for _ in 0..500 {
        let replacement = ["", "🍏", "a", "テスト"][rng.below(0..4)];
        let mut old = Vec::new();
        let mut new = Vec::new();
        let mut edits = Vec::new();
        let mut marks = Vec::new();
        let mut boundaries = vec![0];
        // Each character carries its own label. All labels in a match
        // attach to every character of its replacement.
        for _ in 0..rng.below(3..40) {
            let token = letters[rng.below(0..letters.len())];
            let hit = token == "a";
            let start = old.len();
            let out = new.len();
            old.extend(token.encode_utf16());
            if hit && rng.below(0..2) == 0 {
                boundaries.push(old.len());
                old.push('b' as u16);
                marks.push(out..out + replacement.encode_utf16().count());
            }
            new.extend(if hit { replacement } else { token }.encode_utf16());
            if hit {
                edits.push((start, old.len(), new.len()));
            }
            boundaries.push(old.len());
            marks.push(out..new.len());
        }
        if edits.is_empty() {
            continue;
        }
        let mut expected = Vec::new();
        let mut ranges = Vec::new();
        for _ in 0..20 {
            let a = rng.below(0..marks.len());
            let b = rng.below(a + 1..marks.len() + 1);
            ranges.push((boundaries[a], boundaries[b]));
            let mut kept = marks[a..b].iter().filter(|r| !r.is_empty());
            expected.push(
                kept.next()
                    .map(|first| (first.start, kept.next_back().unwrap_or(first).end)),
            );
        }
        assert_eq!(
            super::follow_matches(&old, &new, &ranges, &edits).unwrap(),
            expected
        );
    }
}

#[test]
fn shared_edges_are_cut_only_at_word_and_unicode_boundaries() {
    for (before, after, keep) in [
        ("First bullet: apples", "First big bullet: plum", "bullet"),
        ("cat on mat", "candle cat on floor", "cat"),
        ("sun and red", "today red arrived", "red"),
        ("🦊 animal", "🦄 🦊 creature", "🦊"),
        ("茶杯 🍏", "茶壶 茶杯 🍎", "茶杯"),
        (
            "left cafe\u{301} right",
            "start cafe\u{301} end",
            "cafe\u{301}",
        ),
        ("one 👩‍💻 here", "start 👩‍💻 there", "👩‍💻"),
        ("red finish", "finish red", "red"),
    ] {
        let span = |s: &str| {
            let start = s.split_once(keep).unwrap().0.encode_utf16().count();
            (start, start + keep.encode_utf16().count())
        };
        assert_eq!(
            follow(&units(&[before]), &units(&[after]), &[span(before)]),
            [Some(span(after))],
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
    let additions = ["read", "t", "字字", "🦊", "green"];
    for _ in 0..500 {
        let mut old = String::from("\r");
        let mut new = old.clone();
        let (mut spans, mut expected) = (Vec::new(), Vec::new());
        for _ in 0..rng.below(1..18) {
            // A range covering all text, even without the mark, is
            // a whole-paragraph effect. Mark only strict subranges.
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
        ("xbulletx test", "bulletbulletbullet test", (1, 7), (6, 12)),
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
