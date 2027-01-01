//! Share paragraph text between the runs on either side of retained objects.

/// Map successive old text lengths to replacement lengths in Unicode scalars.
/// Unchanged prefixes and suffixes stay in their original runs. Only the
/// changed middle is shared by position, with any excess in its last run.
/// A word that the position would cut stays whole in the earlier run.
/// An insertion exactly between runs belongs to the preceding run.
#[doc(hidden)]
pub fn keep_unchanged_edges(old: &str, new: &str) -> impl FnMut(usize) -> usize + use<> {
    let common = |pairs: &mut dyn Iterator<Item = (char, char)>| -> usize {
        pairs
            .take_while(|(a, b)| a == b)
            .map(|(a, _)| a.len_utf8())
            .sum()
    };
    let head = common(&mut old.chars().zip(new.chars()));
    let tail = common(&mut old[head..].chars().rev().zip(new[head..].chars().rev()));
    let old_end = old[..old.len() - tail].chars().count();
    let new_end = new[..new.len() - tail].chars().count();
    let prefix = new[..head].chars().count();
    // East Asian text has no spaces to look for.
    let in_word: Vec<bool> = new
        .chars()
        .map(|c| c.is_alphanumeric() && c < '\u{2e80}')
        .collect();
    let (mut before, mut after) = (0usize, 0usize);
    move |length| {
        if length == 0 {
            return 0;
        }
        before += length;
        // The suffix moves by the change in length. Earlier boundaries
        // stay put, stopping at the new end if the middle shrank.
        let mut end = if before >= old_end {
            new_end + (before - old_end)
        } else {
            before.min(new_end)
        };
        if prefix < before && before < old_end {
            while end > 0 && end < in_word.len() && in_word[end - 1] && in_word[end] {
                end += 1;
            }
        }
        end = end.max(after);
        let count = end - after;
        after = end;
        count
    }
}

#[cfg(test)]
mod tests {
    use super::keep_unchanged_edges;

    #[test]
    fn a_changed_middle_is_not_cut_inside_a_word() {
        for (old, new, expected) in [
            (
                ["where", " is a number"],
                "nowhere was a number",
                ["nowhere", " was a number"],
            ),
            (["where", " is a number"], "other", ["other", ""]),
            (["日本", "語文"], "漢字仮名", ["漢字", "仮名"]),
        ] {
            let mut share = keep_unchanged_edges(&old.concat(), new);
            let mut rest = new.chars();
            let parts = old.map(|part| {
                rest.by_ref()
                    .take(share(part.chars().count()))
                    .collect::<String>()
            });
            assert_eq!(parts, expected);
        }
    }
}
