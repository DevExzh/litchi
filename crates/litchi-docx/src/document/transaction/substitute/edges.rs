//! Share paragraph text between the runs on either side of retained objects.

/// Map successive old text lengths to replacement lengths in Unicode scalars.
/// Unchanged prefixes and suffixes stay in their original runs. Only the
/// changed middle is shared by position, with any excess in its last run.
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
    let (mut before, mut after) = (0usize, 0usize);
    move |length| {
        if length == 0 {
            return 0;
        }
        before += length;
        // The suffix moves by the change in length. Earlier boundaries
        // stay put, stopping at the new end if the middle shrank.
        let end = if before >= old_end {
            new_end + (before - old_end)
        } else {
            before.min(new_end)
        };
        let count = end - after;
        after = end;
        count
    }
}
