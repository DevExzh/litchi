//! The exact cost of a slide, from the replay itself.
use super::strings::digits;
use super::{
    BatchItem, Exact, LISTED, Out, PRESENTATION, Slide, last_drawing, property, table_set,
};
use crate::batch::{BatchCommit, BatchMode};
use litchi_pptx::media_parts::strings::slide as count;

fn is(item: &BatchItem<'_>, kind: &str) -> bool {
    item.kind.as_deref() == Some(kind)
}

/// Replay `all` items of slide `i` that `keep` selects on a blank deck, and
/// the number of the slide there.
fn replay(
    out: &Out,
    all: &[BatchItem<'_>],
    i: usize,
    keep: &[bool],
) -> Option<(BatchCommit, usize)> {
    let mut deck = crate::create(out.format).ok()?;
    let mut number = 1;
    // A jump needs the slide it names.
    let jumps = |item| property(item, "link").is_some_and(|l| l.starts_with("slide["));
    if all.iter().any(jumps) {
        let blank = vec![all[0].clone(); i];
        deck = deck.batch(&blank, BatchMode::Atomic).ok()?.into_file();
        number += i;
    }
    let path = format!("/slide[{number}]");
    let mut table = 0;
    let mut items = Vec::with_capacity(all.len());
    for (item, _) in all.iter().zip(keep).filter(|(_, keep)| **keep) {
        let mut item = item.clone();
        table += usize::from(is(&item, "table"));
        for old in [&mut item.path, &mut item.parent, &mut item.before] {
            let Some((_, rest)) = old.as_deref().and_then(|p| p.split_once(']')) else {
                continue;
            };
            // Keep cell, paragraph, run and insertion targets with the
            // chosen table, even when earlier grids were left out.
            let address = if let Some((_, tail)) =
                rest.strip_prefix("/table[").and_then(|p| p.split_once(']'))
            {
                format!("{path}/table[{table}]{tail}")
            } else {
                format!("{path}{rest}")
            };
            *old = Some(address.into());
        }
        items.push(item);
    }
    let commit = deck.batch(&items, BatchMode::Atomic).ok()?;
    Some((commit, number))
}

/// Whether slide `i` replays with the tables that `keep` selects.
pub(super) fn replays(out: &Out, slides: &[Slide], i: usize, keep: &[bool]) -> bool {
    let range = super::range(out, slides, i);
    replay(out, &out.items[range.clone()], i, &keep[range]).is_some()
}

/// Replay slide `i` without its tables and read the result with the reader
/// of the media parts. `None` if it does not replay: then no table can
/// follow either.
pub(super) fn slide(out: &Out, slides: &[Slide], i: usize) -> Option<Exact> {
    let all = &out.items[super::range(out, slides, i)];
    let keep: Vec<_> = all
        .iter()
        .map(|i| !is(i, "table") && !table_set(i))
        .collect();
    let (commit, number) = replay(out, all, i, &keep)?;
    let node = commit.file().get(&format!("/slide[{number}]")).ok()?;
    let xml = node.as_pptx()?.slide_xml()?;
    let mut boxes = Vec::new();
    for shape in super::super::children(&node) {
        let shape = shape.ok()?;
        let view = shape.as_pptx()?.shape()?.view().common();
        let start = view.span().ok()?.start() as usize;
        boxes.push((start..start + view.xml().ok()?.len(), view.id()? as usize));
    }
    let id = boxes.iter().map(|b| b.1).max().unwrap_or(1);
    let added = all.iter().filter(|i| is(i, "shape")).count();
    boxes.drain(..boxes.len().checked_sub(added)?);
    // An append reads the slide without the drawings it adds. Adjacent boxes
    // usually form one append. If they do not, the last is read alone.
    let last = last_drawing(all);
    let plain = |item: &&BatchItem<'_>| is(item, "shape") && property(item, "link").is_none();
    let alone = usize::from(is(&all[last], "shape"));
    let run = all[..=last]
        .iter()
        .rev()
        .take_while(plain)
        .count()
        .max(alone);
    let without = |n: usize| {
        let Some(first) = boxes.len().checked_sub(n).and_then(|n| boxes.get(n)) else {
            return count(xml);
        };
        let end = boxes[boxes.len() - 1].0.end;
        count(&[&xml[..first.0.start], &xml[end..]].concat())
    };
    let mut strings = without(run)?;
    let mut joined = if run > alone {
        without(alone)? - strings
    } else {
        0
    };
    // A box holds its identity, also as its default name, and every table
    // ahead raises it.
    let (mut tables, mut longer, mut place) = (0, 0, 0);
    for item in all {
        tables += usize::from(is(item, "table"));
        if !is(item, "shape") {
            continue;
        }
        let own = boxes.get(place)?.1;
        place += 1;
        let extra = digits((own + tables) as i64) - digits(own as i64);
        let extra = extra * (1 + usize::from(property(item, "name").is_none()));
        longer += extra;
        if place + run <= boxes.len() {
            strings += extra;
        } else if place + alone <= boxes.len() {
            joined += extra;
        }
    }
    // The writer also names the slide after its place.
    strings += digits(256 + i as i64) - digits(255 + number as i64);
    let facts = commit.diagnostics();
    let boxes: Vec<_> = boxes.into_iter().map(|b| b.0.len()).collect();
    let commits = facts.commits();
    Some(Exact {
        rest: xml.len() - boxes.iter().sum::<usize>() + longer,
        boxes,
        strings,
        joined,
        id: id - run,
        // The slide is there before the first of these commits.
        commits: commits.saturating_sub(1),
        history: facts
            .snapshot_bytes()
            .saturating_sub(PRESENTATION + LISTED)
            .saturating_add(2 * longer * commits),
    })
}
