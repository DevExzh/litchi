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

/// Replay on a blank deck the items of a slide that `keep` selects.
pub(super) fn replay(out: &Out, all: &[BatchItem<'_>], keep: &[bool]) -> Option<BatchCommit> {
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
                format!("/slide[1]/table[{table}]{tail}")
            } else {
                format!("/slide[1]{rest}")
            };
            *old = Some(address.into());
        }
        // Only the relationship names the slide that a link jumps to. The
        // caller reserves what further targets add.
        if jump(&item).is_some()
            && let Some(props) = &mut item.props
        {
            props.retain(&mut |key, value| {
                if key == "link" {
                    *value = "slide[1]".into();
                }
                true
            });
        }
        items.push(item);
    }
    let deck = crate::create(out.format).ok()?;
    deck.batch(&items, BatchMode::Atomic).ok()
}

/// The slide that a link of `item` jumps to.
pub(super) fn jump<'a>(item: &'a BatchItem<'_>) -> Option<&'a str> {
    property(item, "link")?.strip_prefix("slide[")
}

/// Whether slide `i` replays with the tables that `keep` selects.
pub(super) fn replays(out: &Out, slides: &[Slide], i: usize, keep: &[bool]) -> bool {
    let range = super::range(out, slides, i);
    replay(out, &out.items[range.clone()], &keep[range]).is_some()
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
    let commit = replay(out, all, &keep)?;
    let node = commit.file().get("/slide[1]").ok()?;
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
    // All jumps share one relationship here. With several targets, the
    // identities of the relationships can have more digits.
    let several = {
        let mut jumps = all.iter().filter_map(jump);
        let first = jumps.next();
        jumps.any(|j| Some(j) != first)
    };
    let links = all.iter().filter(|i| property(i, "link").is_some()).count();
    let wider = if several {
        digits(links as i64 + 1) - 1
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
        let (span, own) = boxes.get(place)?;
        let own = *own;
        place += 1;
        let extra = digits((own + tables) as i64) - digits(own as i64);
        let extra = extra * (1 + usize::from(property(item, "name").is_none()));
        let clicks = if wider == 0 || property(item, "link").is_none() {
            0
        } else {
            let name = b"<a:hlinkClick";
            xml[span.clone()]
                .windows(name.len())
                .filter(|w| w == name)
                .count()
        };
        let extra = extra + clicks * wider;
        longer += extra;
        if place + run <= boxes.len() {
            strings += extra;
        } else if place + alone <= boxes.len() {
            joined += extra;
        }
    }
    // The writer also names the slide after its place.
    strings += digits(256 + i as i64) - digits(256);
    let facts = commit.diagnostics();
    let boxes: Vec<_> = boxes.into_iter().map(|b| b.0.len()).collect();
    let commits = facts.commits();
    // Each patch may name the slide and its relationships, and hold a target
    // for each jump, before and after the edit.
    let jumps = all.iter().filter_map(jump).map(str::len).sum::<usize>();
    let place = 8 * (digits(i as i64 + 1) - 1) + 2 * jumps;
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
            .saturating_add((2 * longer + place) * commits),
    })
}
