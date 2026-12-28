//! Choose the slides that a dump writes in full.
//!
//! Text boxes, placeholders, animations and tables without formatting come
//! first. Everything else (other drawings, their order, separate runs and
//! links, cell formatting, and layouts found by their type) changes the paths
//! of its neighbours, so a slide has all of it or none. A dump that comes near
//! a limit is tried with all slides in full. If a replay does not take that,
//! the first part is settled alone, and the slides that cost the least are
//! written in full as far as there is room.
use super::{Choice, Code, Error, FileFormat, Node, Out, Result, history, slides};
use crate::batch::dump::trial::{self, Replay};
use crate::{BatchMode, transaction::SemanticLimits};

/// How many times over the limit the measure must be to skip the first trial.
/// It is coarse, and below that the dump can still replay.
const FAR: usize = 2;

/// The part of the room to leave free in each trial after the first one.
const MARGINS: [usize; 2] = [8, 2];

const MODES: [BatchMode; 2] = [BatchMode::BestEffort, BatchMode::Atomic];

pub(super) fn settle(out: &mut Out, root: &Node<'_>, format: FileFormat) -> Result<()> {
    if format != FileFormat::Pptx {
        slides(out, root, format, &Choice::default())?;
        return Ok(());
    }
    let count = super::children(root)
        .filter(|child| {
            child
                .as_ref()
                .is_ok_and(|c| c.kind() == super::ElementKind::Slide)
        })
        .count();
    // The dump starts with an item of its own.
    let head = out.items.clone();
    let start = out.warnings.len();
    let choice = Choice {
        full: vec![true; count],
        ..Choice::default()
    };
    let mut all = slides(out, root, format, &choice)?;
    if !all.more {
        all.tables.finish(out);
        animations(out, all.limit);
        return Ok(());
    }
    let limits = SemanticLimits::default();
    let limit = limits.max_snapshot_bytes();
    let (mode, stopped) = (BatchMode::BestEffort, false);
    let weight = history::weigh(&mut out.items.iter(), Replay { mode, stopped });
    let weight = weight.saturating_add(all.repeated);
    let mut tried = false;
    if all.limit.is_none() && out.items.len() <= limits.max_operations() {
        tried = history::near(weight);
        if !tried
            || weight / FAR <= limit
                && MODES
                    .iter()
                    .all(|&mode| trial::run(format, &out.items, mode).is_ok())
        {
            all.tables.warn(out);
            return Ok(());
        }
    }

    // Without the additions first.
    let full = MODES.map(|mode| history::shares(&mut out.items.iter(), mode));
    let numbers = all.numbers;
    out.items.clone_from(&head);
    out.warnings.truncate(start);
    let mut plain = slides(out, root, format, &Choice::default())?;
    plain.tables.finish(out);
    animations(out, plain.limit);
    let items = std::mem::replace(&mut out.items, head.clone());
    let warnings = out.warnings.split_off(start);

    // Best effort retains more. It only counts if it takes at least these.
    let weight = history::weigh(&mut items.iter(), Replay { mode, stopped });
    let best = !history::near(weight) || trial::run(format, &items, mode).is_ok();
    let modes = &MODES[usize::from(!best)..];
    let full = &full[usize::from(!best)];
    let shares = history::shares(&mut items.iter(), modes[0]);
    let used = shares
        .iter()
        .fold(0usize, |sum, slide| sum.saturating_add(slide.history));
    let mut order: Vec<_> = (0..count)
        .filter_map(|at| {
            let share = full.get(numbers.get(at)?.checked_sub(1)?)?;
            let number = plain.numbers.get(at).copied().unwrap_or(0);
            let before = shares.get(number.wrapping_sub(1)).map_or(0, |s| s.history);
            Some((at, share.history.saturating_sub(before)))
        })
        .collect();
    order.sort_unstable_by_key(|&(at, cost)| (cost, at));
    let mut choice = Choice {
        full: Vec::new(),
        dropped: plain.tables.dropped(),
        animated: Some(plain.limit.is_none()),
    };
    // All slides in full were refused already.
    let mut most = order.len();
    if tried && choice.dropped.is_empty() {
        most = most.saturating_sub(1);
    }
    for margin in MARGINS {
        let mut room = limit.saturating_sub(used);
        room -= room / margin;
        let fits = order[..most.min(order.len())]
            .iter()
            .take_while(|(_, cost)| {
                let left = room.checked_sub(*cost);
                room = left.unwrap_or(0);
                left.is_some()
            });
        most = fits.count();
        if most == 0 {
            break;
        }
        choice.full = vec![false; count];
        for (at, _) in &order[..most] {
            choice.full[*at] = true;
        }
        let written = slides(out, root, format, &choice)?;
        let refused = if out.items.len() > limits.max_operations() {
            Some(None)
        } else {
            modes
                .iter()
                .find_map(|&mode| trial::run(format, &out.items, mode).err())
        };
        let Some(at) = refused else {
            written.tables.warn(out);
            animations(out, plain.limit);
            return Ok(());
        };
        // A slide can have too many strings although the history has room.
        let place = at.map(|at| {
            let shares = history::shares(&mut out.items[..=at].iter(), modes[0]);
            (
                shares.len(),
                shares.last().is_some_and(|slide| slide.crowded()),
            )
        });
        if let Some((number, true)) = place
            && let Some(slide) = written.numbers.iter().position(|&n| n == number)
        {
            order.retain(|&(at, _)| at != slide);
        } else {
            most -= 1;
        }
        out.items.clone_from(&head);
        out.warnings.truncate(start);
    }
    out.items = items;
    out.warnings.extend(warnings);
    Ok(())
}

fn animations(out: &mut Out, limit: Option<&str>) {
    if let Some(limit) = limit {
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                format!("dump omitted animations to fit the batch {limit} limit"),
            )
            .with_format(FileFormat::Pptx)
            .with_property_wire("animation"),
        );
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{BatchItem, ElementKind, Key, NewNode, Props};

    /// The first slide has a table with a large text ahead of linked boxes,
    /// so moving its links behind the drawings exceeds the history. One box
    /// is also behind the title.
    #[test]
    fn additions_beyond_the_limit_leave_the_first_part_complete() {
        let add = |parent: &str, kind: ElementKind, props: &[(&'static str, String)]| {
            let mut item = BatchItem::new("add");
            item.parent = Some(parent.to_owned().into());
            item.kind = Some(kind.as_str().to_owned().into());
            item.props = Some(props.iter().fold(Props::new(), |all, (key, value)| {
                all.with(Key::wire(*key), value.clone())
            }));
            item
        };
        let mut items = Vec::new();
        for (number, (boxes, length)) in [(100, 1 << 20), (2, 1)].into_iter().enumerate() {
            let slide = format!("/slide[{}]", number + 1);
            items.push(add(
                "/",
                ElementKind::Slide,
                &[("layout", "Title Only".into())],
            ));
            let data = format!("{},b;c,d", "x".repeat(length));
            items.push(add(&slide, ElementKind::Table, &[("data", data)]));
            for _ in 0..boxes {
                let link = "https://example.org/".to_owned();
                let size = "1in".to_owned();
                let props = [
                    ("text", "Note".to_owned()),
                    ("link", link),
                    ("width", size.clone()),
                    ("height", size),
                ];
                items.push(add(&slide, ElementKind::Shape, &props));
            }
        }
        let blank = crate::create(FileFormat::Pptx).unwrap();
        let mut file = blank.batch(&items, BatchMode::Atomic).unwrap().into_file();
        let back = Props::new().with(Key::wire("zorder"), "back");
        file = file.set("/slide[1]/shape[3]", back).unwrap();
        for slide in ["/slide[1]", "/slide[2]"] {
            file = file.add(slide, NewNode::wire("connector")).unwrap().file;
        }
        trial::REPLAYS.set(0);
        let dump = file.dump().unwrap();
        assert!((1..=12).contains(&trial::REPLAYS.get()));
        let count = |kind: &str| {
            let kinds = dump.items().iter().filter_map(|item| item.kind.as_deref());
            kinds.filter(|k| *k == kind).count()
        };
        assert_eq!((count("table"), count("shape")), (2, 102));
        let links = dump.items().iter().filter(|item| {
            let props = item.props.as_ref();
            props.is_some_and(|props| props.get(Key::wire("link")).is_some())
        });
        assert_eq!(links.count(), 102);
        // The cheap slide still has all of its drawings.
        let connectors = dump
            .items()
            .iter()
            .filter(|item| item.kind.as_deref() == Some("connector"));
        let parents: Vec<_> = connectors
            .filter_map(|item| item.parent.as_deref())
            .collect();
        assert_eq!(parents, ["/slide[2]"]);
        for (reason, path) in [
            ("replay limits", "/slide[1]/connector[1]"),
            ("drawing order", "/slide[1]/"),
        ] {
            assert!(dump.warnings().iter().any(|warning| {
                let text = warning.message();
                text.contains(reason) && text.contains(path)
            }));
        }
        for mode in MODES {
            trial::run(FileFormat::Pptx, dump.items(), mode).unwrap();
        }
    }

    #[test]
    fn descriptions_weigh_what_their_escapes_take() {
        let weigh = |alt: &str| {
            let mut slide = BatchItem::new("add");
            slide.kind = Some("slide".into());
            let mut picture = BatchItem::new("add");
            picture.parent = Some("/slide[1]".into());
            picture.kind = Some("picture".into());
            let props = Props::new().with(Key::wire("src"), "cid:/slide[1]/picture[1]");
            picture.props = Some(props.with(Key::wire("alt"), alt.to_owned()));
            let mut items = vec![picture; 216];
            items[0] = slide;
            let (mode, stopped) = (BatchMode::BestEffort, false);
            history::weigh(&mut items.iter(), Replay { mode, stopped })
        };
        assert!(!history::near(weigh(&"x".repeat(1400))));
        assert!(history::near(weigh(&"'".repeat(1400))));
    }
}
