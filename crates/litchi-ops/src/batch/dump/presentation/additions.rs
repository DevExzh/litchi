//! Choose the slides that a dump writes in full.
//!
//! Text boxes, placeholders, animations and tables without formatting come
//! first. Everything else (other drawings, their order, separate runs and
//! links, cell formatting, and layouts found by their type) changes the paths
//! of its neighbours, so a slide has all of it or none.
//!
//! A replay near a limit takes seconds, so the additions are never tried. All
//! slides are in full if the bounds of the measure leave room for that. If
//! not, the first part is settled alone, and the slides that cost the least
//! are written in full as far as the bounds allow.
use super::history::{self, Bound};
use super::{Choice, FileFormat, Node, Out, Result, Written, slides};
use crate::transaction::SemanticLimits;

pub(super) fn settle(out: &mut Out, root: &Node<'_>, format: FileFormat) -> Result<()> {
    let limit = SemanticLimits::default().max_snapshot_bytes();
    settle_within(out, root, format, limit)
}

/// `limit` is the room in the history for a dump with additions.
fn settle_within(out: &mut Out, root: &Node<'_>, format: FileFormat, limit: usize) -> Result<()> {
    if format != FileFormat::Pptx {
        slides(out, root, format, &Choice::default())?;
        return Ok(());
    }
    let mut written = choose(out, root, format, limit)?;
    // Zooms are optional even after pictures, links, groups and table formats.
    std::mem::take(&mut written.zooms).finish(out, &written);
    Ok(())
}

fn choose(out: &mut Out, root: &Node<'_>, format: FileFormat, limit: usize) -> Result<Written> {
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
        return Ok(all);
    }
    let full = bounds(out, &all);
    let crowded = full.iter().any(|slide| slide.crowded);
    if all.limit.is_none() && !crowded && within(&full, limit) {
        all.tables.warn(out);
        return Ok(all);
    }

    // Without the additions first.
    out.items.clone_from(&head);
    out.warnings.truncate(start);
    let mut plain = slides(out, root, format, &Choice::default())?;
    plain.tables.finish(out);
    animations(out, plain.limit);

    let first = bounds(out, &plain);
    if !within(&first, limit) {
        return Ok(plain);
    }
    let mut total = sum(&first);
    let bound = |bounds: &[Bound], number: Option<&usize>| {
        let at = number.and_then(|number| number.checked_sub(1));
        at.and_then(|at| bounds.get(at)).copied()
    };
    let mut costs: Vec<_> = (0..count)
        .filter_map(|at| {
            // Such a slide has too many strings, whatever the others leave.
            let slide = bound(&full, all.numbers.get(at)).filter(|slide| !slide.crowded)?;
            let before = bound(&first, plain.numbers.get(at)).unwrap_or_default();
            let history = slide.history.saturating_sub(before.history);
            let more = Bound {
                history,
                items: slide.items.saturating_sub(before.items),
                parts: slide.parts.saturating_sub(before.parts),
                ..Bound::default()
            };
            Some((history, at, more))
        })
        .collect();
    costs.sort_unstable_by_key(|(history, at, _)| (*history, *at));
    let mut full = vec![false; count];
    for (_, at, more) in costs {
        total = sum(&[total, more]);
        if !room(&total, limit) {
            break;
        }
        full[at] = true;
    }
    if !full.contains(&true) {
        return Ok(plain);
    }
    let choice = Choice {
        full,
        dropped: plain.tables.dropped(),
        animated: Some(plain.limit.is_none()),
    };
    let items = std::mem::replace(&mut out.items, head);
    let warnings = out.warnings.split_off(start);
    let written = slides(out, root, format, &choice)?;
    if within(&bounds(out, &written), limit) {
        written.tables.warn(out);
        animations(out, plain.limit);
        Ok(written)
    } else {
        out.items = items;
        out.warnings.truncate(start);
        out.warnings.extend(warnings);
        Ok(plain)
    }
}

/// What each slide of the replay takes at most.
fn bounds(out: &Out, written: &Written) -> Vec<Bound> {
    with_links(history::bounds(&out.items), written)
}

pub(super) fn zoom_trials(out: &Out, written: &Written) -> crate::batch::dump::trial::Uncertain {
    let needs = |bounds: &[Bound]| {
        let total = sum(bounds);
        history::over(total.history)
            || bounds.iter().any(|s| s.crowded)
            || total.parts + 8 > litchi_pptx::opened::Limits::DEFAULT.max_parts()
    };
    let trial = |mode| {
        needs(&with_links(
            history::bounds_for(&out.items, mode, true),
            written,
        ))
    };
    let best_effort = trial(crate::BatchMode::BestEffort);
    let atomic = best_effort && trial(crate::BatchMode::Atomic);
    crate::batch::dump::trial::Uncertain {
        best_effort,
        atomic,
    }
}

fn with_links(mut bounds: Vec<Bound>, written: &Written) -> Vec<Bound> {
    for (number, repeated) in written.numbers.iter().zip(&written.repeated) {
        let slide = number.checked_sub(1).and_then(|at| bounds.get_mut(at));
        if let Some(slide) = slide {
            slide.history = slide.history.saturating_add(*repeated);
        }
    }
    bounds
}

fn sum(slides: &[Bound]) -> Bound {
    let mut total = Bound::default();
    for slide in slides {
        total.history = total.history.saturating_add(slide.history);
        total.items += slide.items;
        total.parts += slide.parts;
    }
    total
}

fn room(total: &Bound, limit: usize) -> bool {
    let parts = litchi_pptx::opened::Limits::DEFAULT.max_parts();
    total.history <= limit
        && total.items < SemanticLimits::default().max_operations()
        // The presentation and its properties change once.
        && total.parts + 8 <= parts
}

fn within(slides: &[Bound], limit: usize) -> bool {
    room(&sum(slides), limit)
}

fn animations(out: &mut Out, limit: Option<&str>) {
    if let Some(limit) = limit {
        super::warn(
            out,
            FileFormat::Pptx,
            Some("animation"),
            format!("dump omitted animations to fit the batch {limit} limit"),
        );
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::batch::dump::trial;
    use crate::{BatchItem, BatchMode, ElementKind, File, Key, NewNode, Props};

    fn add(parent: &str, kind: ElementKind, props: &[(&'static str, &str)]) -> BatchItem<'static> {
        let mut item = BatchItem::new("add");
        item.parent = Some(parent.to_owned().into());
        item.kind = Some(kind.as_str().to_owned().into());
        item.props = Some(props.iter().fold(Props::new(), |all, (key, value)| {
            all.with(Key::wire(*key), (*value).to_owned())
        }));
        item
    }

    fn replay(items: &[BatchItem<'static>], mode: BatchMode) -> (File, usize) {
        let blank = crate::create(FileFormat::Pptx).unwrap();
        let commit = blank.batch(items, mode).unwrap();
        let bytes = commit.diagnostics().snapshot_bytes();
        (commit.into_file(), bytes)
    }

    /// Slides with a table ahead of so many linked boxes, and a connector.
    /// The first box of the first slide is behind the title.
    fn deck(boxes: &[usize], data: &str) -> File {
        let mut items = Vec::new();
        for (number, boxes) in boxes.iter().enumerate() {
            let slide = format!("/slide[{}]", number + 1);
            items.push(add("/", ElementKind::Slide, &[("layout", "Title Only")]));
            items.push(add(&slide, ElementKind::Table, &[("data", data)]));
            let props = [
                ("text", "Note"),
                ("link", "https://example.org/"),
                ("width", "1in"),
                ("height", "1in"),
            ];
            items.extend((0..*boxes).map(|_| add(&slide, ElementKind::Shape, &props)));
            let connector = add(&slide, ElementKind::Connector, &[]);
            items.push(connector);
        }
        let (file, _) = replay(&items, BatchMode::Atomic);
        let back = Props::new().with(Key::wire("zorder"), "back");
        file.set("/slide[1]/shape[2]", back).unwrap()
    }

    fn within_limit(file: &File, limit: usize) -> Out {
        let mut out = Out::new(FileFormat::Pptx);
        settle_within(&mut out, &file.root().unwrap(), FileFormat::Pptx, limit).unwrap();
        out
    }

    #[test]
    fn additions_beyond_the_limit_leave_the_first_part_complete() {
        let file = deck(&[12, 2], "a,b;c,d");
        let count = |out: &Out, kind: &str| {
            let kinds = out.items.iter().filter_map(|item| item.kind.as_deref());
            kinds.filter(|k| *k == kind).count()
        };
        trial::REPLAYS.set(0);
        let all = within_limit(&file, usize::MAX);
        // One byte less than all slides take.
        let some = sum(&history::bounds(&all.items)).history - 1;
        for (limit, connectors) in [(usize::MAX, 2), (some, 1), (1, 0)] {
            let out = within_limit(&file, limit);
            assert_eq!((count(&out, "table"), count(&out, "shape")), (2, 14));
            let links = out.items.iter().filter(|item| {
                let props = item.props.as_ref();
                props.is_some_and(|props| props.get(Key::wire("link")).is_some())
            });
            assert_eq!(links.count(), 14);
            // The cheap slide has all of its drawings first.
            assert_eq!(count(&out, "connector"), connectors);
            for (reason, path) in [
                ("replay limits", "/slide[1]/connector[1]"),
                ("drawing order", "/slide[1]/"),
            ] {
                let named = out.warnings.iter().any(|warning| {
                    let text = warning.message();
                    text.contains(reason) && text.contains(path)
                });
                assert_eq!(named, connectors < 2);
            }
            assert_eq!(trial::REPLAYS.get(), 0);
            for mode in [BatchMode::BestEffort, BatchMode::Atomic] {
                replay(&out.items, mode);
            }
        }
    }

    #[test]
    fn cell_formatting_yields_before_the_texts() {
        let bold = Props::new().with(Key::wire("bold"), true);
        let file = deck(&[1], "a,b;c,d");
        let file = file.set("/slide[1]/table[1]/tr[1]/tc[1]", bold).unwrap();
        for (limit, kept) in [(usize::MAX, true), (1, false)] {
            let out = within_limit(&file, limit);
            let warned = out
                .warnings
                .iter()
                .any(|warning| warning.message().contains("cell formatting"));
            assert_eq!(warned, !kept);
            let (output, _) = replay(&out.items, BatchMode::Atomic);
            let cell = output.get("/slide[1]/table[1]/tr[1]/tc[1]").unwrap();
            assert_eq!(cell.view().text().unwrap().as_deref(), Some("a"));
            let run = output.get("/slide[1]/table[1]/tr[1]/tc[1]/paragraph[1]/run[1]");
            let run = run.unwrap();
            let mut format = run.view().format().unwrap();
            assert_eq!(format.any(|p| p.key() == "bold"), kept);
        }
    }

    /// Without a trial, only the bounds keep a replay within the history.
    #[test]
    fn bounds_are_not_below_what_a_replay_retains() {
        let cells = ["a,b,c"; 8].join(";");
        let run = |text: &str| [("text", text.to_owned()), ("bold", "true".to_owned())];
        for (boxes, data) in [
            (&[1][..], "a,b"),
            (&[1], &cells),
            (&[9], "a,b"),
            (&[1, 3], &cells),
        ] {
            let mut file = deck(boxes, data);
            let mut more = Vec::new();
            for number in 1..=boxes.len() {
                let slide = format!("/slide[{number}]");
                for order in ["back", "1", "2"] {
                    let props = [("data", data), ("zorder", order)];
                    more.push(add(&slide, ElementKind::Table, &props));
                }
                let mut fill = BatchItem::new("set");
                fill.path = Some(format!("{slide}/table[1]/tr[1]/tc[1]").into());
                fill.props = Some(Props::new().with(Key::wire("fill"), "FF0000"));
                more.push(fill);
                let picture = [
                    ("src", "data:image/png;base64,iVBORw0KGgo="),
                    ("alt", "'<&"),
                ];
                more.push(add(&slide, ElementKind::Picture, &picture));
            }
            file = file.batch(&more, BatchMode::Atomic).unwrap().into_file();
            for text in ["one", "two"] {
                let props = run(text)
                    .into_iter()
                    .fold(Props::new(), |all, (key, value)| {
                        all.with(Key::wire(key), value)
                    });
                let node = NewNode::wire("run").with_props(props).unwrap();
                let added = file.add("/slide[1]/shape[1]/paragraph[1]", node);
                file = added.unwrap().file;
            }
            let out = within_limit(&file, usize::MAX);
            let bound = sum(&history::bounds(&out.items)).history;
            for mode in [BatchMode::BestEffort, BatchMode::Atomic] {
                let (_, retained) = replay(&out.items, mode);
                assert!(retained <= bound, "{boxes:?} {mode:?} {retained} {bound}");
                assert!(
                    bound < 3 * retained,
                    "{boxes:?} {mode:?} {retained} {bound}"
                );
            }
        }
    }

    #[test]
    fn slide_zooms_share_a_preview_and_count_both_slides() {
        let picture = [("src", "data:image/png;base64,iVBORw0KGgo=")];
        let shared = [("src", "cid:/slide[1]/picture[1]")];
        let slide = add("/", ElementKind::Slide, &[("layout", "Blank")]);
        let mut items = vec![
            slide.clone(),
            add("/slide[1]", ElementKind::Picture, &picture),
            slide,
            add("/slide[2]", ElementKind::Picture, &shared),
            add("/slide[2]", ElementKind::Table, &[("data", "a,b;c,d")]),
        ];
        let before = history::bounds(&items);
        for (from, target) in [(1, 2), (2, 1)] {
            let mut zoom = add(&format!("/slide[{from}]"), ElementKind::Zoom, &[]);
            zoom.props = Some(Props::new().with(Key::wire("target"), target));
            items.push(zoom);
        }
        let (file, _) = replay(&items, BatchMode::Atomic);
        trial::REPLAYS.set(0);
        let out = within_limit(&file, usize::MAX);
        assert_eq!(trial::REPLAYS.get(), 0);
        let bounds = history::bounds(&out.items);
        assert_eq!(sum(&bounds).parts, sum(&before).parts + 3);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let (deck, retained) = replay(&out.items, mode);
            let total = sum(&history::bounds_for(&out.items, mode, true));
            assert!(
                total.history >= retained,
                "{mode:?} {} < {retained}",
                total.history
            );
            assert_eq!(deck.query("zoom").unwrap().count(), 2);
        }
    }

    /// Each new picture changes the relationships of its slide, and the
    /// content types of the whole deck.
    #[test]
    fn many_small_pictures_stay_within_their_bound() {
        let mut items = Vec::new();
        for number in 1..=15 {
            items.push(add("/", ElementKind::Slide, &[("layout", "Blank")]));
            let slide = format!("/slide[{number}]");
            for picture in 0..2 {
                // Any bytes may follow the signature.
                let digit = |value: usize| char::from(b'A' + value as u8);
                let tail = [digit(number % 26), digit(number / 26), digit(picture), 'A'];
                let tail = String::from_iter(tail);
                let source = format!("data:image/png;base64,iVBORw0KGgoA{tail}");
                let link = format!("https://example.org/{number}/{picture}");
                let props = [("src", source.as_str()), ("link", link.as_str())];
                items.push(add(&slide, ElementKind::Picture, &props));
            }
        }
        let (file, _) = replay(&items, BatchMode::Atomic);
        let out = within_limit(&file, usize::MAX);
        let bound = sum(&history::bounds(&out.items));
        assert_eq!(bound.parts, 45);
        for mode in [BatchMode::BestEffort, BatchMode::Atomic] {
            let (_, retained) = replay(&out.items, mode);
            assert!(retained <= bound.history, "{retained} {}", bound.history);
            assert!(bound.history < 2 * retained, "{retained} {}", bound.history);
        }
    }

    #[test]
    fn a_replay_changes_no_more_parts_than_a_patch_holds() {
        let picture = [("src", "data:image/png;base64,iVBORw0KGgo=")];
        let shared = [("src", "cid:/slide[1]/picture[1]")];
        for (props, fits) in [(&picture, false), (&shared, true)] {
            let mut items = vec![add("/", ElementKind::Slide, &[])];
            items.extend((0..4090).map(|_| add("/slide[1]", ElementKind::Picture, props)));
            let total = Bound {
                history: 0,
                ..sum(&history::bounds(&items))
            };
            assert_eq!(room(&total, usize::MAX), fits);
        }
    }

    /// Without room for more, a box looks as its first paragraph.
    #[test]
    fn paragraphs_yield_to_the_form_of_the_first_one() {
        let file = deck(&[1], "a,b");
        let text = Props::new().with(Key::wire("text"), "one\ntwo");
        let file = file.set("/slide[1]/shape[1]", text).unwrap();
        let center = Props::new().with(Key::wire("align"), "center");
        let first = "/slide[1]/shape[1]/paragraph[1]";
        let file = file.set(first, center).unwrap();
        for (limit, shape, centered) in [(usize::MAX, 1, 1), (1, 2, 2)] {
            let out = within_limit(&file, limit);
            let (output, _) = replay(&out.items, BatchMode::Atomic);
            let count = (1..=2).filter(|number| {
                let path = format!("/slide[1]/shape[{shape}]/paragraph[{number}]");
                let node = output.get(path.as_str()).unwrap();
                let mut format = node.view().format().unwrap();
                format.any(|p| p.key() == "align")
            });
            assert_eq!(count.count(), centered);
            let named = |text: &str| out.warnings.iter().any(|w| w.message().contains(text));
            assert_eq!(named("individual paragraph formatting"), centered == 2);
        }
    }

    #[test]
    fn descriptions_weigh_what_their_escapes_take() {
        let bound = |alt: &str| {
            let picture = [("src", "cid:/slide[1]/picture[1]"), ("alt", alt)];
            let mut items = vec![add("/slide[1]", ElementKind::Picture, &picture); 216];
            items[0] = add("/", ElementKind::Slide, &[]);
            sum(&history::bounds(&items)).history
        };
        assert!(bound(&"'".repeat(1400)) > 3 * bound(&"x".repeat(1400)));
    }
}
