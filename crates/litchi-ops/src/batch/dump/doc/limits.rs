//! What a DOC dump leaves out near the limits of its replay.
//!
//! The extra paragraph settings go first and the sections next. The text
//! behind a break has a command of its own, and without the break it belongs
//! to the command that adds the paragraph. So a dump with fewer sections is
//! read from the document again, which keeps every text at its place.
use super::super::{BatchItem, Dump, trial};
use super::{Code, Error, FileFormat, Props, SemanticLimits, paragraphs};
use crate::error::Result;

/// Return `dump`, or what fits of it. `again` reads the document again with
/// the first sections only.
pub(in crate::batch::dump) fn settle(
    mut dump: Dump,
    again: &dyn Fn(usize) -> Result<Dump>,
) -> Result<Dump> {
    let (near, single) = near_limit(&dump.items);
    if !near {
        return Ok(dump);
    }
    let sections = breaks(&dump.items);
    if sections == 0 {
        fit(&mut dump, false);
        return Ok(dump);
    }
    let full = if single {
        Vec::new()
    } else {
        dump.items.clone()
    };
    let Some(mut left) = fit(&mut dump, !single) else {
        return Ok(dump);
    };
    let mut plain = again(0)?;
    let mut both = false;
    if !single {
        // Where the dump without sections replays in one mode only, no more
        // is asked of the sections.
        let mut required = Dump {
            items: plain.items.clone(),
            warnings: Vec::new(),
        };
        required.items.retain(|item| !paragraphs::is_extra(item));
        both = fit(&mut required, true).is_none();
        if !both {
            dump.items = full;
            match fit(&mut dump, false) {
                None => return Ok(dump),
                Some(items) => left = items,
            }
        }
    }
    // A section takes a command for its break and one for the text behind it.
    let keep = left.saturating_sub(plain.items.len()) / 2;
    for keep in [keep, keep / 2] {
        if (1..sections).contains(&keep) {
            let mut fewer = again(keep)?;
            if fit(&mut fewer, both).is_none() {
                return Ok(fewer);
            }
        }
    }
    fit(&mut plain, false);
    Ok(plain)
}

fn is_break(item: &BatchItem<'_>) -> bool {
    item.kind.as_deref() == Some("section")
}

fn breaks(items: &[BatchItem<'_>]) -> usize {
    items.iter().filter(|item| is_break(item)).count()
}

/// Leave out the extra paragraph settings that do not fit. If more has to go,
/// return how many commands fit; `dump` is then of no use. With `both`, the
/// replay has to succeed in both modes, whatever else it needs.
fn fit(dump: &mut Dump, both: bool) -> Option<usize> {
    let mut ranks = vec![0; dump.items.len()];
    // The text and its marks, the sections with their stories, the extras.
    let mut parts = [Vec::new(), Vec::new(), Vec::new()];
    let mut later = false;
    for (at, item) in dump.items.iter().enumerate().skip(1) {
        let parent = item.parent.as_deref().unwrap_or_default();
        let place = item.path.as_deref().unwrap_or(parent);
        let section = place.starts_with("/section[");
        if matches!(item.kind.as_deref(), Some("header" | "footer")) {
            later = section && place != "/section[1]";
        }
        let story = place.starts_with("/header[") || place.starts_with("/footer[");
        let part = if paragraphs::is_extra(item) {
            2
        } else {
            usize::from(is_break(item) || section || later && story)
        };
        parts[part].push(at);
    }
    let [text, sections, extras] = parts;
    let text = if both { text } else { Vec::new() };
    let needed = text.len() + sections.len();
    let order = text.into_iter().chain(sections).chain(extras);
    for (rank, at) in (1..).zip(order) {
        ranks[at] = rank;
    }
    let (mut lost, mut skipped) = (false, false);
    trial::settle(
        FileFormat::Doc,
        &mut dump.items,
        &mut ranks,
        true,
        &|items| history(items).best_effort,
        &mut |_, rank, _| {
            lost |= rank as usize <= needed;
            skipped = true;
        },
    );
    if lost {
        return Some(dump.items.len());
    }
    if skipped {
        let message = "dump skipped extra DOC paragraph formatting and marks to keep replay within its limits";
        dump.warnings
            .push(Error::new(Code::UnsupportedProperty, message).with_format(FileFormat::Doc));
    }
    None
}

/// Whether a replay can come near a limit, and whether it can only succeed as
/// one step. A dump that no replay in best effort takes needs no trial for
/// that mode.
fn near_limit(items: &[BatchItem<'static>]) -> (bool, bool) {
    let limits = SemanticLimits::default();
    let bytes = limits.max_snapshot_bytes();
    let all = history(&mut items.iter());
    let needed = |item: &&BatchItem<'_>| !is_break(item) && !paragraphs::is_extra(item);
    // A replay is refused where the measure for best effort shows 1.05 to 1.21
    // times the limit, and that for one step the limit itself or more.
    let single = history(&mut items.iter().filter(needed)).best_effort > bytes / 2 * 3;
    let near = all.atomic > bytes / 2
        || all.operations > limits.max_operations() / 2
        || !single && all.best_effort > bytes / 5 * 4;
    (near, single)
}

/// About what a replay retains in each mode, and the values it assigns.
#[derive(Default)]
struct History {
    best_effort: usize,
    atomic: usize,
    operations: usize,
}

/// Every edit keeps the file before and after it, and makes the file larger.
/// As one step, commands of the same kind in a row share an edit.
fn history(items: &mut dyn Iterator<Item = &BatchItem<'static>>) -> History {
    let mut all = History::default();
    let (mut single, mut joined) = (24_000, 48_000);
    let mut last = Kind::Other;
    for item in items {
        let props = item.props.as_ref();
        let text = props.into_iter().flat_map(Props::iter);
        let text = 2 * text
            .map(|(_, v)| v.as_text().map_or(0, str::len))
            .sum::<usize>()
            + item.doc_fonts.as_deref().map_or(0, str::len);
        let kind = Kind::of(item, last);
        if kind == Kind::Definition {
            single += text + 300;
        } else {
            single += text + 4_500;
            all.best_effort = all.best_effort.saturating_add(2 * single);
        }
        joined += text;
        let mut kept = text;
        if !kind.joins(last) {
            joined += 2_000;
            kept = joined;
        }
        all.atomic = all.atomic.saturating_add(2 * kept);
        last = kind;
        // One command can address many paragraphs.
        let path = item.path.as_deref().unwrap_or_default();
        let targets = 1 + path.matches(", ").count();
        all.operations += targets * props.map_or(1, |props| props.len().max(1));
    }
    all
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Kind {
    /// A style or a list definition. In both modes they share an edit.
    Definition,
    Paragraph,
    /// The first run, written with its new paragraph.
    FirstRun,
    Section,
    Layout,
    Other,
}

impl Kind {
    fn of(item: &BatchItem<'_>, last: Self) -> Self {
        let parent = item.parent.as_deref();
        let path = item.path.as_deref().unwrap_or_default();
        let body = parent == Some("/body");
        match item.kind.as_deref() {
            Some("paragraph") if body => Self::Paragraph,
            Some("section") if body => Self::Section,
            _ if [parent.unwrap_or_default(), path]
                .iter()
                .any(|place| place.starts_with("/styles") || place.starts_with("/numbering")) =>
            {
                Self::Definition
            },
            None if last == Self::Paragraph && path.ends_with("/r[1]") => Self::FirstRun,
            // A run or several paragraphs take an edit of their own.
            None if path.starts_with("/body/p[")
                && !path.contains([',', '>'])
                && !path.contains("/r[") =>
            {
                Self::Layout
            },
            _ => Self::Other,
        }
    }

    fn joins(self, last: Self) -> bool {
        match self {
            Self::Other => false,
            Self::FirstRun => true,
            Self::Paragraph => matches!(last, Self::Paragraph | Self::FirstRun),
            _ => self == last,
        }
    }
}
