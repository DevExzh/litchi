//! Replay a dump in memory before it is handed out.
//!
//! A replay retains both sides of every edit and publishes its result under
//! its own limits. No estimate follows all of that, so a dump that comes near
//! a limit is tried with the code that `batch` runs. A format marks what its
//! dump can do without, and the least important of it is left out until the
//! replay succeeds.
use super::{BatchItem, FileFormat};
use crate::batch::ItemResult;
use crate::{BatchMode, Code, File, create, transaction::SemanticLimits};

type Items = Vec<BatchItem<'static>>;

/// The part of the measured room to leave free after each refused replay. The
/// measure is coarse, so it is trusted less each time. After one more refusal
/// only the required items are left.
const MARGINS: [usize; 4] = [16, 16, 4, 2];

/// How many times the refused replays of a dump may fill the history. A replay
/// takes time for all that it retains. The replays of the required items alone
/// do not count, as each mode needs one at most.
const WORK: usize = 2;

/// Space left after charging the required edits, then each optional edit
/// in priority order. A refusal leaves the remaining space unchanged.
pub(super) struct Budget(usize);

impl Budget {
    pub(super) fn history() -> Self {
        Self(SemanticLimits::default().max_snapshot_bytes())
    }

    fn repeated(self, count: usize) -> Self {
        Self(self.0.saturating_mul(count))
    }

    pub(super) fn take(&mut self, bytes: usize) -> bool {
        let Some(left) = self.0.checked_sub(bytes) else {
            return false;
        };
        self.0 = left;
        true
    }
}

/// How many times over the limit the required items must weigh to be tried
/// first. The measure is coarse, and below that they can still replay.
const FAR: usize = 2;

pub(super) fn far(bytes: usize, limit: usize) -> bool {
    bytes / FAR > limit
}

/// What a replay does with the items to weigh.
#[derive(Clone, Copy)]
#[cfg_attr(
    not(any(feature = "pptx", feature = "docx")),
    allow(dead_code, reason = "only DOCX and PPTX measure the modes separately")
)]
pub(super) struct Replay {
    pub(super) mode: BatchMode,
    /// It was refused at the item behind them.
    pub(super) stopped: bool,
}

/// A coarse measure of what the replay of some items retains, in bytes of the
/// history limit. It grows with each item.
pub(super) type Weigh<'a> =
    &'a dyn Fn(&mut dyn Iterator<Item = &BatchItem<'static>>, Replay) -> usize;

/// Which replay modes still need a decision after the format's bounds.
pub(super) struct Uncertain {
    pub(super) atomic: bool,
    pub(super) best_effort: bool,
}

impl From<bool> for Uncertain {
    fn from(near: bool) -> Self {
        Self {
            atomic: near,
            best_effort: near,
        }
    }
}

/// Leave optional items out of `items` until a new file of `format` takes
/// the rest.
///
/// `ranks` runs beside `items`: zero for a required item, and for the optional
/// items the numbers from one to their count, each of them once, the most
/// important first. The items with the highest ranks go first, so an item
/// needs a higher rank than every optional item that it depends on.
///
/// `near` says whether the replay can come near a limit. If it is false,
/// nothing is tried, and only the item limit is observed. It has to follow
/// what the replay writes and retains, not the number of commands: one
/// command can write an element for each of 16,384 columns. A dump that is
/// tried needlessly costs time, but one that is not tried can fail.
///
/// `omit` receives each item left out with its rank, after its removal. It
/// can change the remaining items but not their number or order. It does not
/// learn where the item stood, so an item may be optional only if no other
/// item addresses something by a position that changes without it. An optional
/// item must not make a required one fail either: apart from the limits, the
/// failure of a required item is taken as its own.
///
/// Without its optional items a dump is what it is without this function, and
/// is not tried again. That is also the result if the trials take too much
/// work, so optional items are only kept after a replay took them.
/// Returns true only if the final commands passed in every mode tried.
pub(super) fn settle(
    format: FileFormat,
    items: &mut Items,
    ranks: &mut Vec<u32>,
    near: impl Into<Uncertain>,
    weigh: Weigh<'_>,
    omit: &mut dyn FnMut(&mut Items, u32, BatchItem<'static>),
) -> bool {
    settle_with(format, items, ranks, near, false, weigh, omit)
}

/// A strict trial also checks the required sequence before returning it.
pub(super) fn settle_with(
    format: FileFormat,
    items: &mut Items,
    ranks: &mut Vec<u32>,
    near: impl Into<Uncertain>,
    strict: bool,
    weigh: Weigh<'_>,
    omit: &mut dyn FnMut(&mut Items, u32, BatchItem<'static>),
) -> bool {
    settle_checked(format, items, ranks, near, strict, weigh, omit).unwrap_or(false)
}

/// An error identifies the mode in which the required commands alone failed.
/// A later optional edit cannot repair that prefix.
pub(super) fn settle_checked(
    format: FileFormat,
    items: &mut Items,
    ranks: &mut Vec<u32>,
    near: impl Into<Uncertain>,
    strict: bool,
    weigh: Weigh<'_>,
    omit: &mut dyn FnMut(&mut Items, u32, BatchItem<'static>),
) -> Result<bool, BatchMode> {
    let limits = SemanticLimits::default();
    let mut kept = ranks.iter().filter(|rank| **rank != 0).count();
    let room = limits.max_operations().saturating_sub(items.len() - kept);
    if kept > room {
        kept = room;
        cut(items, ranks, kept, omit);
    }
    let near = near.into();
    if !(near.atomic || near.best_effort) || (kept == 0 && !strict) {
        return Ok(false);
    }
    try_replays(format, items, ranks, near, strict, weigh, omit, kept)
}

#[allow(
    clippy::too_many_arguments,
    reason = "the part of `settle_with` that does not depend on the type of `near`"
)]
fn try_replays(
    format: FileFormat,
    items: &mut Items,
    ranks: &mut Vec<u32>,
    near: Uncertain,
    strict: bool,
    weigh: Weigh<'_>,
    omit: &mut dyn FnMut(&mut Items, u32, BatchItem<'static>),
    mut kept: usize,
) -> Result<bool, BatchMode> {
    let Ok(blank) = create(format) else {
        return Ok(false);
    };
    let all = |mode| {
        let stopped = false;
        weigh(&mut items.iter(), Replay { mode, stopped })
    };
    // The mode that retains more is the likelier one to refuse, so the other
    // need not run in vain. If both retain the same, one step is faster.
    let mut modes = [
        near.atomic.then_some(BatchMode::Atomic),
        near.best_effort.then_some(BatchMode::BestEffort),
    ];
    if near.atomic && near.best_effort && all(BatchMode::BestEffort) > all(BatchMode::Atomic) {
        modes.reverse();
    }
    let mut trials = Trials {
        blank,
        modes,
        weigh,
        work: Budget::history().repeated(WORK),
        required: [None, None],
        strict,
        clean: false,
    };
    let mut first = true;
    for margin in MARGINS.into_iter().map(Some).chain([None]) {
        let Some(refusal) = trials.refused(items, ranks) else {
            if trials.required[1] == Some(false) {
                return Err(BatchMode::BestEffort);
            }
            return Ok(trials.clean);
        };
        if kept == 0 {
            return Ok(false);
        }
        kept = match (margin, refusal) {
            (None, _) | (_, Refusal::Always) => 0,
            // The items before the refused one show how much fits.
            (Some(margin), Refusal::At(mode, Some(at))) => {
                let before = |stopped| weigh(&mut items[..at].iter(), Replay { mode, stopped });
                let mut fits = before(true);
                let weight = |kept: usize| {
                    let items = items.iter().zip(&*ranks);
                    let mut items = items.filter(|i| *i.1 as usize <= kept).map(|i| i.0);
                    let stopped = false;
                    weigh(&mut items, Replay { mode, stopped })
                };
                let (mut low, mut high) = (0, kept);
                match fits.checked_sub(weight(0)) {
                    // The first refusal shows that the limit lies between
                    // the last step that went well and the refused one.
                    Some(room) if first => {
                        fits -= (room / margin).min(fits.saturating_sub(before(false)) / 2);
                    },
                    Some(room) => fits -= room / margin,
                    // The measure is wrong about the required items.
                    None => (low, high) = (kept / 2, 0),
                }
                while high > low + 1 {
                    let middle = low.midpoint(high);
                    if weight(middle) <= fits {
                        low = middle;
                    } else {
                        high = middle;
                    }
                }
                low
            },
            (Some(_), Refusal::At(_, None)) => kept / 2,
        };
        cut(items, ranks, kept, omit);
        if kept == 0 {
            if trials.required[0] == Some(false) {
                return Err(BatchMode::Atomic);
            }
            return Ok(strict && trials.refused(items, ranks).is_none());
        }
        first = false;
    }
    Ok(false)
}

/// Keep a contiguous optional suffix up to its first refused item. Only
/// use this when each item commits separately in both modes and cannot
/// affect the outcome of a preceding command. One trial then gives the
/// exact boundary even if the history estimate is conservative.
#[cfg(feature = "ppt")]
pub(super) fn settle_prefix(
    format: FileFormat,
    items: &Items,
    required: usize,
    near: bool,
) -> usize {
    let end = items.len().min(SemanticLimits::default().max_operations());
    if !near || end <= required {
        return end.max(required);
    }
    let Ok(blank) = create(format) else {
        return required;
    };
    match replay(&blank, &mut items[..end].iter(), BatchMode::Atomic) {
        Ok(failed) => failed.first().copied().unwrap_or(end),
        Err(at) => at.unwrap_or(required),
    }
    .max(required)
}

/// Without an outline, ODT best effort publishes each command on its
/// own. The first failure in an independent suffix identifies the exact
/// prefix to keep. A failure before the suffix leaves atomic mode to check.
#[cfg(feature = "odt")]
pub(super) fn odt_prefix(items: &[BatchItem<'static>], required: usize) -> Option<usize> {
    let blank = create(FileFormat::Odt).ok()?;
    // Without the suffix the same commands stop at the same place.
    if let Err(Some(at)) = replay(&blank, &mut items.iter(), BatchMode::Atomic)
        && at < required
    {
        return Some(required);
    }
    let end = match replay(&blank, &mut items.iter(), BatchMode::BestEffort) {
        Ok(failed) => failed.first().copied().unwrap_or(items.len()),
        Err(at) => at?,
    };
    (end >= required).then_some(end)
}

/// Keep the optional items of the first `kept` ranks.
pub(super) fn cut(
    items: &mut Items,
    ranks: &mut Vec<u32>,
    kept: usize,
    omit: &mut dyn FnMut(&mut Items, u32, BatchItem<'static>),
) {
    let mut omitted = Vec::new();
    let mut at = 0;
    items.retain_mut(|item| {
        let rank = ranks[at];
        at += 1;
        let keep = rank as usize <= kept;
        if !keep {
            omitted.push((rank, std::mem::take(item)));
        }
        keep
    });
    ranks.retain(|rank| *rank as usize <= kept);
    for (rank, item) in omitted {
        omit(items, rank, item);
    }
}

/// The items that failed while the replay went on, or where it stopped: at an
/// item, or as a whole when it is published.
type Outcome = Result<Vec<usize>, Option<usize>>;

enum Refusal {
    /// The mode, and where it stopped or what failed.
    At(BatchMode, Option<usize>),
    /// The required items alone were refused or the work budget ran out.
    Always,
}

struct Trials<'a> {
    blank: File,
    weigh: Weigh<'a>,
    /// Remaining work for refused replays.
    work: Budget,
    modes: [Option<BatchMode>; 2],
    /// Whether the required items alone stay within the limits, atomically and
    /// in best effort.
    required: [Option<bool>; 2],
    strict: bool,
    clean: bool,
}

impl Trials<'_> {
    /// The mode that refuses the items, and where. Best effort does not count
    /// if the required items alone stop it. If they stop an atomic replay, no
    /// other choice helps.
    fn refused(&mut self, items: &Items, ranks: &[u32]) -> Option<Refusal> {
        let limit = SemanticLimits::default().max_snapshot_bytes();
        let required = || {
            let items = items.iter().zip(ranks);
            items.filter(|(_, rank)| **rank == 0).map(|(item, _)| item)
        };
        self.clean = true;
        for mode in self.modes.into_iter().flatten() {
            if self.strict {
                #[cfg(feature = "xlsx")]
                if mode == BatchMode::BestEffort
                    && self.modes[0] == Some(BatchMode::Atomic)
                    && shared_import(self.blank.format(), items)
                {
                    // Every command already succeeded with the same commits.
                    continue;
                }
                let at = match replay(&self.blank, &mut items.iter(), mode) {
                    Ok(failed) if failed.is_empty() => continue,
                    Ok(failed) => failed.first().copied(),
                    Err(at) => at,
                };
                return Some(Refusal::At(mode, at));
            }
            let slot = usize::from(mode == BatchMode::BestEffort);
            let stopped = false;
            // Where even these stop, a replay of all items would be in vain.
            // DOC uses a worst-case bound for independent paragraph
            // edits. Even a large multiple can fit as an append run.
            // ODT has already tested the compressed estimate and groups
            // comments in atomic mode even when they were priced separately.
            if self.required[slot].is_none()
                && !matches!(self.blank.format(), Some(FileFormat::Doc | FileFormat::Odt))
                && far(
                    (self.weigh)(&mut required(), Replay { mode, stopped }),
                    limit,
                )
            {
                self.required[slot] = Some(replay(&self.blank, &mut required(), mode).is_ok());
            }
            if self.required[slot] != Some(false) {
                let at = match replay(&self.blank, &mut items.iter(), mode) {
                    Ok(failed) => {
                        self.clean &= failed.is_empty();
                        match failed.into_iter().find(|&at| ranks[at] != 0) {
                            None => continue,
                            at => at,
                        }
                    },
                    Err(at) => {
                        // The DOCX import and the optional ODT commands
                        // follow a completed prefix. When an item there stops
                        // replay, omitting them cannot change the result.
                        // Publication has no index.
                        if matches!(
                            self.blank.format(),
                            Some(FileFormat::Docx | FileFormat::Odt)
                        ) && at.is_some_and(|i| ranks[..=i].iter().all(|&r| r == 0))
                        {
                            self.required[slot] = Some(false);
                        }
                        // Best effort retains more, so it answers for the
                        // atomic mode too.
                        let sound = mode == BatchMode::Atomic && self.required[1] == Some(true);
                        if self.required[slot].is_none() && !sound {
                            self.required[slot] =
                                Some(replay(&self.blank, &mut required(), mode).is_ok());
                        }
                        at
                    },
                };
                if self.required[slot] != Some(false) {
                    let stopped = at.is_some();
                    let seen = &mut items[..at.unwrap_or(items.len())].iter();
                    // No replay retains more than the limit, whatever the
                    // measure says.
                    let cost = (self.weigh)(seen, Replay { mode, stopped }).min(limit);
                    if !self.work.take(cost) {
                        return Some(Refusal::Always);
                    }
                    return Some(Refusal::At(mode, at));
                }
            }
            self.clean = false;
            if mode == BatchMode::Atomic {
                return Some(Refusal::Always);
            }
        }
        None
    }
}

/// An XLSX import and ordinary sheet settings take the same route in
/// both modes. Only scalar cells can change how rows are grouped here.
/// Exclude conditional formats, whose data bars can join an atomic edit.
#[cfg(feature = "xlsx")]
fn shared_import(format: Option<FileFormat>, items: &[BatchItem<'_>]) -> bool {
    let mut packed = false;
    format == Some(FileFormat::Xlsx)
        && items.iter().all(|item| match item.kind.as_deref() {
            Some("cells") => {
                packed = true;
                true
            },
            Some("sheet" | "table" | "namedrange" | "dataValidation") => true,
            None if item.dump_version.is_some() => true,
            None => item.path.as_deref().is_some_and(|path| {
                path == "/"
                    || path.strip_prefix("/sheet[").is_some_and(|sheet| {
                        sheet.split_once("]/").is_none_or(|(_, at)| {
                            at.starts_with("row[") || at.starts_with("col[") || at.contains(':')
                        })
                    })
            }),
            _ => false,
        })
        && packed
}

/// The modes in which the original commands can be replayed. A more
/// compact encoding may gain a mode, but no addition may lose one.
#[cfg(feature = "xlsx")]
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Modes {
    Atomic,
    BestEffort,
    Both,
}

#[cfg(feature = "xlsx")]
impl Modes {
    pub(super) fn of(format: FileFormat, items: &[BatchItem<'static>]) -> Option<Self> {
        let blank = create(format).ok()?;
        let atomic = replay(&blank, &mut items.iter(), BatchMode::Atomic);
        if shared_import(Some(format), items) {
            match &atomic {
                Ok(failed) if failed.is_empty() => return Some(Self::Both),
                // A limit at the same native edit is fatal in both modes.
                // Publication failures have no item and need the other check.
                Err(Some(_)) => return None,
                _ => {},
            }
        }
        match (
            atomic.is_ok_and(|failed| failed.is_empty()),
            passes(&blank, items, BatchMode::BestEffort),
        ) {
            (true, true) => Some(Self::Both),
            (true, false) => Some(Self::Atomic),
            (false, true) => Some(Self::BestEffort),
            (false, false) => None,
        }
    }

    pub(super) fn accepts(self, format: FileFormat, items: &[BatchItem<'static>]) -> bool {
        create(format).is_ok_and(|blank| {
            (self == Self::BestEffort || passes(&blank, items, BatchMode::Atomic))
                && (self == Self::Atomic || passes(&blank, items, BatchMode::BestEffort))
        })
    }
}

#[cfg(any(feature = "xlsx", feature = "docx"))]
pub(super) fn passes(blank: &File, items: &[BatchItem<'static>], mode: BatchMode) -> bool {
    replay(blank, &mut items.iter(), mode).is_ok_and(|failed| failed.is_empty())
}

#[cfg(feature = "xlsx")]
pub(super) fn accepts(format: FileFormat, items: &[BatchItem<'static>]) -> bool {
    Modes::Both.accepts(format, items)
}

/// Whether a new file takes the items in one step without reaching a limit.
#[cfg(feature = "pptx")]
pub(super) fn fits(format: FileFormat, items: &[BatchItem<'static>]) -> bool {
    create(format).is_ok_and(|blank| replay(&blank, &mut items.iter(), BatchMode::Atomic).is_ok())
}

fn replay(
    blank: &File,
    items: &mut dyn Iterator<Item = &BatchItem<'static>>,
    mode: BatchMode,
) -> Outcome {
    #[cfg(test)]
    REPLAYS.set(REPLAYS.get() + 1);
    match blank.batch(items, mode) {
        Ok(commit) if mode == BatchMode::Atomic => {
            let published = commit.file().publish(&mut std::io::sink());
            published.map(|_| Vec::new()).map_err(|_| None)
        },
        // A limit ends best effort as well, so these failures are others.
        Ok(commit) => {
            let results = commit.value().iter().enumerate();
            let failed = results.filter(|(_, r)| matches!(r, ItemResult::Failed(_)));
            Ok(failed.map(|(at, _)| at).collect())
        },
        Err(error) => match error.item() {
            Some(at) if error.code() != Code::LimitExceeded => Ok(vec![at]),
            at => Err(at),
        },
    }
}

#[cfg(test)]
thread_local! {
    /// The replays of this test so far.
    pub(super) static REPLAYS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// However many items there are, five refusals after two replays each and the
/// required items once in each mode are the most.
#[cfg(test)]
#[test]
fn the_number_of_replays_does_not_grow_with_the_items() {
    for format in [
        #[cfg(feature = "doc")]
        FileFormat::Doc,
        #[cfg(feature = "docx")]
        FileFormat::Docx,
        #[cfg(feature = "odt")]
        FileFormat::Odt,
        #[cfg(feature = "ods")]
        FileFormat::Ods,
        #[cfg(feature = "pptx")]
        FileFormat::Pptx,
        #[cfg(feature = "xlsx")]
        FileFormat::Xlsx,
    ] {
        for count in [1, 40, 400] {
            for weight in [0, 1 << 20, usize::MAX] {
                let mut item = BatchItem::new("set");
                item.path = Some("/nothing[9]".into());
                item.props = Some(crate::Props::new().with(crate::Key::wire("text"), "x"));
                let mut items = vec![item; count + 1];
                REPLAYS.set(0);
                settle(
                    format,
                    &mut items,
                    &mut (0..=count as u32).collect(),
                    true,
                    &|items, _| items.count().saturating_mul(weight),
                    &mut |_, _, _| {},
                );
                assert_eq!(items.len(), 1);
                assert!((1..=12).contains(&REPLAYS.get()), "{format:?} {count}");
            }
        }
    }
}

#[cfg(all(test, feature = "xlsx"))]
mod tests {
    use super::*;
    use crate::{Key, Props};

    fn set(path: &'static str) -> BatchItem<'static> {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::new().with(Key::wire("value"), 1));
        item
    }

    #[test]
    fn the_least_important_items_go_until_the_replay_succeeds() {
        // The new file has no ninth sheet.
        for (near, bad, rest) in [(true, 3, 3), (true, 1, 1), (false, 3, 4)] {
            let mut items = vec![set("/sheet[1]/A1"), set("/sheet[1]/A2")];
            items.push(set("/sheet[1]/A3"));
            items.insert(bad.min(3), set("/sheet[9]/A1"));
            let mut ranks = vec![0, 1, 2, 3];
            let mut omitted = Vec::new();
            settle(
                FileFormat::Xlsx,
                &mut items,
                &mut ranks,
                near,
                &|items, _| items.count(),
                &mut |_, rank, _| omitted.push(rank),
            );
            assert_eq!((items.len(), ranks.len()), (rest, rest));
            omitted.sort_unstable();
            assert_eq!(omitted, (rest as u32..4).collect::<Vec<_>>());
        }
    }

    #[test]
    fn an_item_that_fails_in_any_case_costs_no_others() {
        let mut items = vec![set("/sheet[9]/A1"), set("/sheet[1]/A1")];
        settle(
            FileFormat::Xlsx,
            &mut items,
            &mut vec![0, 1],
            true,
            &|items, _| items.count(),
            &mut |_, _, _| {},
        );
        assert_eq!(items.len(), 2);
    }

    #[test]
    fn costly_trials_end_with_the_required_items() {
        // Each trial leaves out one of the three items that fail.
        for (weight, rest) in [(0, 2), (usize::MAX, 1)] {
            let mut items = vec![set("/sheet[1]/A1"), set("/sheet[1]/A2")];
            items.extend((0..3).map(|_| set("/sheet[9]/A1")));
            settle(
                FileFormat::Xlsx,
                &mut items,
                &mut (0..5).collect(),
                true,
                &|_, _| weight,
                &mut |_, _, _| {},
            );
            assert_eq!(items.len(), rest);
        }
    }
}

#[cfg(all(test, feature = "xlsx"))]
#[test]
fn a_failed_required_sequence_needs_another_plan() {
    let mut item = BatchItem::new("set");
    item.path = Some("/sheet[9]/A1".into());
    item.props = Some(crate::Props::from_wire([("value", "1")]));
    let mut items = vec![item.clone(), item];
    assert!(Modes::of(FileFormat::Xlsx, &items).is_none());
    assert!(!settle_with(
        FileFormat::Xlsx,
        &mut items,
        &mut vec![0, 1],
        true,
        true,
        &|i, _| i.count(),
        &mut |_, _, _| {}
    ));
    assert_eq!(items.len(), 1);
}

#[cfg(all(test, feature = "docx"))]
#[test]
fn a_refused_docx_prefix_needs_no_second_replay() {
    // Best effort keeps going past the invalid items until the item limit.
    let count = SemanticLimits::default().max_operations() + 1;
    let mut items = vec![BatchItem::new("add"); count];
    items.push(crate::format::docx::stories::Stories::descriptor());
    let mut ranks = vec![0; count];
    ranks.push(1);
    let mut trials = Trials {
        blank: create(FileFormat::Docx).unwrap(),
        modes: [Some(BatchMode::BestEffort), Some(BatchMode::Atomic)],
        weigh: &|_, _| 1,
        work: Budget::history().repeated(WORK),
        required: [None, None],
        strict: false,
        clean: false,
    };
    REPLAYS.set(0);
    assert!(trials.refused(&items, &ranks).is_none());
    assert_eq!(trials.required[1], Some(false));
    assert_eq!(REPLAYS.get(), 2, "once per mode");
}

#[cfg(all(test, feature = "docx"))]
#[test]
fn only_the_uncertain_docx_mode_runs() {
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let mut paragraph = BatchItem::new("add");
        paragraph.parent = Some("/body".into());
        paragraph.kind = Some("paragraph".into());
        let mut items = vec![super::meta(), paragraph];
        REPLAYS.set(0);
        settle(
            FileFormat::Docx,
            &mut items,
            &mut vec![0, 1],
            Uncertain {
                atomic: mode == BatchMode::Atomic,
                best_effort: mode == BatchMode::BestEffort,
            },
            &|_, replay| if replay.mode == mode { 1 } else { usize::MAX },
            &mut |_, _, _| {},
        );
        assert_eq!(items.len(), 2);
        assert_eq!(REPLAYS.get(), 1, "{mode:?}");
    }
}
