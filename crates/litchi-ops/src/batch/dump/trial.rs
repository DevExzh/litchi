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

/// What a replay does with the items to weigh.
#[derive(Clone, Copy)]
#[cfg_attr(
    not(feature = "pptx"),
    allow(dead_code, reason = "other formats measure both modes alike")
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
/// item addresses something by a position that changes without it.
///
/// Without its optional items a dump is what it is without this function, and
/// is not tried again. That is also the result if the trials take too much
/// work, so optional items are only kept after a replay took them.
pub(super) fn settle(
    format: FileFormat,
    items: &mut Items,
    ranks: &mut Vec<u32>,
    near: bool,
    weigh: Weigh<'_>,
    omit: &mut dyn FnMut(&mut Items, u32, BatchItem<'static>),
) {
    let limits = SemanticLimits::default();
    let mut kept = ranks.iter().filter(|rank| **rank != 0).count();
    let room = limits.max_operations().saturating_sub(items.len() - kept);
    if kept > room {
        kept = room;
        cut(items, ranks, kept, omit);
    }
    if !near || kept == 0 {
        return;
    }
    let Ok(blank) = create(format) else { return };
    let all = |mode| {
        let stopped = false;
        weigh(&mut items.iter(), Replay { mode, stopped })
    };
    // The mode that retains more is the likelier one to refuse, so the other
    // need not run in vain. If both retain the same, one step is faster.
    let mut modes = [BatchMode::Atomic, BatchMode::BestEffort];
    if all(BatchMode::BestEffort) > all(BatchMode::Atomic) {
        modes.reverse();
    }
    let mut trials = Trials {
        blank,
        modes,
        weigh,
        work: 0,
        required: [None, None],
    };
    let mut first = true;
    for margin in MARGINS.into_iter().map(Some).chain([None]) {
        let Some(refusal) = trials.refused(items, ranks) else {
            return;
        };
        let spent = trials.work > WORK * limits.max_snapshot_bytes();
        kept = match (margin, refusal) {
            (None, _) | (_, Refusal::Always) => 0,
            _ if spent => 0,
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
            return;
        }
        first = false;
    }
}

/// Keep the optional items of the first `kept` ranks.
fn cut(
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
    /// The required items alone are refused as well.
    Always,
}

struct Trials<'a> {
    blank: File,
    weigh: Weigh<'a>,
    /// What the refused replays have retained so far.
    work: usize,
    modes: [BatchMode; 2],
    /// How the required items alone replay, atomically and in best effort.
    required: [Option<Outcome>; 2],
}

impl Trials<'_> {
    /// The mode that refuses the items, and where. Best effort does not count
    /// if it stops at the required items alone, and nor does an item that
    /// fails in the same way in them. If they stop an atomic replay, no
    /// other choice helps.
    fn refused(&mut self, items: &Items, ranks: &[u32]) -> Option<Refusal> {
        for mode in self.modes {
            let slot = usize::from(mode == BatchMode::BestEffort);
            if matches!(self.required[slot], Some(Err(_))) {
                continue;
            }
            let outcome = self.replay(&mut items.iter(), mode);
            // Best effort retains more, so it answers for the atomic mode too.
            let sound = mode == BatchMode::Atomic && matches!(self.required[1], Some(Ok(_)));
            let doubt = match &outcome {
                Ok(failed) => !failed.is_empty(),
                Err(_) => !sound,
            };
            if doubt && self.required[slot].is_none() {
                let required = items.iter().zip(ranks).filter(|(_, rank)| **rank == 0);
                self.required[slot] = Some(self.replay(&mut required.map(|r| r.0), mode));
                if matches!(self.required[slot], Some(Err(_))) {
                    if mode == BatchMode::Atomic {
                        return Some(Refusal::Always);
                    }
                    continue;
                }
            }
            let refused = match (outcome, &self.required[slot]) {
                (Err(at), _) => Some(at),
                (Ok(failed), required) => {
                    let new = |&at: &usize| {
                        let before = ranks[..at].iter().filter(|rank| **rank == 0).count();
                        ranks[at] != 0
                            || !matches!(required, Some(Ok(known)) if known.binary_search(&before).is_ok())
                    };
                    failed.into_iter().find(new).map(Some)
                },
            };
            if let Some(at) = refused {
                let stopped = at.is_some();
                let seen = &mut items[..at.unwrap_or(items.len())].iter();
                let work = (self.weigh)(seen, Replay { mode, stopped });
                // No replay retains more than the limit, whatever the measure
                // says.
                self.work += work.min(SemanticLimits::default().max_snapshot_bytes());
                return Some(Refusal::At(mode, at));
            }
        }
        None
    }

    fn replay(
        &self,
        items: &mut dyn Iterator<Item = &BatchItem<'static>>,
        mode: BatchMode,
    ) -> Outcome {
        match self.blank.batch(items, mode) {
            Ok(commit) if mode == BatchMode::Atomic => {
                let published = commit.file().publish(&mut std::io::sink());
                published.map(|_| Vec::new()).map_err(|_| None)
            },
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
