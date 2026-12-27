//! Replay a dump in memory before it is handed out.
//!
//! A replay retains both sides of every edit and publishes its result under
//! its own limits. No estimate follows all of that, so a dump that comes near
//! a limit is tried with the code that `batch` runs. A format marks what its
//! dump can do without, and the least important of it is left out until the
//! replay succeeds.
use super::{BatchItem, FileFormat};
use crate::batch::ItemResult;
use crate::{BatchMode, File, create, transaction::SemanticLimits};

type Items = Vec<BatchItem<'static>>;

/// The part of the measured room to leave free after each refused replay. The
/// measure is coarse, so it is trusted less each time. After one more refusal
/// only the required items are left.
const MARGINS: [usize; 3] = [16, 4, 2];

/// A coarse measure of what the replay of some items retains, which grows with
/// each item. Only its proportions matter here, so any unit will do.
pub(super) type Weigh<'a> = &'a dyn Fn(&mut dyn Iterator<Item = &BatchItem<'static>>) -> usize;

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
/// Returns false if even the required items fail in either mode. In that
/// case only the required items remain, ready for an alternate encoding.
pub(super) fn settle(
    format: FileFormat,
    items: &mut Items,
    ranks: &mut Vec<u32>,
    near: bool,
    weigh: Weigh<'_>,
    omit: &mut dyn FnMut(&mut Items, u32, BatchItem<'static>),
) -> bool {
    let mut kept = ranks.iter().filter(|rank| **rank != 0).count();
    let room = SemanticLimits::default()
        .max_operations()
        .saturating_sub(items.len() - kept);
    if kept > room {
        kept = room;
        cut(items, ranks, kept, omit);
    }
    if !near || items.len() > SemanticLimits::default().max_operations() {
        return items.len() <= SemanticLimits::default().max_operations();
    }
    let Ok(blank) = create(format) else {
        return false;
    };
    for margin in MARGINS.into_iter().map(Some).chain([None]) {
        let Some(refusal) = refused(&blank, items) else {
            return true;
        };
        if kept == 0 {
            return false;
        }
        kept = match (margin, refusal) {
            (None, _) => 0,
            // The items before the refused one show how much fits.
            (Some(margin), Some(at)) => {
                let fits = weigh(&mut items[..at].iter());
                let fits = fits - fits / margin;
                let weight = |kept: usize| {
                    let items = items.iter().zip(&*ranks);
                    weigh(&mut items.filter(|i| *i.1 as usize <= kept).map(|i| i.0))
                };
                let (mut low, mut high) = (0, kept);
                while high - low > 1 {
                    let middle = low.midpoint(high);
                    if weight(middle) <= fits {
                        low = middle;
                    } else {
                        high = middle;
                    }
                }
                low
            },
            (Some(_), None) => kept / 2,
        };
        cut(items, ranks, kept, omit);
    }
    refused(&blank, items).is_none()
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

/// Check a required sequence before selecting a more compact encoding.
/// Both modes must accept it, even when none of its commands is optional.
pub(super) fn accepts(format: FileFormat, items: &[BatchItem<'static>]) -> bool {
    create(format).is_ok_and(|blank| refused(&blank, items).is_none())
}

/// Where a replay is refused: at an item, or as a whole when it is
/// published. Each mode can retain a different amount of history.
fn refused(blank: &File, items: &[BatchItem<'static>]) -> Option<Option<usize>> {
    match blank.batch(items, BatchMode::Atomic) {
        Err(error) => return Some(error.item()),
        Ok(commit) => {
            if commit.file().publish(&mut std::io::sink()).is_err() {
                return Some(None);
            }
        },
    }
    match blank.batch(items, BatchMode::BestEffort) {
        Err(error) => Some(error.item()),
        Ok(commit) => commit
            .value()
            .iter()
            .position(|result| matches!(result, ItemResult::Failed(_)))
            .map(Some),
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
                &|items| items.count(),
                &mut |_, rank, _| omitted.push(rank),
            );
            assert_eq!((items.len(), ranks.len()), (rest, rest));
            omitted.sort_unstable();
            assert_eq!(omitted, (rest as u32..4).collect::<Vec<_>>());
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
    assert!(!settle(
        FileFormat::Xlsx,
        &mut items,
        &mut vec![0, 1],
        true,
        &|i| i.count(),
        &mut |_, _, _| {}
    ));
    assert_eq!(items.len(), 1);
}
