//! Speculative worksheet runs. If a run fails, publish its left half
//! before even trying the right half. Singletons use ordinary dispatch,
//! including its warning policy, savepoint and wire error attribution.

use super::{
    Applied, BatchItem, BatchMode, Edit, ItemResult, Options, Result, Verb, apply_item, fatal,
};
use litchi_core::FileFormat;

#[derive(Clone, Copy)]
pub(super) enum Run {
    Rows,
    Drawing,
}

impl Run {
    pub(super) fn start(item: &BatchItem<'_>) -> Option<Self> {
        let verb = Verb::of(item);
        if verb == Verb::Add {
            let kind = item.kind.as_deref()?;
            return (kind.eq_ignore_ascii_case("picture") || kind.eq_ignore_ascii_case("shape"))
                .then_some(Self::Drawing);
        }
        let (_, last) = item.path.as_deref()?.rsplit_once('/')?;
        if verb == Verb::Set && last.starts_with("row[") {
            return Some(Self::Rows);
        }
        let (name, _) = last.split_once('[')?;
        (matches!(verb, Verb::Set | Verb::Remove)
            && (name.eq_ignore_ascii_case("picture") || name.eq_ignore_ascii_case("shape")))
        .then_some(Self::Drawing)
    }

    pub(super) fn accepts(self, item: &BatchItem<'_>) -> bool {
        if matches!(self, Self::Drawing) {
            return matches!(Self::start(item), Some(Self::Drawing));
        }
        matches!(Verb::of(item), Verb::Set)
            && item
                .path
                .as_deref()
                .and_then(|p| p.rsplit_once('/'))
                .is_some_and(|(_, last)| {
                    last.starts_with("row[") || litchi_sheet::Cell::from_a1(last).is_ok()
                })
    }

    pub(super) fn apply(
        self,
        edit: &mut Edit,
        items: &[BatchItem<'_>],
        options: &Options,
        results: &mut Vec<ItemResult>,
    ) -> Result<()> {
        if let [item] = items {
            let index = results.len();
            let result = apply_item(
                Some(FileFormat::Xlsx),
                edit,
                Verb::of(item),
                item,
                options.unsupported,
                index,
            )
            .map_err(|error| error.with_item(index));
            results.push(match result {
                Ok(applied) => ItemResult::Applied(applied),
                Err(error) if options.mode == BatchMode::BestEffort && !fatal(&error) => {
                    ItemResult::Failed(error)
                },
                Err(error) => return Err(error),
            });
        } else if let Some(outcomes) = edit.xlsx_group(
            items,
            match self {
                Self::Rows => crate::format::xlsx::row_batch,
                Self::Drawing => crate::format::xlsx::drawing_batch,
            },
        ) {
            results.extend(outcomes.into_iter().map(|(changed, path)| {
                ItemResult::Applied(Applied {
                    changed,
                    path,
                    warnings: Box::default(),
                    found: 0,
                })
            }));
        } else {
            let (left, right) = items.split_at(items.len() / 2);
            self.apply(edit, left, options, results)?;
            self.apply(edit, right, options, results)?;
        }
        Ok(())
    }
}
