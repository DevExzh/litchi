//! Iterate the remaining effective column records without expanding widths.
use super::{Column, Columns, Index};

impl<'a> Columns<'a> {
    /// The first remaining column and inclusive end of each stored range.
    #[doc(hidden)]
    pub fn bands(self) -> impl Iterator<Item = (Column<'a>, Index)> {
        let from = self.front;
        let to = self.back;
        let ranges = if self.remaining == 0 {
            &[][..]
        } else {
            &self.ranges[self.front_range..=self.back_range]
        };
        ranges.iter().map(move |range| {
            let first = range.first.max(from.unwrap_or(Index::FIRST));
            let last = range.last.min(to.unwrap_or(Index::LAST));
            (Column::new(first, Some(range)), last)
        })
    }
}

impl Column<'_> {
    /// A key for comparing column styles within one worksheet.
    #[doc(hidden)]
    pub fn style_key(self) -> impl Copy + Eq + std::hash::Hash + use<> {
        self.stored.and_then(|c| c.properties.style)
    }
}

#[cfg(test)]
#[test]
fn bands_respect_the_remaining_iterator_and_gaps() {
    use super::{Flags, Outline, Properties, Stored};
    let range = |first, last| Stored {
        first: Index::new(first).unwrap(),
        last: Index::new(last).unwrap(),
        properties: Properties {
            width: None,
            style: None,
            flags: Flags::empty(),
            outline: Outline::NONE,
        },
    };
    let ranges = [range(0, 5), range(9, 9), range(12, 16_383)];
    let mut cols = Columns::new(&ranges);
    cols.next();
    cols.next_back();
    let mut bands = cols.bands().map(|(c, last)| (c.index().get(), last.get()));
    assert_eq!(bands.next(), Some((1, 5)));
    assert_eq!(bands.next(), Some((9, 9)));
    assert_eq!(bands.next(), Some((12, 16_382)));
    assert_eq!(bands.next(), None);
    let mut cols = Columns::new(&ranges[1..2]);
    cols.next_back();
    assert_eq!(cols.bands().count(), 0);
}
