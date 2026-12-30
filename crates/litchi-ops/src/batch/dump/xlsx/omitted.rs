//! What a dump leaves out, by sheet and kind.
use super::super::{Code, Error, Out};
use super::{BatchItem, Key};

impl super::Drawings {
    // Wait for the last sheet and its attachments before spending any room
    // on a vector. An upgrade gives back only its own preview's bytes.
    pub(super) fn select_sources(
        &mut self,
        book: &crate::format::xlsx::Node<'_>,
        warnings: &mut Vec<Error>,
    ) {
        if self.pictures.is_empty() {
            return;
        }
        let eager = std::cell::OnceCell::new();
        let parts = book.picture_parts(&eager);
        let mut removed = false;
        for group in self.pictures.chunk_by(|a, b| a.0 == b.0) {
            let sheet = group[0].0;
            let mut skipped = false;
            let mut omitted = [(0usize, 0); 2];
            for (_, at, picture) in group {
                let props = &mut self.items[*at].2;
                let Some((src, loss)) = parts.as_ref().and_then(|parts| {
                    parts.worksheet_source(picture, &mut self.media, &mut self.bytes)
                }) else {
                    *props = super::Props::new();
                    skipped = true;
                    removed = true;
                    continue;
                };
                props.retain(&mut |k, _| k != "src");
                props.push(Key::wire("src"), src);
                let Some(loss) = loss else {
                    continue;
                };
                let (count, first) =
                    &mut omitted[usize::from(loss == crate::format::picture_source::dump::SOURCE)];
                if *count == 0 {
                    *first = picture.ordinal;
                }
                *count += 1;
            }
            picture_warnings(sheet, omitted, warnings);
            if skipped {
                warnings.push(Error::new(
                    Code::UnsupportedElement,
                    format!("dump skipped pictures on /sheet[{sheet}]"),
                ));
            }
        }
        if removed {
            self.items.retain(|(_, kind, props)| {
                *kind != super::ElementKind::Picture || !props.is_empty()
            });
        }
    }
}

/// Report each kind of picture loss once, identifying the first affected anchor.
fn picture_warnings(index: usize, omitted: [(usize, usize); 2], warnings: &mut Vec<Error>) {
    use crate::format::picture_source::dump::{PREVIEW, SOURCE};
    for ((count, first), reason) in omitted.into_iter().zip([PREVIEW, SOURCE]) {
        if count != 0 {
            let plural = if count == 1 { "" } else { "s" };
            warnings.push(Error::new(Code::UnsupportedProperty,
                    format!("dump omitted content from {count} picture{plural} ({reason}), first at /sheet[{index}]/picture[{first}]")).with_property_wire("picture"));
        }
    }
}

/// One kind of content left out of a sheet, or of the workbook as sheet 0.
struct Omission {
    sheet: usize,
    what: &'static str,
    /// How many items are known to be left out, and the first of them.
    count: usize,
    first: String,
    /// The rank of the first, if it came from the trial.
    rank: u32,
    /// Whether there are others that the reader did not count.
    more: bool,
}

#[derive(Default)]
pub(super) struct Omissions(Vec<Omission>);

impl Omissions {
    /// The whole kind, or a setting that a sheet has once.
    pub(super) fn note(&mut self, sheet: usize, what: &'static str) {
        self.count(sheet, what, 0, &String::new);
    }

    /// Add `count` items, or zero for an unknown number.
    pub(super) fn count(
        &mut self,
        sheet: usize,
        what: &'static str,
        count: usize,
        first: &dyn Fn() -> String,
    ) {
        self.count_ranked(u32::MAX, sheet, what, count, first);
    }

    /// Each try of a replay leaves out what stands before the items left out
    /// so far, so the lowest rank names the first.
    #[inline(never)]
    pub(super) fn count_ranked(
        &mut self,
        rank: u32,
        sheet: usize,
        what: &'static str,
        count: usize,
        first: &dyn Fn() -> String,
    ) {
        let mut known = self.0.iter_mut().rev();
        match known.find(|o| o.sheet == sheet && o.what == what) {
            Some(omission) => {
                if rank < omission.rank || (omission.count == 0 && count != 0) {
                    omission.first = first();
                    omission.rank = rank;
                }
                omission.count += count;
                omission.more |= count == 0;
            },
            None => self.0.push(Omission {
                sheet,
                what,
                count,
                first: first(),
                rank,
                more: count == 0,
            }),
        }
    }

    /// Count the individual targets of one grouped command.
    pub(super) fn command(
        &mut self,
        rank: u32,
        sheet: usize,
        what: &'static str,
        item: &BatchItem<'_>,
    ) {
        if what == "merged ranges"
            && let Some(list) = item
                .props
                .as_ref()
                .and_then(|p| p.get(Key::wire("merge")))
                .and_then(crate::PropValue::as_text)
        {
            let first = list.split(',').next().unwrap_or_default();
            self.count_ranked(rank, sheet, what, list.split(',').count(), &|| {
                format!("/sheet[{sheet}]/{first}")
            });
            return;
        }
        let count = if item.kind.as_deref() == Some("cells") {
            super::blocks::count(item)
        } else {
            super::extent(item)
        };
        self.count_ranked(rank, sheet, what, count, &|| place(item));
    }

    pub(super) fn emit(mut self, out: &mut Out) {
        self.0.sort_by_key(|omission| omission.sheet);
        out.warnings.extend(self.0.iter().map(Omission::warning));
    }
}

impl Omission {
    fn warning(&self) -> Error {
        let Self {
            sheet,
            what,
            count,
            first,
            more,
            ..
        } = self;
        let mut text = format!("dump skipped XLSX {what}");
        if *sheet != 0 {
            text += &format!(" on /sheet[{sheet}]");
        }
        if *count != 0 {
            text += &if *more {
                format!(" (at least {count}, such as {first})")
            } else {
                format!(" ({count}, first at {first})")
            };
        }
        Error::new(Code::UnsupportedProperty, text)
    }
}

/// The path of what a command sets or adds.
pub(super) fn place(item: &BatchItem<'_>) -> String {
    if let Some(path) = &item.path {
        if item.kind.as_deref() == Some("cells")
            && let Some((key, _)) = item
                .props
                .as_ref()
                .and_then(|props| props.as_slice().first())
            && let Some((at, _)) = key.as_str().split_once('.')
        {
            return format!("{path}/{at}");
        }
        return path.to_string();
    }
    let parent = item.parent.as_deref().unwrap_or_default();
    let props = item.props.iter().flat_map(|props| props.iter());
    let mut found =
        props.filter(|(key, _)| matches!(key.as_str(), "ref" | "range" | "name" | "row" | "col"));
    let kind = item.kind.as_deref().unwrap_or_default();
    match found.next() {
        Some((key, value)) if matches!(key.as_str(), "ref" | "range") => {
            format!("{parent}/{value}")
        },
        Some((_, value)) => format!("{}/{kind}[{value}]", parent.trim_end_matches('/')),
        None => parent.to_owned(),
    }
}

/// Both merge anchors and cell assignments are in sheet and row order.
/// Walk them together without allocating an index of discarded ranges.
/// A merge without a cell is omitted.
#[cold]
pub(super) fn fallback(
    items: &mut [BatchItem<'static>],
    index: usize,
    list: &str,
    skipped: &mut Omissions,
) {
    let mut items = items.iter_mut().filter_map(|item| {
        let (sheet, cell) = item
            .path
            .as_deref()?
            .strip_prefix("/sheet[")?
            .split_once("]/")?;
        let at = litchi_sheet::Cell::from_a1(cell).ok()?;
        (sheet.parse() == Ok(index)).then_some((at, item))
    });
    let mut next = items.next();
    for area in list.split(',') {
        let Some(at) = area
            .split_once(':')
            .and_then(|(a, _)| litchi_sheet::Cell::from_a1(a).ok())
        else {
            continue;
        };
        while next.as_ref().is_some_and(|(cell, _)| *cell < at) {
            next = items.next();
        }
        if let Some((cell, item)) = &mut next
            && *cell == at
            && let Some(props) = &mut item.props
        {
            props.push(Key::wire("merge"), area.to_owned());
        } else {
            skipped.count(index, "merged ranges", 1, &|| {
                format!("/sheet[{index}]/{area}")
            });
        }
    }
}

#[cfg(test)]
#[test]
fn merge_fallback_keeps_stored_anchors_and_names_the_first_empty_one() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    out.set(
        "/sheet[1]/B1",
        crate::Props::new().with(Key::wire("value"), 1),
    );
    out.set(
        "/sheet[2]/D2",
        crate::Props::new().with(Key::wire("value"), 1),
    );
    out.set(
        "/sheet[1]/B3",
        crate::Props::new().with(Key::wire("value"), 2),
    );
    let mut skipped = Omissions::default();
    let list = "B1:C1,D2:E2,B3:C3,D4:E4";
    fallback(&mut out.items, 1, list, &mut skipped);
    let merged = |i: usize| out.items[i].props.as_ref().unwrap().len() == 2;
    assert!(merged(0) && !merged(1) && merged(2));
    skipped.emit(&mut out);
    assert_eq!(out.warnings.len(), 1);
    assert_eq!(
        out.warnings[0].message(),
        "dump skipped XLSX merged ranges on /sheet[1] (2, first at /sheet[1]/D2:E2)"
    );
}

#[cfg(test)]
#[test]
fn warnings_give_a_place_beside_uncounted_items_and_the_first_of_later_tries() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    let mut skipped = Omissions::default();
    skipped.note(1, "data validations");
    skipped.count_ranked(9, 1, "data validations", 1, &|| "/sheet[1]/A9".into());
    skipped.count(1, "notes", 1, &|| "/sheet[1]/A99".into());
    for row in [50, 51, 30, 31] {
        skipped.count_ranked(row, 1, "notes", 1, &|| format!("/sheet[1]/A{row}"));
    }
    skipped.note(1, "panes");
    skipped.emit(&mut out);
    let texts: Vec<_> = out.warnings.iter().map(|w| w.message()).collect();
    assert_eq!(
        texts,
        [
            "dump skipped XLSX data validations on /sheet[1] (at least 1, such as /sheet[1]/A9)",
            "dump skipped XLSX notes on /sheet[1] (5, first at /sheet[1]/A30)",
            "dump skipped XLSX panes on /sheet[1]",
        ]
    );
}

#[cfg(test)]
#[test]
fn omitted_block_starts_at_the_first_qualified_assignment() {
    for field in ["D12499.formula", "D12499.value", "D12499.font.bold"] {
        let mut item = BatchItem::new("import");
        item.kind = Some("cells".into());
        item.path = Some("/sheet[1]".into());
        item.props = Some(crate::Props::from_wire([
            (field, "1"),
            ("A12500.value", "2"),
        ]));
        assert_eq!(place(&item), "/sheet[1]/D12499");
    }
}

#[cfg(test)]
#[test]
fn rejected_merge_list_counts_each_area() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    out.set(
        "/sheet[1]",
        crate::Props::new().with(Key::wire("merge"), "D1:E1,D2:E2,D3:E3"),
    );
    let mut omitted = Omissions::default();
    omitted.command(1, 1, "merged ranges", &out.items[0]);
    omitted.emit(&mut out);
    assert_eq!(
        out.warnings[0].message(),
        "dump skipped XLSX merged ranges on /sheet[1] (3, first at /sheet[1]/D1:E1)"
    );
}
