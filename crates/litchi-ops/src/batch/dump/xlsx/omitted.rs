//! What a dump leaves out, by sheet and kind.
use super::super::{Code, Error, Out};
use super::{BatchItem, Key};

/// One kind of content left out of a sheet, or of the workbook as sheet 0.
struct Omission {
    sheet: usize,
    what: &'static str,
    /// Zero if the reader could not tell.
    count: usize,
    first: String,
}

#[derive(Default)]
pub(super) struct Omissions(Vec<Omission>);

impl Omissions {
    /// The whole kind, or a setting that a sheet has once.
    pub(super) fn note(&mut self, sheet: usize, what: &'static str) {
        self.count(sheet, what, 0, &String::new);
    }

    #[inline(never)]
    pub(super) fn count(
        &mut self,
        sheet: usize,
        what: &'static str,
        count: usize,
        first: &dyn Fn() -> String,
    ) {
        let mut known = self.0.iter_mut().rev();
        match known.find(|o| o.sheet == sheet && o.what == what) {
            Some(omission) => omission.count += count,
            None => self.0.push(Omission {
                sheet,
                what,
                count,
                first: first(),
            }),
        }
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
        } = self;
        let mut text = format!("dump skipped XLSX {what}");
        if *sheet != 0 {
            text += &format!(" on /sheet[{sheet}]");
        }
        if *count != 0 && !first.is_empty() {
            text += &format!(" ({count}, first at {first})");
        }
        Error::new(Code::UnsupportedProperty, text)
    }
}

/// The path of what a command sets or adds.
pub(super) fn place(item: &BatchItem<'_>) -> String {
    if let Some(path) = &item.path {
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
