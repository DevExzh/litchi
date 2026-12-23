//! Replace a literal SeriesText or remove its plain axis label.

use super::Range;
use crate::chart::wire::{
    BEGIN, BRAI, CHART_FORMAT, END, FONT_X, OBJECT_LINK, PLOT_AREA, SERIES_TEXT, TEXT,
    parse_short_text, record, short_text,
};
use crate::{Error, Result};
use litchi_core::edit::RefusalKind;

const POS: u16 = 0x104f;

fn unsupported() -> Error {
    Error::refused(
        RefusalKind::UnsupportedContent,
        "set chart title",
        "the chart needs a single, plain, literal title without linked or rich text",
    )
}

/// Locate the unique title link, then admit just the plain ATTACHEDLABEL
/// production ([MS-XLS] 2.1.7.20.1, 2.4.29 and 2.4.254). Formatting runs and
/// future records can contain offsets into the old text.
fn literal(
    input: &[u8],
    records: &[Range],
    current: Option<&str>,
    target: u8,
    remove: bool,
) -> Result<(std::ops::Range<usize>, Option<usize>)> {
    let body = |r: &Range| &input[r.body_start..r.body_end];
    let mut links = records
        .iter()
        .enumerate()
        .filter(|(_, r)| r.kind == OBJECT_LINK && body(r).starts_with(&[target, 0]));
    let Some((index, link)) = links.next() else {
        return if remove && current.is_none() {
            Ok((0..0, None))
        } else {
            Err(unsupported())
        };
    };
    let current = current.ok_or_else(unsupported)?;
    if links.next().is_some()
        || body(link) != [target, 0, 0, 0, 0, 0]
        || records.get(index + 1).is_none_or(|r| r.kind != END)
    {
        return Err(unsupported());
    }
    let [prefix @ .., source, text] = &records[..index] else {
        return Err(unsupported());
    };
    let prefix = match prefix {
        [rest @ .., font] if font.kind == FONT_X => rest,
        _ => prefix,
    };
    let [before @ .., label, begin, pos] = prefix else {
        return Err(unsupported());
    };
    // Graph uses row/column zero and a literal source for attached
    // labels, including labels carrying its automatic text flag.
    let graph = input.get(4..8) == Some(&[0x80, 6, 0, 0x80]);
    let mask = if graph { 0x40 } else { 0x50 };
    let flags = if graph { 2 } else { 0 };
    if label.kind != TEXT || body(label).len() != 32
        || body(label)[24] & mask != 0 // fAutoText or fDeleted
        || begin.kind != BEGIN || pos.kind != POS
        || source.kind != BRAI || body(source) != [0, 1, flags, 0, 0, 0, 0, 0]
        || text.kind != SERIES_TEXT || parse_short_text(body(text))? != current
    {
        return Err(unsupported());
    }
    if !remove {
        let auto = (body(label)[24] & 0x10 != 0).then_some(label.body_start + 24);
        return Ok((text.start..text.end, auto));
    }
    // In AXES the optional labels follow the last axis and precede the
    // plot area or first chart group. Leave any enclosing wrappers intact.
    if before.last().is_none_or(|r| r.kind != END)
        || !matches!(
            records.get(index + 2).map(|r| r.kind),
            Some(TEXT | PLOT_AREA | CHART_FORMAT)
        )
    {
        return Err(unsupported());
    }
    Ok((label.start..records[index + 1].end, None))
}

pub(super) fn replacement(
    input: &[u8],
    records: &[Range],
    current: Option<&str>,
    link: u8,
    title: Option<&str>,
) -> Result<(std::ops::Range<usize>, Vec<u8>)> {
    let Some(title) = title else {
        let (block, _) = literal(input, records, current, link, true)?;
        return Ok((block, Vec::new()));
    };
    let current = current.ok_or_else(unsupported)?;
    if current == title {
        return Ok((0..0, Vec::new()));
    }
    if title.is_empty() || title.chars().any(char::is_control) || title.encode_utf16().count() > 255
    {
        return Err(Error::refused(
            RefusalKind::InvalidValue,
            "set chart title",
            "a chart title needs 1 to 255 UTF-16 code units without control characters",
        ));
    }
    let (text, auto) = literal(input, records, Some(current), link, false)?;
    let encoded = record(SERIES_TEXT, &short_text(title)?)?;
    if let Some(at) = auto {
        // A changed Graph caption is no longer automatically generated.
        let mut bytes = input[at..text.start].to_vec();
        bytes[0] &= !0x10;
        bytes.extend(encoded);
        return Ok((at..text.end, bytes));
    }
    Ok((text, encoded))
}

#[cfg(test)]
mod tests {
    use super::super::ranges_with;
    use super::*;
    use crate::Package;

    #[test]
    fn changes_only_the_selected_title_and_restores_the_exact_source() {
        for (bytes, sheet, index) in [
            (
                include_bytes!(
                    "../../../../../test-data/poi/test-data/spreadsheet/44010-TwoCharts.xls"
                )
                .as_slice(),
                2,
                0,
            ),
            (
                include_bytes!("../../../../../test-data/poi/test-data/spreadsheet/50939.xls")
                    .as_slice(),
                1,
                0,
            ),
            (
                include_bytes!(
                    "../../../../../test-data/poi/test-data/spreadsheet/external_name.xls"
                )
                .as_slice(),
                1,
                1,
            ),
        ] {
            let source = Package::from_bytes(bytes).unwrap();
            let mut charts = source.sheet_charts(sheet).unwrap();
            let original = charts[index].chart.title.as_deref().unwrap();
            let location = &charts[index].location;
            let mut edit = source.edit_sheet_features().unwrap();
            edit.set_chart_title(location, original).unwrap();
            assert_eq!(edit.commit().unwrap().patch().after(), bytes);
            let mut edit = source.edit_sheet_features().unwrap();
            for bad in ["", "a\0b", &"a".repeat(256)] {
                assert!(matches!(
                    edit.set_chart_title(location, bad),
                    Err(crate::sheet_features::edit::Error::Refused(_))
                ));
            }
            let title = "Totals \u{03a3} \u{1f34e}";
            edit.set_chart_title(location, title).unwrap();
            let commit = edit.commit().unwrap();
            assert_eq!(commit.diagnostics().operation_count(), 1);
            let reopened = Package::from_bytes(commit.patch().after()).unwrap();
            charts[index].chart.title = Some(title.into());
            assert_eq!(reopened.sheet_charts(sheet).unwrap(), charts);
            let restored = reopened
                .apply_sheet_features(&commit.patch().inverse())
                .unwrap();
            assert_eq!(restored.patch().after(), bytes);
        }
    }

    #[test]
    fn refuses_ambiguous_links_formulas_and_rich_titles_before_publication() {
        let chart = include_bytes!("../../../../../test-data/ole/xls/WithFormattedGraphTitle.xls");
        let source = Package::from_bytes(chart).unwrap();
        let mut edit = source.edit_sheet_features().unwrap();
        let location = source
            .edit_charts()
            .unwrap()
            .charts()
            .unwrap()
            .find(|entry| entry.chart.title.is_some())
            .unwrap()
            .location
            .clone();
        assert!(matches!(
            edit.set_chart_title(&location, "Other"),
            Err(crate::sheet_features::edit::Error::Refused(_))
        ));
        assert!(edit.commit().unwrap().patch().is_noop());

        let label = |rt| {
            [
                record(TEXT, &[0; 32]).unwrap(),
                record(BEGIN, &[]).unwrap(),
                record(POS, &[0; 20]).unwrap(),
                record(BRAI, &[0, rt, 0, 0, 0, 0, 0, 0]).unwrap(),
                record(SERIES_TEXT, &short_text("Test").unwrap()).unwrap(),
                record(OBJECT_LINK, &[1, 0, 0, 0, 0, 0]).unwrap(),
                record(END, &[]).unwrap(),
            ]
            .concat()
        };
        for input in [label(2), [label(1), label(1)].concat()] {
            assert!(matches!(
                literal(
                    &input,
                    &ranges_with(&input, 20).unwrap(),
                    Some("Test"),
                    1,
                    false
                ),
                Err(Error::Refused(_))
            ));
        }
    }
}
