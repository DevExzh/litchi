//! Admission of a literal title at its existing SeriesText record.

use super::{Limits, Location, Range, parse_workbook_charts, ranges_with};
use crate::chart::wire::{
    BEGIN, BRAI, END, FONT_X, OBJECT_LINK, SERIES_TEXT, TEXT, parse_short_text, record, short_text,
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
fn literal(input: &[u8], records: &[Range], current: &str) -> Result<Range> {
    let body = |r: &Range| &input[r.body_start..r.body_end];
    let mut links = records
        .iter()
        .enumerate()
        .filter(|(_, r)| r.kind == OBJECT_LINK && body(r).starts_with(&[1, 0]));
    let (index, link) = links.next().ok_or_else(unsupported)?;
    if links.next().is_some()
        || body(link) != [1, 0, 0, 0, 0, 0]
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
    let [.., label, begin, pos] = prefix else {
        return Err(unsupported());
    };
    if label.kind != TEXT || body(label).len() != 32
        || body(label)[24] & 0x50 != 0 // fAutoText or fDeleted
        || begin.kind != BEGIN || pos.kind != POS
        || source.kind != BRAI || body(source) != [0, 1, 0, 0, 0, 0, 0, 0]
        || text.kind != SERIES_TEXT || parse_short_text(body(text))? != current
    {
        return Err(unsupported());
    }
    Ok(*text)
}

pub(crate) fn title_replacement(
    stream: &[u8],
    location: &Location,
    title: &str,
) -> Result<Option<(std::ops::Range<usize>, Vec<u8>)>> {
    let limits = Limits::default();
    let check_size = |len: usize| {
        if len > limits.max_workbook_bytes {
            return Err(Error::Limit {
                kind: crate::LimitKind::StreamBytes,
                observed: len as u64,
                maximum: limits.max_workbook_bytes as u64,
            });
        }
        Ok(())
    };
    check_size(stream.len())?;
    let mut matches = parse_workbook_charts(stream, limits, Some(location.sheet_index()), false)?
        .into_iter()
        .filter(|chart| chart.entry.location == *location);
    let chart = matches.next().ok_or_else(|| {
        Error::refused(
            RefusalKind::NotFound,
            "set chart title",
            "the chart location is absent from this workbook",
        )
    })?;
    if matches.next().is_some() {
        return Err(Error::refused(
            RefusalKind::UnsupportedTarget,
            "set chart title",
            "the worksheet has more than one chart with this object identifier",
        ));
    }
    let current = chart.entry.chart.title.as_deref().ok_or_else(unsupported)?;
    if current == title {
        return Ok(None);
    }
    if title.is_empty() || title.chars().any(char::is_control) || title.encode_utf16().count() > 255
    {
        return Err(Error::refused(
            RefusalKind::InvalidValue,
            "set chart title",
            "a chart title needs 1 to 255 UTF-16 code units without control characters",
        ));
    }
    let input = &stream[chart.start..chart.end];
    let records = ranges_with(input, limits.max_records_per_chart)?;
    let text = literal(input, &records, current)?;
    let range = chart.start + text.start..chart.start + text.end;
    let replacement = record(SERIES_TEXT, &short_text(title)?)?;
    check_size(stream.len() - range.len() + replacement.len())?;
    Ok(Some((range, replacement)))
}

#[cfg(test)]
mod tests {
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
                literal(&input, &ranges_with(&input, 20).unwrap(), "Test"),
                Err(Error::Refused(_))
            ));
        }
    }
}
