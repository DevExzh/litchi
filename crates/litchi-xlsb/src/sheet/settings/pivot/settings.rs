//! Patch only the presentation records of an existing report.
use super::{Error, Result, Staged, Workbook, remove::Existing, unsupported};
use crate::{
    package::walker::RecordWalker,
    raw::{Cursor, Encoder, Kind, Limits, kind::*},
};
use litchi_core::edit::RefusalKind;
use litchi_sheet::pivot::{Layout, Settings};

// Keep the BIFF12 encoder and its error conversion shared by the
// different view, field, item and style records.
#[inline(never)]
fn append(out: &mut Vec<u8>, kind: Kind, payload: &[u8], limits: Limits) -> Result<()> {
    Ok(Encoder::new(out, limits).write_record(kind, payload)?)
}
#[inline(never)]
fn wide(out: &mut Vec<u8>, value: &str, limits: Limits) -> Result<()> {
    Ok(Encoder::new(out, limits).write_wide_string(value)?)
}
#[inline(never)]
fn copy(out: &mut Vec<u8>, bytes: &[u8]) {
    out.extend_from_slice(bytes);
}

fn bit(byte: &mut u8, mask: u8, value: Option<bool>) {
    if let Some(on) = value {
        *byte = (*byte & !mask) | if on { mask } else { 0 };
    }
}

#[cold]
#[inline(never)]
pub(super) fn refused(key: &'static str, reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedProperty, key, reason)
}

// The reported layout and outer subtotal do not describe every field.
// Only an actual change authorizes normalizing those per-field flags.
pub(super) fn omit_equal(change: &mut Settings, report: &litchi_sheet::pivot::Report) {
    fn omit<T: PartialEq>(key: &mut Option<T>, old: Option<&T>) {
        if key.as_ref() == old {
            *key = None;
        }
    }
    let old = &report.settings;
    omit(&mut change.name, Some(&report.table.name));
    omit(&mut change.layout, old.layout.as_ref());
    omit(&mut change.subtotals, old.subtotals.as_ref());
    omit(
        &mut change.blank_rows,
        Some(&old.blank_rows.unwrap_or(false)),
    );
    omit(&mut change.repeat_labels, Some(&report.repeat_labels));
    omit(
        &mut change.row_grand_totals,
        Some(&old.row_grand_totals.unwrap_or(true)),
    );
    omit(
        &mut change.col_grand_totals,
        Some(&old.col_grand_totals.unwrap_or(true)),
    );
    if change.grand_total_caption.as_deref()
        == Some(old.grand_total_caption.as_deref().unwrap_or("Grand Total"))
    {
        change.grand_total_caption = None;
    }
    let style = &mut change.style;
    let s = &old.style;
    omit(&mut style.name, s.name.as_ref());
    for (key, value) in [
        (
            &mut style.show_last_column,
            s.show_last_column.unwrap_or(false),
        ),
        (
            &mut style.show_row_stripes,
            s.show_row_stripes.unwrap_or(false),
        ),
        (
            &mut style.show_col_stripes,
            s.show_col_stripes.unwrap_or(false),
        ),
        (
            &mut style.show_row_headers,
            s.show_row_headers.unwrap_or(true),
        ),
        (
            &mut style.show_col_headers,
            s.show_col_headers.unwrap_or(true),
        ),
    ] {
        omit(key, Some(&value));
    }
}

#[inline(never)]
pub(super) fn style_only(s: &Settings) -> bool {
    s.name.is_none()
        && s.layout.is_none()
        && s.subtotals.is_none()
        && s.default_subtotal.is_none()
        && s.row_grand_totals.is_none()
        && s.col_grand_totals.is_none()
        && s.grand_total_caption.is_none()
        && s.blank_rows.is_none()
        && s.repeat_labels.is_none()
}

pub(super) fn validate(book: &Workbook, old: &Existing, change: &Settings) -> Result<()> {
    for (key, text) in [
        ("name", &change.name),
        ("style", &change.style.name),
        ("grandTotalCaption", &change.grand_total_caption),
    ] {
        if let Some(text) = text
            && (text.trim().is_empty()
                || text.encode_utf16().count() > 255
                || text.chars().any(char::is_control))
        {
            return Err(Error::refused(
                RefusalKind::InvalidValue,
                key,
                "expected a pivot name or caption of 1 to 255 characters",
            ));
        }
    }
    if let Some(name) = &change.name
        && *name != old.report.table.name
    {
        let key = super::excel_key(name);
        if book
            .pivot_views()
            .iter()
            .any(|v| v.name() != old.report.table.name && super::excel_key(v.name()) == key)
        {
            return Err(Error::refused(
                RefusalKind::InvalidValue,
                "name",
                "pivot table name already in use",
            ));
        }
    }
    Ok(())
}

impl Existing {
    pub(super) fn settings(
        &self,
        stage: &mut Staged,
        book: &Workbook,
        change: &Settings,
    ) -> Result<()> {
        let table = &self.report.table;
        let name = change.name.as_deref();
        if name.is_some() {
            self.controls(stage, book).map_err(|e| {
                if let Error::Refused(r) = e {
                    refused("name", r.reason())
                } else {
                    e
                }
            })?;
        }
        let limits = stage.raw_limits();
        let bytes = stage.blob(&self.uri)?;
        let mut records = RecordWalker::new(bytes, limits);
        let mut out = Vec::with_capacity(bytes.len());
        let mut styled = false;
        let mut field = 0;
        let mut repeat = None;
        let mut subtotal = None;
        let mut found_subtotal = false;
        let mut found_repeat = false;
        let mut items = None;
        let mut refresh = None;
        let style = &change.style;
        let style_only = style_only(change);
        let style_flags = [
            style.show_last_column,
            style.show_row_stripes,
            style.show_col_stripes,
            style.show_row_headers,
            style.show_col_headers,
        ];
        let mut payload = Vec::new();
        while let Some(r) = records.next()? {
            let b = r.payload();
            payload.clear();
            match r.kind() {
                AC_BEGIN => records.skip_unhandled(r.kind(), "pivot settings")?,
                FRT_BEGIN if repeat.is_none() => {
                    records.skip_unhandled(r.kind(), "pivot settings")?
                },
                FRT_BEGIN if b != [2, 14, 0, 0] => {
                    return Err(refused(
                        "repeatLabels",
                        "unrecognized pivot field extension",
                    ));
                },
                SXVD14 if repeat.is_some() => {
                    let on = repeat.take() == Some(true);
                    if b.len() < 8 {
                        return Err(refused("repeatLabels", "truncated pivot field extension"));
                    }
                    copy(&mut payload, b);
                    payload[4..8].copy_from_slice(&u32::from(on).to_le_bytes());
                    if b != payload {
                        refresh = Some("repeatLabels");
                    }
                },
                END_SXVD => {
                    if repeat.take() == Some(true) {
                        append(&mut out, FRT_BEGIN, &[2, 14, 0, 0], limits)?;
                        append(
                            &mut out,
                            SXVD14,
                            &[0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0],
                            limits,
                        )?;
                        append(&mut out, FRT_END, &[], limits)?;
                        refresh = Some("repeatLabels");
                    }
                    if subtotal.take().is_some() {
                        return Err(refused("subtotals", "missing pivot field items"));
                    }
                },
                BEGIN_SXVIS if subtotal.is_some() => {
                    if b.len() != 4 {
                        return Err(refused("subtotals", "unexpected pivot item count"));
                    }
                    items = Some((out.len() + records.offset() - r.offset(), 0u32, None));
                },
                BEGIN_SXVI if items.is_some() => {
                    if let Some((_, count, default)) = &mut items {
                        *count += 1;
                        if b.first() == Some(&1) && default.replace(out.len()).is_some() {
                            return Err(refused("subtotals", "duplicate default pivot item"));
                        }
                    }
                },
                END_SXVIS if items.is_some() => {
                    if let (Some((at, count, default)), Some(on)) = (items.take(), subtotal.take())
                    {
                        if default.is_some() != on {
                            if out[at - 4..at] != count.to_le_bytes() {
                                return Err(refused("subtotals", "unexpected pivot item count"));
                            }
                            let mut item = Vec::new();
                            append(
                                &mut item,
                                BEGIN_SXVI,
                                &[1, 0, 0, 255, 255, 255, 255],
                                limits,
                            )?;
                            append(&mut item, END_SXVI, &[], limits)?;
                            let n = if let Some(start) = default {
                                if out[start..] != item {
                                    return Err(refused("subtotals", "custom default pivot item"));
                                }
                                out.truncate(start);
                                count - 1
                            } else {
                                copy(&mut out, &item);
                                count + 1
                            };
                            out[at - 4..at].copy_from_slice(&n.to_le_bytes());
                            refresh = Some("subtotals");
                        }
                    }
                },
                BEGIN_SX_VIEW if !style_only => {
                    let mut c = Cursor::new(b, "BrtBeginSXView", limits);
                    copy(&mut payload, c.read_bytes(32)?);
                    bit(&mut payload[5], 32, change.row_grand_totals);
                    bit(&mut payload[5], 64, change.col_grand_totals);
                    if let Some(layout) = change.layout {
                        payload[8] = (b[8] & !31)
                            | match layout {
                                Layout::Classic => 0,
                                Layout::Compact => 31,
                                Layout::Outline => 22,
                                Layout::Tabular => 16,
                            };
                    }
                    if b[5] != payload[5] || b[8] != payload[8] {
                        refresh = Some(if b[8] != payload[8] {
                            "layout"
                        } else if b[5] & 32 != payload[5] & 32 {
                            "rowGrandTotals"
                        } else {
                            "colGrandTotals"
                        });
                    }
                    let old_name = c.read_wide_string()?;
                    wide(&mut payload, name.unwrap_or(&old_name), limits)?;
                    let at = c.position();
                    if b[6] & 8 != 0 {
                        c.read_wide_string()?;
                    }
                    copy(&mut payload, &b[at..c.position()]);
                    if let Some(caption) = &change.grand_total_caption {
                        if b[6] & 16 != 0 {
                            c.read_wide_string()?;
                        }
                        payload[6] |= 16;
                        wide(&mut payload, caption, limits)?;
                        refresh = Some("grandTotalCaption");
                    }
                    copy(&mut payload, &b[c.position()..]);
                },
                TABLE_STYLE_CLIENT => {
                    if styled || b.len() < 2 {
                        return Err(refused("style", "ambiguous pivot style"));
                    }
                    styled = true;
                    copy(&mut payload, &b[..2]);
                    for (i, flag) in style_flags.into_iter().enumerate() {
                        bit(&mut payload[0], 2 << i, flag);
                    }
                    if let Some(text) = &style.name {
                        let mut c = Cursor::new(b, "BrtTableStyleClient", limits);
                        c.skip(2)?;
                        c.read_nullable_wide_string()?;
                        wide(&mut payload, text, limits)?;
                        copy(&mut payload, &b[c.position()..]);
                    } else {
                        copy(&mut payload, &b[2..]);
                    }
                },
                BEGIN_SXVD if !style_only => {
                    let heading = table.field_names.get(field);
                    field += 1;
                    if b.len() < 20 {
                        return Err(unsupported("incomplete pivot field"));
                    }
                    if b[0] & 3 != 0 {
                        copy(&mut payload, b);
                        let outer = if b[0] & 1 != 0 {
                            table.row_fields.first()
                        } else {
                            table.column_fields.first()
                        };
                        let first = heading == outer.map(|f| &f.field_name);
                        repeat = change
                            .repeat_labels
                            .filter(|&on| on != self.report.repeat_labels && (!on || first));
                        found_repeat |= first;
                        subtotal = change
                            .default_subtotal
                            .or(change.subtotals.filter(|_| first));
                        if let Some(on) = subtotal {
                            found_subtotal = true;
                            if b[1] & 0xfe != 0 || b[2] & 15 != 0 {
                                return Err(refused("subtotals", "field has custom subtotals"));
                            }
                            bit(&mut payload[1], 1, Some(on));
                            if payload[1] != b[1] {
                                refresh = Some("subtotals");
                            }
                        }
                        if let Some(layout) = change.layout {
                            bit(&mut payload[3], 16, Some(layout == Layout::Compact));
                            bit(
                                &mut payload[8],
                                64,
                                Some(matches!(layout, Layout::Compact | Layout::Outline)),
                            );
                            if b[3] != payload[3] || b[8] != payload[8] {
                                refresh = Some("layout");
                            }
                        }
                        if b[0] & 1 != 0
                            && heading == table.row_fields.first().map(|f| &f.field_name)
                        {
                            bit(&mut payload[8], 128, change.blank_rows);
                            if b[8] & 128 != payload[8] & 128 {
                                refresh = Some("blankRows");
                            }
                        }
                    }
                },
                _ => {},
            }
            if payload.is_empty() || payload == b {
                copy(&mut out, &bytes[r.offset()..records.offset()]);
            } else {
                append(&mut out, r.kind(), &payload, limits)?;
            }
        }
        if change.repeat_labels == Some(true) && !found_repeat {
            return Err(refused(
                "repeatLabels",
                "repeated labels require an axis field",
            ));
        }
        if (change.subtotals.is_some() || change.default_subtotal.is_some()) && !found_subtotal {
            return Err(refused("subtotals", "subtotals require an axis field"));
        }
        if !styled && (style.name.is_some() || style_flags.iter().any(Option::is_some)) {
            return Err(refused("style", "this pivot has no style record"));
        }
        if change.blank_rows == Some(true) && table.row_fields.is_empty() {
            return Err(refused("blankRows", "blank rows require a row field"));
        }
        if let Some(key) = refresh {
            self.refresh(stage, book, key)?;
        }
        stage.replace_blob(&self.uri, out)?;
        Ok(())
    }

    // Excel refreshes the saved cells and axis items together on open.
    fn refresh(&self, stage: &mut Staged, book: &Workbook, key: &'static str) -> Result<()> {
        let t = &self.report.table;
        let bytes = stage.blob(&self.cache)?;
        let mut records = RecordWalker::new(bytes, stage.raw_limits());
        let r = records.required_begin(BEGIN_PIVOT_CACHE_DEF, "BrtBeginPivotCacheDef")?;
        if r.payload().get(3).is_none_or(|f| f & 16 == 0)
            || t.source_name.is_some()
            || t.source_ref.is_none()
            || !book
                .sheets()
                .any(|s| Some(s.name()) == t.source_sheet.as_deref())
        {
            return Err(refused(
                key,
                "pivot layout requires a refreshable local worksheet range",
            ));
        }
        if r.payload()[3] & 4 == 0 {
            let mut bytes = bytes.to_vec();
            bytes[records.offset() - r.len() + 3] |= 4;
            stage.replace_blob(&self.cache, bytes)?;
        }
        Ok(())
    }
}
