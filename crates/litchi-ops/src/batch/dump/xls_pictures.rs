//! Embed replayable worksheet pictures after writing cells and before protection.

use super::{ElementKind, Out, replay_cost};
use crate::{
    Key,
    format::xls::{self, Xls},
};
use base64::{Engine, engine::general_purpose::STANDARD};

/// Return true if the pictures need another pass with plain cell values.
/// In that case discard the partial pass, including any warnings it added.
pub(super) fn emit(
    out: &mut Out,
    book: &Xls,
    sheets: usize,
    source: usize,
    trailing: usize,
    metadata: usize,
) -> bool {
    let Ok(reader) = book.owner().sheet_feature_reader() else {
        return false;
    };
    let warnings = out.warnings.len();
    for sheet in 0..sheets {
        let (chart, equation) = reader.chart_and_equation_presence(sheet);
        if equation {
            out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedElement,
                format!("dump skipped equations on /sheet[{}]", sheet + 1),
            ));
        }
        if chart {
            out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedElement,
                format!("dump skipped charts on /sheet[{}]", sheet + 1),
            ));
        }
    }
    let store = match reader.pictures() {
        Ok(None) => return false,
        Ok(Some(store)) => Some(store),
        Err(_) => None,
    };
    let start = out.items.len();
    let mut budget = None;
    // Index by the source BLIP slot across all sheets, even when the first
    // frame using that slot cannot be emitted.
    let mut emitted: Vec<Option<u128>> = Vec::new();
    for sheet in 0..sheets {
        let frames = match reader.picture_frames(sheet, store.as_ref()) {
            Ok(frames) if frames.is_empty() => continue,
            Ok(frames) => frames,
            Err(_) => {
                out.skip_sheet_format(sheet + 1, "unreadable XLS pictures");
                continue;
            },
        };
        // Pictures are independent native edits. Budget their before and after
        // snapshots and the larger snapshots of any trailing sheet settings.
        let (slots, remaining, size) = budget.get_or_insert_with(|| {
            replay_cost::remaining(&out.items, source, metadata, &mut out.xls_runs.estimate)
        });
        let path = format!("/sheet[{}]", sheet + 1);
        let mut omitted = false;
        // Plain cells can free history and item slots. The per-sheet frame
        // limit and the per-picture byte limit are independent of cell data.
        let mut fixed_limit = frames.len() > 1023;
        let mut budget_limited = false;
        for frame in frames.iter().take(1023) {
            if *slots == 0 || *remaining < *size {
                budget_limited = true;
                break;
            }
            let Some(id) = frame.picture_id else {
                omitted = true;
                continue;
            };
            let shared = emitted.get(id as usize).copied().flatten();
            let Some((mut props, text)) = xls::picture_props(frame, &mut omitted) else {
                omitted = true;
                continue;
            };
            let mut growth = replay_cost::PICTURE + text;
            let picture_cost = |growth| 2 * *size + (2 * trailing + 4) * growth;
            let src = if let Some(uid) = shared {
                format!("cid:{uid:032x}@xls")
            } else {
                let Some(image) = store.as_ref().and_then(|s| s.get(id).ok()?) else {
                    omitted = true;
                    continue;
                };
                let Some(bytes) = image.data().ok().filter(|b| {
                    b.starts_with(b"\x89PNG\r\n\x1a\n") || b.starts_with(&[0xff, 0xd8, 0xff])
                }) else {
                    omitted = true;
                    continue;
                };
                growth += bytes.len();
                if bytes.len() > 3 * 1024 * 1024 - 8192 {
                    fixed_limit = true;
                    continue;
                }
                if picture_cost(growth) > *remaining {
                    budget_limited = true;
                    continue;
                }
                let mut src = format!(
                    "data:{};base64,",
                    frame.drawing.image.map_or("image/png", |v| v.0)
                );
                STANDARD.encode_string(bytes, &mut src);
                // get() verified the slot against the actual store.
                if emitted.len() <= id as usize {
                    emitted.resize(id as usize + 1, None);
                }
                emitted[id as usize] = Some(u128::from_be_bytes(
                    litchi_xls::sheet_features::Pictures::image_uid(bytes),
                ));
                src
            };
            let cost = picture_cost(growth);
            if cost > *remaining {
                budget_limited = true;
                continue;
            }
            props.push(Key::wire("src"), src);
            out.add(&path, ElementKind::Picture, props);
            *slots -= 1;
            *remaining -= cost;
            *size += growth;
        }
        if budget_limited && out.xls_runs.present {
            out.items.truncate(start);
            out.warnings.truncate(warnings);
            return true;
        }
        let what = match (omitted, fixed_limit || budget_limited) {
            (true, true) => {
                "unsupported XLS pictures, offsets or formatting and pictures beyond replay limits"
            },
            (true, false) => "unsupported XLS pictures, offsets or formatting",
            (false, true) => "XLS pictures beyond replay limits",
            (false, false) => continue,
        };
        out.skip_sheet_format(sheet + 1, what);
    }
    out.items[start - trailing..].rotate_left(trailing);
    false
}
