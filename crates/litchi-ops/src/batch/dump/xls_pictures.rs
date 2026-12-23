//! Embed replayable worksheet pictures after writing cells and before protection.

use super::{ElementKind, Out, replay_cost};
use crate::{
    Key,
    format::xls::{self, Xls},
    transaction::SemanticLimits,
};
use base64::{Engine, engine::general_purpose::STANDARD};

pub(super) fn emit(out: &mut Out, book: &Xls, sheets: usize, settings: usize) {
    let Ok(reader) = book.owner().sheet_feature_reader() else {
        return;
    };
    let store = match reader.pictures() {
        Ok(None) => return,
        Ok(Some(store)) => Some(store),
        Err(_) => None,
    };
    let start = out.items.len();
    let limits = SemanticLimits::default();
    let source = book.retained_source_len();
    let mut budget = None;
    let mut size = source.max(4096);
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
        let remaining = budget.get_or_insert_with(|| {
            (limits.max_snapshot_bytes() / 4 * 3)
                .saturating_sub(replay_cost::snapshot_bytes(&out.items, source))
        });
        let path = format!("/sheet[{}]", sheet + 1);
        let mut omitted = false;
        for (i, frame) in frames.iter().enumerate() {
            if out.items.len() >= limits.max_operations() || i >= 1023 || *remaining < size {
                omitted = true;
                break;
            }
            let Some(image) = frame
                .picture_id
                .and_then(|id| store.as_ref()?.get(id).ok()?)
            else {
                omitted = true;
                continue;
            };
            let Some(bytes) = image.data().ok().filter(|b| {
                b.starts_with(b"\x89PNG\r\n\x1a\n") || b.starts_with(&[0xff, 0xd8, 0xff])
            }) else {
                omitted = true;
                continue;
            };
            let growth = bytes.len() + 8192;
            let cost = 2 * size + (2 * settings + 4) * growth;
            // The base64 source must fit in one batch item.
            if bytes.len() > 3 * 1024 * 1024 - 8192 || cost > *remaining {
                omitted = true;
                continue;
            }
            let Some(mut props) = xls::picture_props(frame) else {
                omitted = true;
                continue;
            };
            let mut src = format!(
                "data:{};base64,",
                frame.drawing.image.map_or("image/png", |v| v.0)
            );
            STANDARD.encode_string(bytes, &mut src);
            props.push(Key::wire("src"), src);
            out.add(&path, ElementKind::Picture, props);
            *remaining -= cost;
            size += growth;
        }
        if omitted {
            out.skip_sheet_format(
                sheet + 1,
                "XLS pictures that cannot be replayed within the workbook limits",
            );
        }
    }
    out.items[start - settings..].rotate_left(settings);
}
