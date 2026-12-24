//! Append whole zero-width objects after the body has been replayed.
//! A run add cannot cross a field or a picture already in the source.

use super::{Code, ElementKind, Error, Out, Props};
use crate::{Key, transaction::SemanticLimits};
use litchi_rtf::{BodyStoryEvent as Event, ImageType, Package, Picture};

pub(in crate::batch::dump) fn append(out: &mut Out, package: &Package) {
    let raw = package.raw();
    let bookmarks = raw.bookmarks().bookmarks();
    if package.fields().is_empty() && package.pictures().is_empty() && bookmarks.is_empty() {
        return;
    }
    // A wrapper is a body event. Direct picture order is the number
    // of preceding events. Neither axis needs a second scan per object.
    let mut wrappers = raw
        .body_story_events()
        .iter()
        .enumerate()
        .filter_map(|(order, e)| {
            if let Event::PictureCompatibility(i) = *e {
                Some((
                    raw.picture_compatibility_records().get(i)?.picture_index,
                    order,
                ))
            } else {
                None
            }
        })
        .peekable();
    let mut pictures = package
        .inline_pictures_from(0, 0)
        .map(|(index, at)| {
            while wrappers.next_if(|(i, _)| *i < index).is_some() {}
            let order = wrappers
                .next_if(|(i, _)| *i == index)
                .map(|(_, n)| n)
                .or_else(|| package.picture_body_order(index).map(|(n, _)| n))
                .unwrap_or(usize::MAX);
            (index, at, order)
        })
        .peekable();
    let mut fields = raw
        .body_story_events()
        .iter()
        .enumerate()
        .filter_map(|(order, e)| {
            if let Event::Field(i) = *e {
                Some((order, package.fields().get(i)?))
            } else {
                None
            }
        })
        .peekable();
    let mut seen = std::collections::HashSet::new();
    const INLINE_BUDGET: usize = 2 * 1024 * 1024;
    let mut budget = INLINE_BUDGET;
    let mut skipped = false;
    let max = SemanticLimits::default().max_operations();
    for (i, p) in package.body().paragraphs().enumerate() {
        let end = p.text_range().end;
        loop {
            if let Some((_, field)) = fields.next_if(|(order, f)| {
                f.position <= end
                    && pictures
                        .peek()
                        .is_none_or(|(_, at, n)| (f.position, *order) < (*at, *n))
            }) {
                let code = &field.instruction;
                let text = &field.result;
                let charge = code.len().saturating_add(text.len()).saturating_add(64);
                if field.position != end
                    || out.items.len() >= max
                    || charge > budget
                    || !field.result_events.is_empty()
                    || field.status != Default::default()
                    || code.trim().is_empty()
                    || code.chars().any(char::is_control)
                    || text.chars().any(|c| c.is_control() && c != '\t')
                {
                    skipped = true;
                    continue;
                }
                let mut props = Props::new();
                props.push(Key::wire("instruction"), code.to_string());
                if !text.is_empty() {
                    props.push(Key::wire("text"), text.to_string());
                }
                out.add(&format!("/body/p[{}]", i + 1), ElementKind::Field, props);
                budget -= charge;
                continue;
            }
            let Some((index, at, _)) = pictures.next_if(|(_, pos, _)| *pos <= end) else {
                break;
            };
            let pic = &package.pictures()[index];
            let charge = pic
                .data()
                .len()
                .saturating_mul(2)
                .saturating_add(pic.alt_text().map_or(0, str::len))
                .saturating_add(256);
            if at == end
                && out.items.len() < max
                && charge <= budget
                && seen.insert(pic.data())
                && let Some(props) = picture(pic)
            {
                out.add(&format!("/body/p[{}]", i + 1), ElementKind::Picture, props);
                budget -= charge;
            } else {
                skipped = true;
            }
        }
    }
    if !bookmarks.is_empty() {
        // A point bookmark publishes one snapshot of the entire rebuilt body.
        // Bound the cumulative work, including formatting emitted on replay.
        let mut points = bookmarks.iter().peekable();
        let mut history = SemanticLimits::default().max_snapshot_bytes() / 4;
        let charge = package
            .body()
            .len()
            .saturating_mul(8)
            .saturating_add(INLINE_BUDGET - budget)
            .saturating_add(out.items.len().saturating_mul(1024))
            .saturating_mul(4);
        for (i, p) in package.body().paragraphs().enumerate() {
            let start = p.text_range().start;
            while let Some(mark) = points.next_if(|m| m.position <= start) {
                if mark.position != start
                    || !mark.content.is_empty()
                    || mark.name.is_empty()
                    || mark.name.len() > 255
                    || !mark
                        .name
                        .bytes()
                        .all(|b| b.is_ascii_alphanumeric() || b == b'_')
                    || !package.tables().is_empty()
                    || out.items.len() >= max
                    || charge > history
                {
                    skipped = true;
                    continue;
                }
                let mut props = Props::new();
                props.push(Key::wire("name"), mark.name.to_string());
                out.add(&format!("/body/p[{}]", i + 1), ElementKind::Bookmark, props);
                history -= charge;
            }
        }
        skipped |= points.peek().is_some();
    }
    if skipped || fields.peek().is_some() || pictures.peek().is_some() {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "dump skipped RTF bookmarks, fields or pictures outside replayable positions, formats or limits",
        ));
    }
}

fn picture(pic: &Picture<'_>) -> Option<Props<'static>> {
    use base64::Engine as _;
    let mime = match pic.image_type {
        ImageType::Png => "png",
        ImageType::Jpeg => "jpeg",
        _ => return None,
    };
    if pic.image_type == ImageType::Jpeg && !pic.data().ends_with(&[0xff, 0xd9])
        || !litchi_imgconv::frame::complete(pic.data())
        || litchi_imgconv::frame::dimensions(pic.data()).is_none()
    {
        return None;
    }
    let mut props = Props::new();
    let mut src = format!("data:image/{mime};base64,");
    base64::engine::general_purpose::STANDARD.encode_string(pic.data(), &mut src);
    props.push(Key::wire("src"), src);
    for (key, n) in ["width", "height"].into_iter().zip(pic.display_twips()) {
        let n = n.filter(|v| *v > 0)?;
        props.push(Key::wire(key), format!("{}pt", f64::from(n) / 20.0));
    }
    if let Some(alt) = pic.alt_text() {
        if alt.trim() != alt || alt.chars().any(char::is_control) {
            return None;
        }
        props.push(Key::wire("alt"), alt.to_owned());
    }
    if let Some(crop) = pic.crop_percentages() {
        props.push(
            Key::wire("crop"),
            crop.map(|v| (f64::from(v) / 1000.0).to_string()).join(","),
        );
    }
    Some(props)
}
