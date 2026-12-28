//! Emit pictures after the grid in reference order. Never dump a local file path.
use crate::{
    Key, Props,
    format::ods::{
        Node, Ods,
        features::{self, Data},
        spec::Kind,
    },
};
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_odf_common::media::authoring::Format;
use litchi_ods::{advanced::sheet_features::drawing::Role, document::Resource};

pub(crate) enum PictureItem {
    Add(u32, Props<'static>),
    Limit {
        count: usize,
        index: u32,
        name: String,
    },
    Grouped(u32, String),
    /// An ordinary picture that replay cannot restore at its position.
    Omitted(u32, String),
    Warning(u32, &'static str),
    Unsupported,
}

#[derive(Default)]
pub(crate) struct Pictures {
    sheets: Vec<(Ods, usize, usize)>,
    members: Vec<(Resource, String)>,
}

impl Pictures {
    pub(crate) fn collect(&mut self, node: &Node<'_>, index: usize) {
        let file = node.file();
        if let Some(layout) = file.layout_index() {
            let (count, _) = layout.drawing_counts(index - 1);
            if count != 0 && file.standard_drawings() {
                self.sheets.push((file.clone(), index, count));
            }
        }
    }
    pub(crate) fn is_empty(&self) -> bool {
        self.sheets.is_empty()
    }

    #[cold]
    pub(crate) fn emit(mut self, send: &mut dyn FnMut(usize, PictureItem) -> bool) {
        let mut full = false;
        for (file, sheet, count) in std::mem::take(&mut self.sheets) {
            if full {
                send(
                    sheet,
                    PictureItem::Limit {
                        count,
                        index: 1,
                        name: String::new(),
                    },
                );
                continue;
            }
            let Ok(frames) = features::list(&file, (sheet - 1) as u32, Kind::Picture) else {
                send(sheet, PictureItem::Unsupported);
                continue;
            };
            let mut skip = false;
            let mut emitted = 0;
            let mut last = None;
            let mut offset = None;
            let mut crop_warning = false;
            let mut names = std::collections::HashSet::new();
            'frames: for feature in &frames {
                let Data::Drawing(frame) = &feature.data else {
                    continue;
                };
                let d = &frame.drawing;
                if frame.role == Role::Nested {
                    send(
                        sheet,
                        PictureItem::Grouped(feature.index + 1, d.name.clone().unwrap_or_default()),
                    );
                    continue;
                }
                'picture: {
                    // Page frames precede cells on replay, and cells are ordered
                    // by row then column. No later picture may fill a gap or
                    // insert itself ahead of an already emitted picture.
                    if feature.index != emitted || frame.role == Role::Preview || d.cell < last {
                        skip = true;
                        break 'picture;
                    }
                    if frame.format.iter().any(|(k, _)| *k == super::A::Clip)
                        && frame.image.crop(&file, d, &frame.format).is_none()
                    {
                        if !crop_warning {
                            send(
                                sheet,
                                PictureItem::Warning(feature.index + 1, "unreadable crop"),
                            );
                            crop_warning = true;
                        }
                        break 'picture;
                    }
                    if offset.is_none() && frame.has_offsets() {
                        offset = Some((feature.index + 1, "intra-cell offsets"));
                    }
                    let Some(name) = d
                        .name
                        .as_deref()
                        .filter(|s| !s.is_empty() && names.insert(*s))
                    else {
                        skip = true;
                        break 'picture;
                    };
                    let text = name.len()
                        + d.title.as_ref().map_or(0, String::len)
                        + d.description.as_ref().map_or(0, String::len);
                    let mut props = Props::new();
                    if text > 65536 || !frame.usable(&file) {
                        skip = true;
                        break 'picture;
                    }
                    for (i, key) in feature.table().iter().enumerate() {
                        if key.access.add
                            && !matches!(
                                key.name,
                                "src" | "cropBottom" | "cropLeft" | "cropRight" | "cropTop"
                            )
                            && let Some(v) = feature.value(&file, i)
                        {
                            let value = v.to_string();
                            if key.name == "shadow"
                                && value != "none"
                                && !value.strip_prefix('#').is_some_and(|s| {
                                    s.len() == 6 && s.bytes().all(|b| b.is_ascii_hexdigit())
                                })
                            {
                                skip = true;
                                continue;
                            }
                            props.push(Key::wire(key.name), value);
                        }
                    }
                    let Some(path) = d.image.as_deref() else {
                        skip = true;
                        break 'picture;
                    };
                    let path = path.strip_prefix("./").unwrap_or(path);
                    if path.starts_with("ObjectReplacements/") {
                        continue 'frames;
                    }
                    let Some(n) = frame.image.size.and_then(|v| usize::try_from(v).ok()) else {
                        skip = true;
                        break 'picture;
                    };
                    if n > 3 * 1024 * 1024 - 8192 {
                        skip = true;
                        break 'picture;
                    }
                    let Some(src) = self.source(&file, path) else {
                        skip = true;
                        break 'picture;
                    };
                    props.push(Key::wire("src"), src);
                    if !send(sheet, PictureItem::Add(feature.index + 1, props)) {
                        full = true;
                        send(
                            sheet,
                            PictureItem::Limit {
                                count: frames.len() - feature.index as usize,
                                index: feature.index + 1,
                                name: name.to_owned(),
                            },
                        );
                        break 'frames;
                    }
                    emitted += 1;
                    last = d.cell;
                    continue 'frames;
                }
                if frame.role != Role::Preview {
                    send(
                        sheet,
                        PictureItem::Omitted(feature.index + 1, d.name.clone().unwrap_or_default()),
                    );
                }
            }
            if let Some((index, reason)) = offset {
                send(sheet, PictureItem::Warning(index, reason));
            } else if skip && !crop_warning {
                send(sheet, PictureItem::Unsupported);
            }
        }
    }

    fn source(&mut self, file: &Ods, path: &str) -> Option<String> {
        if let Some((_, cid)) = self.members.iter().find(|(r, _)| r.path() == path) {
            return Some(cid.clone());
        }
        use crate::format::ods::OdsOwner;
        let image = match file.owner() {
            OdsOwner::Eager { package, .. } => package.resource(path),
            #[cfg(any(unix, windows))]
            OdsOwner::Source { spreadsheet, .. } => spreadsheet.embedded_picture(path),
            OdsOwner::Flat(_) => return None,
        }
        .ok()??;
        let format = super::validate(&image).ok()?;
        if let Some((_, cid)) = self
            .members
            .iter()
            .find(|(r, _)| r.as_bytes() == image.as_bytes())
        {
            return Some(cid.clone());
        }
        let mut data = format!("data:{};base64,", format.media_type());
        STANDARD.encode_string(image.as_bytes(), &mut data);
        let n = self
            .members
            .iter()
            .filter(|(r, _)| Format::sniff(r.as_bytes()) == Some(format))
            .count()
            + 1;
        self.members.push((
            image,
            format!("cid:Pictures/image{n}.{}", format.extension()),
        ));
        Some(data)
    }
}

impl super::Frame {
    fn has_offsets(&self) -> bool {
        use super::A;
        let d = &self.drawing;
        if d.cell.is_none() {
            return false;
        }
        if d.frame[..2].iter().flatten().any(|n| n.abs() > 0.00001) {
            return true;
        }
        if d.end_cell.is_none() {
            return false;
        }
        let raw = |k| self.format.iter().find(|p| p.0 == k).map(|p| p.1.as_str());
        let cm = litchi_ods::advanced::sheet_features::length_cm;
        let translation = raw(A::Transform)
            .and_then(|s| litchi_odf_common::drawing::transform::Motion::parse(s, cm))
            .map_or([0., 0.], |motion| motion.offset);
        [A::EndX, A::EndY]
            .into_iter()
            .zip(translation)
            .any(|(k, n)| (raw(k).and_then(cm).unwrap_or_default() - n).abs() > 0.00001)
    }

    fn usable(&self, file: &Ods) -> bool {
        let d = &self.drawing;
        if d.frame
            .iter()
            .flatten()
            .any(|v| !v.is_finite() || v.abs() > 10_000.)
        {
            return false;
        }
        if let Some((r, c)) = d.cell
            && let Some((end, right)) = d.end_cell
            // The dump omits explicit grid sizes. Both the replayed physical
            // box and Calc's default grid must fit the drawing size bound.
            && (end <= r || right <= c
                || end >= litchi_sheet::ROWS || right >= litchi_sheet::COLUMNS
                || f64::from(right-c)*2.258 > 10_000.
                || f64::from(end-r)*(15.*2.54/72.) > 10_000.)
        {
            return false;
        }
        if d.frame[2..].iter().any(|v| v.is_none_or(|n| n < 0.001))
            || (d.cell.is_none() && d.frame[..2].contains(&None))
        {
            return false;
        }
        let crop = self.image.crop(file, d, &self.format);
        if crop.is_some_and(|[l, t, r, b]| {
            l + r >= 100. || t + b >= 100. || [l, t, r, b].iter().any(|v| v.abs() > 100.)
        }) {
            return false;
        }
        !self.format.iter().any(|(k, v)| match k {
            super::A::Transform => self.image.rotation.is_none(),
            super::A::Clip => crop.is_none(),
            super::A::Link => true,
            super::A::Brightness | super::A::Contrast => !v
                .trim_end_matches('%')
                .parse::<f64>()
                .is_ok_and(|v| (-100.0..=100.0).contains(&v)),
            _ => false,
        })
    }
}
