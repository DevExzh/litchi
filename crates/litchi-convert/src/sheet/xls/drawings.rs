//! OfficeArt worksheet objects, cell-relative anchors and the shared blip store.

use crate::{
    error::Result,
    report::{Category, ImageKind, Location, Reason, Recorder},
};
use litchi_imgconv::Convert as _;
use litchi_xls::sheet_features as src;
use litchi_xlsx::authoring::{drawing as out, model::Sheet};
use std::{collections::HashMap, sync::Arc};

pub(super) fn digit_width(styles: &litchi_xlsx::authoring::Styles) -> f64 {
    let Some(font) = styles.fonts.first() else {
        return 7.0;
    };
    match (font.name.as_str(), font.height) {
        ("Calibri" | "Aptos Narrow", 220) | ("Arial", 200) => 7.0,
        ("Calibri" | "Aptos Narrow", 240) | ("Verdana", 200) => 8.0,
        _ if font.height > 0 => (f64::from(font.height) / 20.0 * 96.0 / 72.0 * 0.48)
            .round()
            .max(1.0),
        _ => 7.0,
    }
}

pub(super) fn anchor(
    sheet: &Sheet,
    (from, to, behavior): (
        litchi_xls::AnchorPoint,
        litchi_xls::AnchorPoint,
        litchi_xls::AnchorBehavior,
    ),
    digit: f64,
) -> out::Anchor {
    let marker = |p: litchi_xls::AnchorPoint| {
        let column = u32::from(p.column());
        let row = u32::from(p.row());
        let col = sheet
            .columns
            .iter()
            .rev()
            .find(|c| c.first <= column && column <= c.last);
        // ECMA-376 Part 1 §18.3.1.13 includes padding in explicit widths.
        // baseColWidth counts digits before padding and eight-pixel rounding.
        let pixels_for = |w: f64| {
            (((256.0 * w.clamp(0.0, 255.0) + (128.0 / digit).trunc()) / 256.0) * digit).trunc()
                as i64
        };
        let pixels = if col.is_some_and(|c| c.hidden) {
            0
        } else if let Some(w) = col.and_then(|c| c.width) {
            pixels_for(w)
        } else {
            (pixels_for(sheet.default_column_width.unwrap_or(8.0)) + 5 + 7) / 8 * 8
        };
        let info = sheet.rows.get(&row);
        let twips = if info.is_some_and(|r| r.hidden) {
            0
        } else {
            info.and_then(|r| r.height)
                .or(sheet.default_row_height)
                .unwrap_or(255)
        };
        out::Marker::new(
            column,
            row,
            (i64::from(p.x()) * pixels * 9525 + 512) / 1024,
            (i64::from(p.y()) * i64::from(twips) * 635 + 128) / 256,
        )
    };
    out::Anchor::Cells {
        from: marker(from),
        to: marker(to),
        behavior: match behavior {
            litchi_xls::AnchorBehavior::MoveAndResize => out::Behavior::MoveAndResize,
            litchi_xls::AnchorBehavior::MoveWithoutResize => out::Behavior::Move,
            litchi_xls::AnchorBehavior::Absolute => out::Behavior::Fixed,
        },
    }
}

#[derive(Default)]
pub(super) struct Images {
    store: Option<Option<src::Pictures>>,
    images: HashMap<u32, out::Object>,
}

impl Images {
    fn picture(
        &mut self,
        package: &src::Reader<'_>,
        id: u32,
        location: Location,
        rec: &mut Recorder<'_>,
    ) -> Result<Option<out::Object>> {
        if let Some(object) = self.images.get(&id) {
            rec.converted(Category::Images, 1);
            return Ok(Some(object.clone()));
        }
        let store = self
            .store
            .get_or_insert_with(|| package.pictures().ok().flatten());
        let Some(file) = store.as_ref().and_then(|s| s.get(id).ok().flatten()) else {
            rec.dropped(Category::Images, location, Reason::UnreadableSource)?;
            return Ok(None);
        };
        let limits = rec.options().image_limits;
        let (ext, ct, bytes) = match file.extension() {
            "dib"
                if let Some(bmp) = file.data().ok().and_then(|data| {
                    let dib_limits = litchi_imgconv::dib::DibLimits {
                        max_input_bytes: limits.max_encoded_bytes,
                        max_width: limits.max_width,
                        max_height: limits.max_height,
                        max_pixels: limits.max_pixels,
                        max_decoded_bytes: limits.max_uncompressed_bytes,
                        max_output_bytes: limits.max_output_bytes,
                        ..Default::default()
                    };
                    litchi_imgconv::dib::Dib::parse(data, dib_limits)
                        .ok()?
                        .to_bmp()
                        .ok()
                }) =>
            {
                ("bmp", "image/bmp", bmp.into_bytes())
            },
            "pict" | "dib" => {
                let from = if file.extension() == "dib" {
                    ImageKind::Bmp
                } else {
                    ImageKind::Pict
                };
                if rec.options().images == crate::ImagePolicy::Drop {
                    rec.dropped(
                        Category::Images,
                        location,
                        Reason::ImageDroppedByPolicy { from },
                    )?;
                    return Ok(None);
                }
                let Ok(png) = file.png(litchi_imgconv::Options::default().limits(limits)) else {
                    rec.dropped(
                        Category::Images,
                        location,
                        Reason::ImageConversionFailed { from },
                    )?;
                    return Ok(None);
                };
                rec.degraded(
                    Category::Images,
                    location,
                    Reason::Transcoded {
                        from,
                        to: ImageKind::Png,
                    },
                )?;
                ("png", "image/png", png)
            },
            ext => {
                let ct = match ext {
                    "jpg" => "image/jpeg",
                    "png" => "image/png",
                    "wmf" => "image/x-wmf",
                    "emf" => "image/x-emf",
                    "tiff" => "image/tiff",
                    _ => {
                        rec.dropped(Category::Images, location, Reason::NotYetSupported)?;
                        return Ok(None);
                    },
                };
                if !file
                    .data()
                    .is_ok_and(|bytes| bytes.len() <= limits.max_encoded_bytes)
                {
                    rec.dropped(Category::Images, location, Reason::UnreadableSource)?;
                    return Ok(None);
                }
                let Some(bytes) = file
                    .file_data_within(limits.max_uncompressed_bytes as u64)
                    .ok()
                    .flatten()
                else {
                    rec.dropped(Category::Images, location, Reason::UnreadableSource)?;
                    return Ok(None);
                };
                (ext, ct, bytes.into_owned())
            },
        };
        let object = out::Object::Picture {
            bytes: Arc::new(bytes),
            extension: ext,
            content_type: ct,
        };
        rec.converted(Category::Images, 1);
        self.images.insert(id, object.clone());
        Ok(Some(object))
    }
}

fn custom(g: &src::CustomGeometry) -> Option<out::Geometry> {
    use out::Command::*;
    let [left, top, right, bottom] = g.bounds;
    let width = i64::from(right) - i64::from(left);
    let height = i64::from(bottom) - i64::from(top);
    if width < 0 || height < 0 {
        return None;
    }
    let mut points = g.vertices.iter().map(|&(x, y)| {
        let guide = |v: i32| (0x8000_0000..=0x8000_007f).contains(&v.cast_unsigned());
        (!guide(x) && !guide(y)).then_some((
            i64::from(x) - i64::from(left),
            i64::from(y) - i64::from(top),
        ))
    });
    let new_path = || out::Path::new(width.max(1), height.max(1));
    let mut path = new_path();
    let mut paths = Vec::new();
    if g.segments.is_empty() {
        let (x, y) = points.next()??;
        path.commands.push(Move(x, y));
        match g.kind {
            0 | 1 => {
                for p in points {
                    let (x, y) = p?;
                    path.commands.push(Line(x, y));
                }
            },
            2 | 3 => {
                while let Some(p) = points.next() {
                    path.commands
                        .push(Cubic([p?, points.next()??, points.next()??]));
                }
            },
            _ => return None,
        }
        if matches!(g.kind, 1 | 3) {
            path.commands.push(Close);
        }
    } else {
        for &raw in &g.segments {
            match raw >> 13 {
                0 => {
                    for _ in 0..raw & 0x1fff {
                        let (x, y) = points.next()??;
                        path.commands.push(Line(x, y));
                    }
                },
                1 => {
                    for _ in 0..raw & 0x1fff {
                        path.commands.push(Cubic([
                            points.next()??,
                            points.next()??,
                            points.next()??,
                        ]));
                    }
                },
                2 => {
                    let (x, y) = points.next()??;
                    path.commands.push(Move(x, y));
                },
                3 => path.commands.push(Close),
                4 => {
                    if !path.commands.is_empty() {
                        paths.push(std::mem::replace(&mut path, new_path()));
                    }
                },
                5 => match (raw >> 8) & 31 {
                    10 => path.fill = false,
                    11 => path.stroke = false,
                    12..=20 => {},
                    _ => return None,
                },
                _ => return None,
            }
        }
        if points.next().is_some() {
            return None;
        }
    }
    if !path.commands.is_empty() {
        paths.push(path);
    }
    (!paths.is_empty()
        && paths
            .iter()
            .all(|p| matches!(p.commands.first(), Some(Move(..)))))
    .then_some(out::Geometry::Custom(paths))
}

pub(super) fn add(
    package: &src::Reader<'_>,
    sheet: &mut Sheet,
    features: &mut src::DrawingContent,
    images: &mut Images,
    index: usize,
    digit: f64,
    rec: &mut Recorder<'_>,
) -> Result<Vec<(usize, out::Drawing)>> {
    let mut objects = Vec::new();
    let location = Location::Sheet { sheet: index };
    if features.drawing_unreadable {
        rec.dropped(Category::Shapes, location, Reason::UnreadableSource)?;
    }
    for _ in 0..features.drawing_groups {
        rec.dropped(Category::Shapes, location, Reason::NotYetSupported)?;
    }
    for content in features.drawings.drain(..) {
        let d = content.drawing;
        let object_location = Location::SheetObject {
            sheet: index,
            index: content.order,
        };
        if content.ole_preview {
            // A BLIP is the displayed preview. Exporting it as a picture
            // does not transfer the underlying linked or embedded object.
            rec.dropped(
                Category::EmbeddedObjects,
                object_location,
                Reason::NotYetSupported,
            )?;
        }
        let category = if d.kind == src::DrawingKind::Picture {
            Category::Images
        } else {
            Category::Shapes
        };
        let Some(source_anchor) = content.markers else {
            rec.dropped(category, location, Reason::UnreadableSource)?;
            continue;
        };
        let (from, to, _) = source_anchor;
        if d.shape_type == 202
            && ((from.column(), from.x()) == (to.column(), to.x())
                || (from.row(), from.y()) == (to.row(), to.y()))
        {
            // A zero-size text box can become visible when a consumer
            // imports the SpreadsheetDrawing markers.
            rec.degraded(category, object_location, Reason::Approximated)?;
        }
        let object = match d.kind {
            src::DrawingKind::Picture => {
                let Some(id) = content.picture_id else {
                    rec.dropped(category, location, Reason::NotRepresentable)?;
                    continue;
                };
                let Some(object) = images.picture(package, id, location, rec)? else {
                    continue;
                };
                object
            },
            src::DrawingKind::Shape => {
                if content.approximated_paint {
                    rec.degraded(category, location, Reason::Approximated)?;
                }
                let preset = match d.shape_type {
                    202 | 75 => Some("rect"),
                    code => crate::shared::presets::MAP
                        .iter()
                        .find(|(s, _)| *s == code)
                        .map(|(_, p)| *p),
                };
                let geometry = if let Some(g) = content.geometry.as_ref().and_then(custom) {
                    g
                } else if let Some(name) = preset {
                    out::Geometry::Preset(name)
                } else {
                    rec.degraded(category, location, Reason::Approximated)?;
                    out::Geometry::Preset("rect")
                };
                rec.converted(category, 1);
                out::Object::Shape {
                    geometry,
                    fill: d.fill.and_then(|f| match f {
                        src::Fill::Solid(c) => Some(c),
                        _ => None,
                    }),
                    line: d.line.and_then(|l| match l {
                        src::Line::Solid { color, width } => Some((color, width)),
                        _ => None,
                    }),
                    text: d.text,
                    text_box: d.shape_type == 202,
                }
            },
        };
        let mut drawing = out::Drawing::new(
            anchor(sheet, source_anchor, digit),
            d.name.unwrap_or_else(|| format!("Object {}", d.object_id)),
            object,
        );
        drawing.description = d.description;
        drawing.rotation = (d.rotation * 60000.0).round() as i32;
        drawing.flip_h = d.flip_h;
        drawing.flip_v = d.flip_v;
        objects.push((content.order, drawing));
    }
    Ok(objects)
}
