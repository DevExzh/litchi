//! Worksheet picture insertion and drawing property changes.

use super::{
    Arg, Code, Commit, Data, ElementKind, Feature, FileFormat, Geometry, Kind, Operation, Parent,
    Path, Props, Result, SemanticLimits, ShapeKey, Xlsb, admit, appearance, authored, error,
    feature_path, features, flip_value, invalid, measure, native, xlsb,
};
use features::PictureKey;
use xlsb::drawing::edit::{Change, PictureSpec, Placement};

/// A picture source: a base64 `data:` URI or a local file path.
fn read_source(src: &str, staged: usize) -> Result<Vec<u8>> {
    let maximum = staged.min(xlsb::drawing::edit::MAX_IMAGE_BYTES);
    if let Some(rest) = src.strip_prefix("data:") {
        let (header, payload) = rest
            .split_once(',')
            .ok_or_else(|| invalid("src", "a data URI needs a comma before its payload"))?;
        if !header.ends_with(";base64") {
            return Err(error(
                Code::UnsupportedCapability,
                "only base64 data URIs are accepted",
            )
            .with_property_wire("src"));
        }
        let payload = payload.trim();
        let padding = payload.len() - payload.trim_end_matches('=').len();
        if (payload.len() / 4 * 3).saturating_sub(padding.min(2)) > maximum {
            return Err(invalid("src", "the image is too large"));
        }
        use base64::Engine as _;
        return base64::engine::general_purpose::STANDARD
            .decode(payload)
            .map_err(|_| invalid("src", "the data URI payload is not base64"));
    }
    crate::format::picture_bytes(src, maximum, |size| {
        if size > maximum {
            return Err(invalid("src", "the image is too large"));
        }
        Ok(())
    })
}

/// The image content type and file extension of `data`, by signature.
fn classify(data: &[u8]) -> Option<(&'static str, &'static str)> {
    if data.starts_with(b"\x89PNG\r\n\x1a\n") {
        Some(("image/png", "png"))
    } else if data.starts_with(&[0xFF, 0xD8, 0xFF]) {
        Some(("image/jpeg", "jpeg"))
    } else if data.starts_with(b"GIF87a") || data.starts_with(b"GIF89a") {
        Some(("image/gif", "gif"))
    } else if data.starts_with(b"BM") {
        Some(("image/bmp", "bmp"))
    } else if data.starts_with(b"II*\0") || data.starts_with(b"MM\0*") {
        Some(("image/tiff", "tiff"))
    } else {
        None
    }
}

fn image_source(src: &str, staged: usize) -> Result<(Vec<u8>, &'static str, &'static str)> {
    let image = read_source(src, staged)?;
    let (content_type, extension) = classify(&image).ok_or_else(|| {
        error(
            Code::UnsupportedCapability,
            "the picture is not a PNG, JPEG, GIF, BMP or TIFF image",
        )
        .with_property_wire("src")
    })?;
    Ok((image, content_type, extension))
}

fn picture_properties(
    operation: Operation,
    props: &Props<'_>,
) -> Result<Vec<(PictureKey, &'static str, Arg)>> {
    use PictureKey::{Anchor, AnchorMode, Flip, FlipBoth, FlipH, FlipV, Height, Width, X, Y};
    let values = admit(&features::PICTURE_TABLE, operation, props)?;
    let mut flips = 0;
    let mut anchor = false;
    let mut dimensions = false;
    let mut mode = false;
    for (key, name, arg) in &values {
        let axes = match key {
            Flip | FlipBoth => 3,
            FlipH => 1,
            FlipV => 2,
            _ => 0,
        };
        if flips & axes != 0 {
            return Err(invalid(name, "a flip axis was assigned more than once"));
        }
        flips |= axes;
        match key {
            Anchor if !is_mode(&arg.text().unwrap_or_default()) => anchor = true,
            Anchor | AnchorMode if mode => return Err(invalid(name, "duplicate anchor mode")),
            Anchor | AnchorMode => mode = true,
            X | Y | Width | Height => dimensions = true,
            _ => {},
        }
    }
    if anchor && (mode || dimensions) {
        return Err(invalid(
            "anchor",
            "a cell anchor already specifies position and size",
        ));
    }
    Ok(values)
}

fn is_mode(value: &str) -> bool {
    ["onecell", "twocell", "absolute"]
        .iter()
        .any(|mode| value.eq_ignore_ascii_case(mode))
}

impl Xlsb {
    pub(super) fn add_picture(
        &self,
        parent: &Parent,
        props: &Props<'_>,
        max_snapshot_bytes: usize,
    ) -> Result<(Commit, Path<'static>)> {
        let mut src = None;
        let mut name = None;
        let mut description = None;
        let mut title = None;
        let mut rotation = None;
        let (mut flip_h, mut flip_v) = (false, false);
        let mut geometry = Geometry::default();
        for (key, name_key, arg) in picture_properties(Operation::Add, props)? {
            match key {
                PictureKey::Src => src = arg.text(),
                PictureKey::Name => name = arg.text(),
                PictureKey::Alt => description = arg.text(),
                PictureKey::Title => title = arg.text(),
                PictureKey::Rotation => rotation = Some(arg.number(name_key)?),
                PictureKey::Flip => {
                    (flip_h, flip_v) = flip_value(name_key, &arg.text().unwrap_or_default())?
                },
                PictureKey::FlipH => flip_h = arg.flag(),
                PictureKey::FlipV => flip_v = arg.flag(),
                PictureKey::FlipBoth => (flip_h, flip_v) = (arg.flag(), arg.flag()),
                PictureKey::X => geometry.x = Some(measure(name_key, &arg)?),
                PictureKey::Y => geometry.y = Some(measure(name_key, &arg)?),
                PictureKey::Width => geometry.width = Some(measure(name_key, &arg)?),
                PictureKey::Height => geometry.height = Some(measure(name_key, &arg)?),
                PictureKey::Anchor => {
                    let value = arg.text().unwrap_or_default();
                    if is_mode(&value) {
                        geometry.mode = Some(value);
                    } else {
                        geometry.anchor = Some(value);
                    }
                },
                PictureKey::AnchorMode => geometry.mode = arg.text(),
                PictureKey::Decorative
                | PictureKey::Hyperlink
                | PictureKey::ContentType
                | PictureKey::FileSize
                | PictureKey::Pending => {},
            }
        }
        let src = src.ok_or_else(|| {
            error(Code::MissingProperty, "a picture needs a src").with_property_wire("src")
        })?;
        let (image, content_type, extension) =
            image_source(&src, xlsb::drawing::edit::MAX_IMAGE_BYTES)?;
        let placement = if geometry.mode.is_none() && geometry.anchor.is_none() {
            geometry.mode = Some("twocell".to_owned());
            geometry.placement(None, [0, 0, 5, 5])?
        } else {
            geometry.placement(None, [0, 0, 5, 5])?
        };
        let name = match name {
            Some(name) => name,
            None => format!(
                "Picture {}",
                self.drawing_count(parent.sheet, Kind::Picture)? + 1
            ),
        };
        let spec = PictureSpec {
            placement,
            name,
            description,
            title,
            image,
            content_type: content_type.to_owned(),
            extension: extension.to_owned(),
            rotation,
            flip_h,
            flip_v,
        };
        let editor = self.editor_for_write()?;
        let mut edit = editor
            .edit_drawings_with_options(feature_edit_options!(drawing, max_snapshot_bytes))
            .map_err(native)?;
        let index = edit.add_picture(parent.sheet, &spec).map_err(authored)?;
        let commit = self.publish(edit.commit().map_err(native)?, 1, max_snapshot_bytes)?;
        Ok((commit, feature_path(parent.sheet, "picture", Some(index))))
    }

    pub(super) fn set_drawing(
        &self,
        sheet: usize,
        feature: &Feature,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let Data::Drawing(element) = &feature.data else {
            return Err(error(
                Code::InternalError,
                "a drawing node holds no element",
            ));
        };
        let mut change = Change::default();
        let mut image = None;
        let mut geometry = Geometry::default();
        let (mut flip_h, mut flip_v) = (None, None);
        let picture = feature.kind == Kind::Picture;
        let style = if picture {
            appearance::take(
                props,
                &features::PICTURE_TABLE,
                true,
                FileFormat::Xlsb,
                limits,
            )?
        } else {
            appearance::take(
                props,
                &features::SHAPE_TABLE,
                false,
                FileFormat::Xlsb,
                limits,
            )?
        };
        if let Some(style) = style {
            let id = element.id.ok_or_else(|| {
                error(
                    Code::UnsupportedCapability,
                    "the drawing object has no unique ID",
                )
            })?;
            let source = self.editor_for_write()?;
            let mut edit = source
                .edit_drawings_with_options(feature_edit_options!(
                    drawing,
                    limits.max_snapshot_bytes()
                ))
                .map_err(native)?;
            edit.set_appearance(sheet, id, &style).map_err(authored)?;
            return publish!(self, edit, limits);
        }
        let admitted: Vec<(Option<PictureKey>, Option<ShapeKey>, &'static str, Arg)> = if picture {
            picture_properties(Operation::Set, props)?
                .into_iter()
                .map(|(key, name, arg)| (Some(key), None, name, arg))
                .collect()
        } else {
            admit(&features::SHAPE_TABLE, Operation::Set, props)?
                .into_iter()
                .map(|(key, name, arg)| (None, Some(key), name, arg))
                .collect()
        };
        for (picture_key, shape_key, name, arg) in admitted {
            let field = match (picture_key, shape_key) {
                (Some(PictureKey::Src), _) => {
                    image = Some(image_source(
                        &arg.text().unwrap_or_default(),
                        limits.max_staged_bytes(),
                    )?);
                    continue;
                },
                (Some(PictureKey::Name), _) | (_, Some(ShapeKey::Name)) => "name",
                (Some(PictureKey::Alt), _) | (_, Some(ShapeKey::Alt)) => "alt",
                (Some(PictureKey::X), _) | (_, Some(ShapeKey::X)) => "x",
                (Some(PictureKey::Y), _) | (_, Some(ShapeKey::Y)) => "y",
                (Some(PictureKey::Width), _) | (_, Some(ShapeKey::Width)) => "width",
                (Some(PictureKey::Height), _) | (_, Some(ShapeKey::Height)) => "height",
                (Some(PictureKey::Rotation), _) | (_, Some(ShapeKey::Rotation)) => "rotation",
                (Some(PictureKey::Flip), _) | (_, Some(ShapeKey::Flip)) => "flip",
                (Some(PictureKey::FlipH), _) | (_, Some(ShapeKey::FlipH)) => "flipH",
                (Some(PictureKey::FlipV), _) | (_, Some(ShapeKey::FlipV)) => "flipV",
                (Some(PictureKey::FlipBoth), _) | (_, Some(ShapeKey::FlipBoth)) => "flipBoth",
                _ => {
                    return Err(
                        error(Code::UnsupportedProperty, "the property is not settable")
                            .with_property_wire(name),
                    );
                },
            };
            match field {
                "name" => change.name = arg.text(),
                "alt" => change.description = Some(arg.text()),
                "x" => geometry.x = Some(measure(name, &arg)?),
                "y" => geometry.y = Some(measure(name, &arg)?),
                "width" => geometry.width = Some(measure(name, &arg)?),
                "height" => geometry.height = Some(measure(name, &arg)?),
                "rotation" => change.rotation = Some(arg.number(name)?),
                "flip" => {
                    let (h, v) = flip_value(name, &arg.text().unwrap_or_default())?;
                    flip_h = Some(h);
                    flip_v = Some(v);
                },
                "flipH" => flip_h = Some(arg.flag()),
                "flipBoth" => {
                    flip_h = Some(arg.flag());
                    flip_v = Some(arg.flag());
                },
                _ => flip_v = Some(arg.flag()),
            }
        }
        change.flip_h = flip_h;
        change.flip_v = flip_v;
        if !geometry.is_empty() {
            change.placement = Some(geometry.placement(element.placement, [0, 0, 5, 5])?);
        }
        if picture {
            // Compare with the projected values before touching the anchor. In
            // particular, cell coordinates do not expose the marker offsets.
            if change.name == element.name {
                change.name = None;
            }
            if change.description.as_ref() == Some(&element.description) {
                change.description = None;
            }
            if change.rotation == element.rotation {
                change.rotation = None;
            }
            change.flip_h = change.flip_h.filter(|&v| v != element.flip_h);
            change.flip_v = change.flip_v.filter(|&v| v != element.flip_v);
            match (&mut change.placement, element.placement) {
                (
                    Some(Placement::OneCell { from, .. }),
                    Some(Placement::OneCell { from: old, .. }),
                ) => {
                    from.col_offset = old.col_offset;
                    from.row_offset = old.row_offset;
                },
                (
                    Some(Placement::TwoCell { from, to }),
                    Some(Placement::TwoCell { from: a, to: b }),
                ) => {
                    from.col_offset = a.col_offset;
                    from.row_offset = a.row_offset;
                    to.col_offset = b.col_offset;
                    to.row_offset = b.row_offset;
                },
                _ => {},
            }
            if change.placement == element.placement {
                change.placement = None;
            }
        }
        let kind = if picture {
            ElementKind::Picture
        } else {
            ElementKind::Shape
        };
        let editor = self.editor_for_write()?;
        let mut edit = editor
            .edit_drawings_with_options(feature_edit_options!(drawing, limits.max_snapshot_bytes()))
            .map_err(native)?;
        if let Some((bytes, content_type, extension)) = image {
            let id = element
                .id
                .ok_or_else(|| invalid("src", "the picture has no drawing ID"))?;
            edit.replace_image(sheet, id, bytes, content_type, extension)
                .map_err(|e| authored(e).with_property_wire("src"))?;
        }
        if change != Change::default() {
            edit.set(sheet, kind, feature.index as usize, &change)
                .map_err(authored)?;
        }
        publish!(self, edit, limits)
    }
}
