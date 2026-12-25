//! Worksheet picture insertion and drawing property changes.

use super::effects;
use super::{
    Arg, Code, Commit, Data, ElementKind, Feature, FileFormat, Geometry, Kind, Operation, Parent,
    Path, Props, Result, SemanticLimits, ShapeKey, Xlsb, admit, appearance, authored, error,
    feature_path, features, flip_value, invalid, measure, native, xlsb,
};
use features::PictureKey;
use xlsb::drawing::edit::{Change, Edit, PictureFormat, PictureSpec, Placement};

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

fn flip(
    axes: &mut [Option<bool>; 2],
    key: PictureKey,
    name: &'static str,
    arg: &Arg,
) -> Result<()> {
    let values = match key {
        PictureKey::Flip => {
            let (h, v) = flip_value(name, &arg.text().unwrap_or_default())?;
            [Some(h), Some(v)]
        },
        PictureKey::FlipH => [Some(arg.flag()), None],
        PictureKey::FlipV => [None, Some(arg.flag())],
        PictureKey::FlipBoth => [Some(arg.flag()); 2],
        _ => return Err(invalid(name, "expected a picture flip")),
    };
    for (axis, value) in axes.iter_mut().zip(values) {
        if let Some(value) = value
            && axis.replace(value).is_some_and(|old| old != value)
        {
            return Err(invalid(name, "contradictory picture flips"));
        }
    }
    Ok(())
}

impl Geometry {
    fn picture_anchor(&mut self, key: PictureKey, value: String) -> Result<()> {
        if key == PictureKey::Anchor
            && !["oneCell", "twoCell", "absolute"]
                .iter()
                .any(|s| value.eq_ignore_ascii_case(s))
        {
            self.anchor = Some(value);
        } else if self
            .mode
            .as_ref()
            .is_some_and(|m| !m.eq_ignore_ascii_case(&value))
        {
            return Err(invalid("anchorMode", "contradictory anchor modes"));
        } else {
            self.mode = Some(value);
        }
        Ok(())
    }

    fn picture_placement(&mut self) -> Result<Placement> {
        if self.anchor.is_none() && self.mode.is_none() {
            self.mode = Some("twoCell".to_owned());
        }
        let placement = self.placement(None, [0, 0, 5, 5])?;
        if self.anchor.is_some()
            && let Placement::TwoCell { from, to } = placement
        {
            if self
                .mode
                .as_ref()
                .is_some_and(|m| !m.eq_ignore_ascii_case("twoCell"))
            {
                return Err(invalid("anchorMode", "a cell range requires twoCell"));
            }
            for (value, expected, unit) in [
                (self.x, from.col, super::COLUMN_EMU),
                (self.y, from.row, super::ROW_EMU),
                (self.width, to.col - from.col, super::COLUMN_EMU),
                (self.height, to.row - from.row, super::ROW_EMU),
            ] {
                if value.is_some_and(|v| super::emu(v, unit) != i64::from(expected) * unit) {
                    return Err(invalid(
                        "anchor",
                        "the supplied position or size disagrees with the cell anchor",
                    ));
                }
            }
        }
        Ok(placement)
    }
}

// Effects are separate from both the appearance and the placement writers.
// Stage them on the same edit so a later refusal discards the whole command.
#[derive(Default)]
pub(super) struct Format<'a> {
    value: PictureFormat,
    first: Option<&'a str>,
    crop_key: Option<&'a str>,
    replacing_fill: bool,
}

impl<'a> Format<'a> {
    fn split(
        picture: bool,
        op: Operation,
        props: &'a Props<'_>,
        limits: Option<&SemanticLimits>,
    ) -> Result<(Self, Option<Props<'a>>)> {
        use crate::format::workbook::drawing::{PICTURE_KEYS, SHAPE_KEYS};
        let mut format = Self::default();
        let mut rest: Option<Props<'a>> = None;
        let mut seen = 0_u64;
        const { assert!(PICTURE_KEYS.len() <= 64 && SHAPE_KEYS.len() <= 64) };
        let mut crop = false;
        let mut side = false;
        let mut fill = None;
        for (i, (key, value)) in props.iter().enumerate() {
            let wire = key.as_str();
            let field = if picture {
                let (slot, entry) = features::PICTURE_TABLE
                    .resolve(wire)
                    .map_err(|e| e.with_property_wire(wire))?;
                let key = PICTURE_KEYS[slot];
                if key.effect().is_some()
                    || key.side().is_some()
                    || matches!(
                        key,
                        PictureKey::Crop
                            | PictureKey::Opacity
                            | PictureKey::Decorative
                            | PictureKey::Hyperlink
                    )
                {
                    crop |= key == PictureKey::Crop;
                    side |= key.side().is_some();
                    if key.side().is_some() || key == PictureKey::Crop {
                        format.crop_key = Some(wire);
                    }
                    if crop && side {
                        return Err(error(
                            Code::UnsupportedProperty,
                            "use crop or individual edges separately",
                        )
                        .with_property_wire(wire));
                    }
                    Some((
                        slot,
                        entry.spec.name,
                        Some(key),
                        entry.prepare(op, value, |_, v| Ok(Arg::of(v)))?,
                    ))
                } else {
                    None
                }
            } else {
                let (slot, entry) = features::SHAPE_TABLE
                    .resolve(wire)
                    .map_err(|e| e.with_property_wire(wire))?;
                match SHAPE_KEYS[slot] {
                    ShapeKey::Fill => {
                        fill = Some(wire);
                        None
                    },
                    ShapeKey::Hyperlink => Some((
                        slot,
                        entry.spec.name,
                        Some(PictureKey::Hyperlink),
                        entry.prepare(op, value, |_, v| Ok(Arg::of(v)))?,
                    )),
                    ShapeKey::Shadow
                    | ShapeKey::Glow
                    | ShapeKey::Reflection
                    | ShapeKey::SoftEdge
                    | ShapeKey::GradientFill => Some((
                        slot,
                        entry.spec.name,
                        None,
                        entry.prepare(op, value, |_, v| Ok(Arg::of(v)))?,
                    )),
                    _ => None,
                }
            };
            let Some((slot, name, picture_key, arg)) = field else {
                if let Some(remaining) = &mut rest {
                    remaining.push(key.reborrow(), value.reborrow());
                }
                continue;
            };
            if seen & (1 << slot) != 0 {
                return Err(
                    error(Code::UnsupportedProperty, "duplicate drawing property")
                        .with_property_wire(wire),
                );
            }
            seen |= 1 << slot;
            if rest.is_none() {
                if let Some(limits) = limits {
                    appearance::check_staged(props, 0, limits, FileFormat::Xlsb)?;
                }
                format.first = Some(wire);
                let mut remaining = Props::with_capacity(props.len() - 1);
                for (k, v) in props.iter().take(i) {
                    remaining.push(k.reborrow(), v.reborrow());
                }
                rest = Some(remaining);
            }
            if let Some(k) = picture_key {
                effects::picture_property(&mut format.value, k, name, arg.text(), FileFormat::Xlsb)
            } else {
                effects::set(&mut format.value, name, arg.text().as_deref())
            }
            .map_err(|e| e.with_property_wire(wire))?;
        }
        if let Some(fill) = fill
            && format
                .value
                .effects
                .as_ref()
                .is_some_and(|fx| matches!(fx.gradient, Some(Some(_))))
        {
            return Err(
                error(Code::UnsupportedProperty, "choose one shape fill").with_property_wire(fill)
            );
        }
        Ok((format, rest))
    }

    pub(super) fn apply(
        &self,
        edit: &mut Edit,
        sheet: usize,
        kind: ElementKind,
        index: usize,
    ) -> Result<()> {
        let Some(fallback) = self.first.or(self.replacing_fill.then_some("fill")) else {
            return Ok(());
        };
        edit.format_object(sheet, kind, index, &self.value)
            .map_err(|err| {
                if let xlsb::package::PackageError::Refused(reason) = &err {
                    let key = match effects::refusal_key(reason.operation(), &self.value) {
                        Some("gradientFill") if self.replacing_fill => "fill",
                        Some(key) => key,
                        None => self.crop_key.unwrap_or(fallback),
                    };
                    return error(Code::UnsupportedProperty, reason.reason())
                        .with_property_wire(key);
                }
                authored(err).with_property_wire(self.crop_key.unwrap_or(fallback))
            })?;
        Ok(())
    }
}

impl Xlsb {
    pub(super) fn add_drawing(
        &self,
        kind: Kind,
        parent: &Parent,
        props: &Props<'_>,
        max_snapshot_bytes: usize,
    ) -> Result<(Commit, Path<'static>)> {
        let picture = kind == Kind::Picture;
        let unique = effects::coalesce(props, picture)?;
        let props = unique.as_ref().unwrap_or(props);
        let (format, rest) = Format::split(picture, Operation::Add, props, None)?;
        let props = rest.as_ref().unwrap_or(props);
        if picture {
            self.add_picture(parent, props, &format, max_snapshot_bytes)
        } else {
            self.add_shape(parent, props, &format, max_snapshot_bytes)
        }
    }

    fn add_picture(
        &self,
        parent: &Parent,
        props: &Props<'_>,
        format: &Format<'_>,
        max_snapshot_bytes: usize,
    ) -> Result<(Commit, Path<'static>)> {
        let mut src = None;
        let mut name = None;
        let mut description = None;
        let mut title = None;
        let mut rotation = None;
        let mut flips = [None; 2];
        let mut geometry = Geometry::default();
        for (key, name_key, arg) in admit(&features::PICTURE_TABLE, Operation::Add, props)? {
            match key {
                PictureKey::Src => src = arg.text(),
                PictureKey::Name => name = arg.text(),
                PictureKey::Alt => description = arg.text(),
                PictureKey::Title => title = arg.text(),
                PictureKey::Rotation => rotation = Some(arg.number(name_key)?),
                PictureKey::Flip | PictureKey::FlipH | PictureKey::FlipV | PictureKey::FlipBoth => {
                    flip(&mut flips, key, name_key, &arg)?
                },
                PictureKey::X => geometry.x = Some(measure(name_key, &arg)?),
                PictureKey::Y => geometry.y = Some(measure(name_key, &arg)?),
                PictureKey::Width => geometry.width = Some(measure(name_key, &arg)?),
                PictureKey::Height => geometry.height = Some(measure(name_key, &arg)?),
                PictureKey::Anchor | PictureKey::AnchorMode => {
                    geometry.picture_anchor(key, arg.text().unwrap_or_default())?
                },
                _ => return Err(invalid(name_key, "unexpected picture property")),
            }
        }
        let src = src.ok_or_else(|| {
            error(Code::MissingProperty, "a picture needs a src").with_property_wire("src")
        })?;
        let (image, content_type, extension) =
            image_source(&src, xlsb::drawing::edit::MAX_IMAGE_BYTES)?;
        let placement = geometry.picture_placement()?;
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
            flip_h: flips[0].unwrap_or(false),
            flip_v: flips[1].unwrap_or(false),
        };
        let editor = self.editor_for_write()?;
        let mut edit = editor
            .edit_drawings_with_options(feature_edit_options!(drawing, max_snapshot_bytes))
            .map_err(native)?;
        let index = edit.add_picture(parent.sheet, &spec).map_err(authored)?;
        format.apply(&mut edit, parent.sheet, ElementKind::Picture, index)?;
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
        let mut flips = [None; 2];
        let picture = feature.kind == Kind::Picture;
        let unique = effects::coalesce(props, picture)?;
        let props = unique.as_ref().unwrap_or(props);
        let unchanged = element
            .hyperlink
            .as_deref()
            .and_then(|link| effects::without_unchanged_link(props, link));
        let props = unchanged.as_ref().unwrap_or(props);
        let (mut format, rest) = Format::split(picture, Operation::Set, props, Some(limits))?;
        let props = rest.as_ref().unwrap_or(props);
        let kind = if picture {
            ElementKind::Picture
        } else {
            ElementKind::Shape
        };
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
            )
            .map_err(|e| {
                if element.has_gradient() {
                    effects::fill_refusal(e, props)
                } else {
                    e
                }
            })?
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
            if style.fill.is_some() && element.has_gradient() {
                format.value.effects.get_or_insert_default().gradient = Some(None);
                format.replacing_fill = true;
            }
            format.apply(&mut edit, sheet, kind, feature.index as usize)?;
            edit.set_appearance(sheet, id, &style).map_err(authored)?;
            return publish!(self, edit, limits);
        }
        let admitted: Vec<(Option<PictureKey>, Option<ShapeKey>, &'static str, Arg)> = if picture {
            admit(&features::PICTURE_TABLE, Operation::Set, props)?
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
                (
                    Some(
                        key @ (PictureKey::Flip
                        | PictureKey::FlipH
                        | PictureKey::FlipV
                        | PictureKey::FlipBoth),
                    ),
                    _,
                ) => {
                    flip(&mut flips, key, name, &arg)?;
                    continue;
                },
                (_, Some(ShapeKey::Flip)) => "flip",
                (_, Some(ShapeKey::FlipH)) => "flipH",
                (_, Some(ShapeKey::FlipV)) => "flipV",
                (_, Some(ShapeKey::FlipBoth)) => "flipBoth",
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
                    flips[0] = Some(h);
                    flips[1] = Some(v);
                },
                "flipH" => flips[0] = Some(arg.flag()),
                "flipBoth" => {
                    flips[0] = Some(arg.flag());
                    flips[1] = Some(arg.flag());
                },
                _ => flips[1] = Some(arg.flag()),
            }
        }
        [change.flip_h, change.flip_v] = flips;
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
        let editor = self.editor_for_write()?;
        let mut edit = editor
            .edit_drawings_with_options(feature_edit_options!(drawing, limits.max_snapshot_bytes()))
            .map_err(native)?;
        format.apply(&mut edit, sheet, kind, feature.index as usize)?;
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
