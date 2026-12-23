//! Worksheet shape creation and editing of pictures and shapes.
use super::{
    Align, Arg, Change, Code, ColorContext, Commit, Data, ElementKind, Feature, FileFormat, Fill,
    Font, Geometry, Kind, Line, Marker, Operation, Parent, Path, PictureFormat, PictureKey,
    Placement, Props, Result, SemanticLimits, ShapeKey, ShapeSpec, VerticalAlign, Xlsx, admit,
    appearance, arg_color, authored, classify, error, feature_path, features, flip_value, invalid,
    margin, measure, parse_color, part_edit_options, picture, read_source, xlsx,
};

// The registry uses canonical names. Warning-mode retries and diagnostics
// must identify the actual assignment, including the caller's capitalization.
pub(super) fn spelled(error: crate::Error, props: &Props<'_>) -> crate::Error {
    if let Some(name) = error.property_wire()
        && let Some((key, _)) = props.iter().find(|(k, _)| k.eq_ignore_ascii_case(name))
    {
        return error.with_property_wire(key.as_str());
    }
    error
}

pub(super) fn format_error(err: xlsx::Error, format: &PictureFormat) -> crate::Error {
    if let xlsx::Error::Refused(refusal) = &err {
        let key =
            match refusal.operation() {
                key @ ("shadow" | "softEdge" | "glow" | "reflection" | "gradientFill"
                | "hyperlink") => Some(key),
                "effects" | "edit_drawing" => format
                    .effects
                    .as_ref()
                    .and_then(|fx| {
                        [
                            (fx.shadow.is_some(), "shadow"),
                            (fx.glow.is_some(), "glow"),
                            (fx.reflection.is_some(), "reflection"),
                            (fx.soft_edge.is_some(), "softEdge"),
                            (fx.gradient.is_some(), "gradientFill"),
                        ]
                        .into_iter()
                        .find(|(set, _)| *set)
                        .map(|(_, key)| key)
                    })
                    .or_else(|| format.hyperlink.is_some().then_some("hyperlink")),
                _ => None,
            };
        if let Some(key) = key {
            return error(Code::UnsupportedProperty, refusal.reason()).with_property_wire(key);
        }
    }
    authored(err)
}

fn effect_index(key: &str, picture: bool) -> Option<usize> {
    use crate::registry::Access::SetAndAdd;
    match features::SHAPE_TABLE.lookup(key)?.1.access {
        SetAndAdd(ShapeKey::Glow) => Some(0),
        SetAndAdd(ShapeKey::Shadow) => Some(1),
        SetAndAdd(ShapeKey::Reflection) => Some(2),
        SetAndAdd(ShapeKey::SoftEdge) => Some(3),
        SetAndAdd(ShapeKey::GradientFill) if !picture => Some(4),
        SetAndAdd(ShapeKey::Hyperlink) if !picture => Some(5),
        _ => None,
    }
}

// Keep the ordinary admission rules for existing drawing properties. An
// effect may be specified more than once only if all assignments agree.
// Warning mode removes all assignments of a conflicting key together.
pub(super) fn coalesce<'a>(props: &'a Props<'_>, picture: bool) -> Result<Option<Props<'a>>> {
    if props.len() < 2 {
        return Ok(None);
    }
    let mut seen = [None; 6];
    let mut unique = None;
    for (i, (key, value)) in props.iter().enumerate() {
        if let Some(slot) = effect_index(key.as_str(), picture)
            && let Some(previous) = seen[slot].replace(value)
        {
            if previous != value {
                return Err(
                    error(Code::UnsupportedProperty, "conflicting drawing assignments")
                        .with_property_wire(key.as_str()),
                );
            }
            unique.get_or_insert_with(|| {
                let mut prefix = Props::with_capacity(props.len() - 1);
                for (k, v) in props.iter().take(i) {
                    prefix.push(k.reborrow(), v.reborrow());
                }
                prefix
            });
            continue;
        }
        if let Some(filtered) = &mut unique {
            filtered.push(key.reborrow(), value.reborrow());
        }
    }
    Ok(unique)
}

fn split_format<'a>(
    picture: bool,
    props: &'a Props<'_>,
    op: Operation,
    limits: &SemanticLimits,
) -> Result<(PictureFormat, Option<Props<'a>>)> {
    let mut format = PictureFormat::default();
    // Picture effects normally travel with crop and opacity. Title uses
    // the appearance writer, as do a shape's text, fill and outline.
    if picture && !props.iter().any(|(k, _)| k.eq_ignore_ascii_case("title")) {
        return Ok((format, None));
    }
    let special = |k: &str| effect_index(k, picture).is_some();
    if !props.iter().any(|(k, _)| special(k.as_str())) {
        return Ok((format, None));
    }
    appearance::check_staged(props, 0, limits, FileFormat::Xlsx)?;
    let mut rest = Props::with_capacity(props.len());
    let mut assignments = Props::new();
    for (k, v) in props.iter() {
        let target = if special(k.as_str()) {
            &mut assignments
        } else {
            // Report unknown keys before the appearance writer checks
            // combinations so warning mode can retry the remaining keys.
            if picture {
                features::PICTURE_TABLE.resolve(k.as_str()).map(|_| ())
            } else {
                features::SHAPE_TABLE.resolve(k.as_str()).map(|_| ())
            }
            .map_err(|e| e.with_property_wire(k.as_str().to_owned()))?;
            &mut rest
        };
        target.push(k.reborrow(), v.reborrow());
    }
    if picture {
        for (key, name, arg) in picture::admit(op, &assignments)? {
            picture::picture_property(&mut format, key, name, &arg)?;
        }
        return Ok((format, Some(rest)));
    }
    for (k, name, arg) in admit(&features::SHAPE_TABLE, op, &assignments)? {
        if k == ShapeKey::Hyperlink {
            picture::picture_property(&mut format, PictureKey::Hyperlink, name, &arg)?;
        } else {
            super::super::effects::set(&mut format, name, arg.text().as_deref())?;
        }
    }
    if format
        .effects
        .as_ref()
        .is_some_and(|e| matches!(e.gradient, Some(Some(_))))
        && rest.iter().any(|(k, _)| k.eq_ignore_ascii_case("fill"))
    {
        return Err(
            error(Code::UnsupportedProperty, "choose one shape fill").with_property_wire("fill")
        );
    }
    Ok((format, Some(rest)))
}

impl Xlsx {
    pub(super) fn drawing_count(&self, sheet: usize, kind: Kind) -> Result<usize> {
        Ok(self.features_of(sheet, kind)?.len())
    }

    fn shape_spec(
        &self,
        parent: &Parent,
        props: &Props<'_>,
        count: Option<usize>,
    ) -> Result<ShapeSpec> {
        let mut spec = ShapeSpec::new(
            Placement::TwoCell {
                from: Marker::cell(1, 1),
                to: Marker::cell(6, 4),
            },
            String::new(),
        );
        let mut name = None;
        let mut geometry = Geometry::default();
        for (key, name_key, arg) in admit(&features::SHAPE_TABLE, Operation::Add, props)? {
            let text = || arg.text().unwrap_or_default();
            match key {
                ShapeKey::Name => name = arg.text(),
                ShapeKey::Text => spec.text = Some(text().replace("\\n", "\n")),
                ShapeKey::Geometry => spec.geometry = text(),
                ShapeKey::X => geometry.x = Some(measure(name_key, &arg)?),
                ShapeKey::Y => geometry.y = Some(measure(name_key, &arg)?),
                ShapeKey::Width => geometry.width = Some(measure(name_key, &arg)?),
                ShapeKey::Height => geometry.height = Some(measure(name_key, &arg)?),
                ShapeKey::Anchor => geometry.anchor = arg.text(),
                ShapeKey::Fill => {
                    let value = text();
                    spec.fill = Some(if value.eq_ignore_ascii_case("none") {
                        Fill::None
                    } else if let Some(name) = xlsx::drawing::edit::canonical(
                        xlsx::drawing::edit::SCHEME_COLORS,
                        value.trim(),
                    ) {
                        Fill::Scheme(name)
                    } else {
                        Fill::Solid(parse_color(name_key, &value, ColorContext::Drawing)?)
                    });
                },
                ShapeKey::Line => {
                    let value = text();
                    spec.line = Some(if value.eq_ignore_ascii_case("none") {
                        Line::None
                    } else {
                        let mut parts = value.split(':');
                        let color = parse_color(
                            name_key,
                            parts.next().unwrap_or(""),
                            ColorContext::Drawing,
                        )?;
                        let width = parts
                            .next()
                            .map(|width| {
                                width
                                    .trim()
                                    .trim_end_matches("pt")
                                    .parse::<f64>()
                                    .ok()
                                    .filter(|points| points.is_finite() && *points >= 0.0)
                                    .map(|points| {
                                        #[allow(
                                            clippy::cast_possible_truncation,
                                            reason = "bounded line width"
                                        )]
                                        let emu = (points * 12_700.0).round() as i64;
                                        emu
                                    })
                                    .ok_or_else(|| {
                                        invalid(name_key, "the line width is a number of points")
                                    })
                            })
                            .transpose()?;
                        let dash = parts
                            .next()
                            .map(|dash| {
                                xlsx::drawing::edit::PresetDash::from_token_ignore_case(dash.trim())
                                    .ok_or_else(|| {
                                        invalid(name_key, "the line style is a preset dash")
                                    })
                            })
                            .transpose()?;
                        Line::Solid { color, width, dash }
                    });
                },
                ShapeKey::Font => spec.font.name = arg.text(),
                ShapeKey::Size => {
                    if let Arg::Length(length) = arg {
                        spec.font.size = Some(length.points());
                    }
                },
                ShapeKey::Bold => spec.font.bold = Some(arg.flag()),
                ShapeKey::Italic => spec.font.italic = Some(arg.flag()),
                ShapeKey::Underline => {
                    spec.font.underline = match text().to_ascii_lowercase().as_str() {
                        "single" | "true" | "sng" => Some(xlsx::drawing::edit::Underline::Single),
                        "double" | "dbl" => Some(xlsx::drawing::edit::Underline::Double),
                        "none" | "false" | "" => None,
                        _ => return Err(invalid(name_key, "underline is single, double or none")),
                    };
                },
                ShapeKey::Color => {
                    spec.font.color = Some(arg_color(name_key, &arg, ColorContext::Drawing)?)
                },
                ShapeKey::Align => {
                    spec.align = Some(match text().to_ascii_lowercase().as_str() {
                        "left" | "l" => Align::Left,
                        "center" | "centre" | "ctr" => Align::Center,
                        "right" | "r" => Align::Right,
                        "justify" | "just" => Align::Justify,
                        _ => {
                            return Err(invalid(
                                name_key,
                                "align is left, center, right or justify",
                            ));
                        },
                    });
                },
                ShapeKey::Valign => {
                    spec.valign = Some(match text().to_ascii_lowercase().as_str() {
                        "top" | "t" => VerticalAlign::Top,
                        "middle" | "center" | "ctr" => VerticalAlign::Middle,
                        "bottom" | "b" => VerticalAlign::Bottom,
                        _ => return Err(invalid(name_key, "valign is top, middle or bottom")),
                    });
                },
                ShapeKey::Rotation => spec.rotation = Some(arg.number(name_key)?),
                ShapeKey::Flip => (spec.flip_h, spec.flip_v) = flip_value(name_key, &text())?,
                ShapeKey::FlipH => spec.flip_h = arg.flag(),
                ShapeKey::FlipV => spec.flip_v = arg.flag(),
                ShapeKey::FlipBoth => (spec.flip_h, spec.flip_v) = (arg.flag(), arg.flag()),
                ShapeKey::Margin => spec.margin = Some(margin(name_key, &text())?),
                ShapeKey::Alt => spec.description = arg.text(),
                ShapeKey::Hyperlink
                | ShapeKey::Shadow
                | ShapeKey::Glow
                | ShapeKey::Reflection
                | ShapeKey::SoftEdge
                | ShapeKey::GradientFill => {
                    return Err(error(
                        Code::UnsupportedProperty,
                        "the drawing property needs an object edit",
                    )
                    .with_property_wire(name_key));
                },
            }
        }
        if !geometry.is_empty() {
            if geometry.mode.is_none() {
                geometry.mode = Some("twocell".to_owned());
            }
            spec.placement = geometry.placement(None, [1, 1, 5, 3])?;
        }
        spec.name = match name {
            Some(name) => name,
            None => format!(
                "Shape {}",
                match count {
                    Some(count) => count,
                    None => self.drawing_count(parent.sheet, Kind::Shape)?,
                } + 1
            ),
        };
        let _: &Font = &spec.font;
        Ok(spec)
    }

    pub(super) fn add_shape(
        &self,
        parent: &Parent,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let unique = coalesce(props, false)?;
        let props = unique.as_ref().unwrap_or(props);
        let (format, rest) = split_format(false, props, Operation::Add, limits)?;
        let spec = self.shape_spec(parent, rest.as_ref().unwrap_or(props), None)?;
        let source = self.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
        let mut edit = source
            .edit_drawings_with_options(part_edit_options(&source, limits.max_snapshot_bytes()))?;
        let index = edit.add_shape(parent.sheet, &spec).map_err(authored)?;
        if format != PictureFormat::default() {
            edit.format_shape(parent.sheet, index, &format)
                .map_err(|e| format_error(e, &format))?;
        }
        let commit = edit.commit()?;
        let changed = commit.diagnostics().changed();
        let native_patch_bytes = commit.patch().retained_bytes();
        let commit = self.publish_with_limit(
            source,
            commit.into_package(),
            changed,
            native_patch_bytes,
            limits.max_snapshot_bytes(),
        )?;
        Ok((commit, feature_path(parent.sheet, "shape", Some(index))))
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
        let picture = feature.kind == Kind::Picture;
        let unique = if picture {
            None
        } else {
            coalesce(props, false)?
        };
        let props = unique.as_ref().unwrap_or(props);
        let remaining = element
            .hyperlink
            .as_deref()
            .and_then(|link| picture::without_unchanged_link(props, link));
        let props = remaining.as_ref().unwrap_or(props);
        let (mut overlay, rest) = split_format(picture, props, Operation::Set, limits)?;
        let props = rest.as_ref().unwrap_or(props);
        let style = if picture {
            appearance::take(
                props,
                &features::PICTURE_TABLE,
                true,
                FileFormat::Xlsx,
                limits,
            )?
        } else {
            appearance::take(
                props,
                &features::SHAPE_TABLE,
                false,
                FileFormat::Xlsx,
                limits,
            )
            .map_err(|e| {
                // Appearance and placement still use separate writers.
                // Attribute that combination refusal to the replacement fill.
                if e.code() == Code::InvalidArgument
                    && e.property_wire().is_none()
                    && element.has_gradient()
                    && props.iter().any(|(k, _)| k.eq_ignore_ascii_case("fill"))
                {
                    error(Code::UnsupportedProperty, e.message()).with_property_wire("fill")
                } else {
                    e
                }
            })?
        };
        if let Some(style) = style {
            // An explicit solid fill replaces a local gradient. Clear it in
            // the same transaction before the solid-fill writer runs.
            let replace_gradient = style.fill.is_some() && element.has_gradient();
            if replace_gradient {
                overlay.effects.get_or_insert_default().gradient = Some(None);
            }
            let id = element.id.ok_or_else(|| {
                error(
                    Code::UnsupportedCapability,
                    "the drawing object has no unique ID",
                )
            })?;
            let source = self.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
            let mut edit = source.edit_drawings_with_options(part_edit_options(
                &source,
                limits.max_snapshot_bytes(),
            ))?;
            if overlay != PictureFormat::default() {
                let index = feature.index as usize;
                if picture {
                    edit.format_picture(sheet, index, &overlay)
                } else {
                    edit.format_shape(sheet, index, &overlay)
                }
                .map_err(|e| {
                    let err = format_error(e, &overlay);
                    if replace_gradient && err.property_wire() == Some("gradientFill") {
                        err.with_property_wire("fill")
                    } else {
                        err
                    }
                })?;
            }
            edit.set_appearance(sheet, id, &style).map_err(authored)?;
            let commit = edit.commit()?;
            let changed = commit.diagnostics().changed();
            let charge = commit.patch().retained_bytes();
            return self.publish_with_limit(
                source,
                commit.into_package(),
                changed,
                charge,
                limits.max_snapshot_bytes(),
            );
        }
        let Assignment {
            change,
            format,
            image,
        } = assignment(picture, element.placement, props, limits)?;
        let kind = if picture {
            ElementKind::Picture
        } else {
            ElementKind::Shape
        };
        let source = self.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
        let mut edit = source
            .edit_drawings_with_options(part_edit_options(&source, limits.max_snapshot_bytes()))?;
        // A `src`-only set leaves the anchor alone: no anchor rewrite.
        if overlay != PictureFormat::default() {
            edit.format_shape(sheet, feature.index as usize, &overlay)
                .map_err(|e| format_error(e, &overlay))?;
        }
        if format != PictureFormat::default() {
            edit.format_picture(sheet, feature.index as usize, &format)
                .map_err(|e| format_error(e, &format))?;
        }
        if (image.is_none()
            && format == PictureFormat::default()
            && overlay == PictureFormat::default())
            || change != Change::default()
        {
            edit.set(sheet, kind, feature.index as usize, &change)
                .map_err(authored)?;
        }
        if let Some((bytes, content_type, extension)) = image {
            // Path resolution read the picture; the leaf does not read the
            // drawing again to find its image.
            edit.replace_element_image(
                sheet,
                feature.index as usize,
                element,
                bytes,
                content_type,
                extension,
            )
            .map_err(|failure| authored(failure).with_property_wire("src"))?;
        }
        let commit = edit.commit()?;
        let changed = commit.diagnostics().changed();
        let native_patch_bytes = commit.patch().retained_bytes();
        self.publish_with_limit(
            source,
            commit.into_package(),
            changed,
            native_patch_bytes,
            limits.max_snapshot_bytes(),
        )
    }
}

struct Assignment {
    change: Change,
    format: PictureFormat,
    image: Option<(Vec<u8>, &'static str, &'static str)>,
}

fn assignment(
    picture: bool,
    placement: Option<Placement>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Assignment> {
    let mut change = Change::default();
    let mut geometry = Geometry::default();
    let (mut flip_h, mut flip_v) = (None, None);
    let mut format = PictureFormat::default();
    // A new image for the picture.
    let mut image = None;
    let admitted: Vec<(Option<PictureKey>, Option<ShapeKey>, &'static str, Arg)> = if picture {
        picture::admit(Operation::Set, props)?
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
            (Some(PictureKey::Src), _) => "src",
            (Some(key), _) => {
                picture::picture_property(&mut format, key, name, &arg)?;
                continue;
            },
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
            "src" => {
                let src = arg.text().ok_or_else(|| {
                    error(Code::InvalidValue, "src names an image file or a data URI")
                        .with_property_wire("src")
                })?;
                let bytes = read_source(&src, limits.max_staged_bytes())?;
                let (content_type, extension) = classify(&bytes).ok_or_else(|| {
                    error(
                        Code::UnsupportedCapability,
                        "the picture is not a PNG, JPEG, GIF, BMP or TIFF image",
                    )
                    .with_property_wire("src")
                })?;
                image = Some((bytes, content_type, extension));
            },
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
        change.placement = Some(geometry.placement(placement, [0, 0, 5, 5])?);
    }
    Ok(Assignment {
        change,
        format,
        image,
    })
}

/// Exclude whole-part writes before opening or scanning a drawing.
/// Property aliases share the same registry entries as single commands.
pub(crate) fn batch_drawing_keys(name: &str, add: bool, props: Option<&Props<'_>>) -> bool {
    use crate::registry::Access;
    if name.eq_ignore_ascii_case("picture") {
        return props.is_none_or(|props| {
            props.iter().all(|(key, _)| {
                let Some((_, entry)) = features::PICTURE_TABLE.lookup(key.as_str()) else {
                    return false;
                };
                match entry.access {
                    Access::SetAndAdd(PictureKey::Hyperlink) => false,
                    Access::SetAndAdd(PictureKey::Title | PictureKey::Src) | Access::Add(_) => add,
                    Access::SetAndAdd(_) => true,
                    _ => false,
                }
            })
        });
    }
    name.eq_ignore_ascii_case("shape")
        && props.is_none_or(|props| {
            props.iter().all(|(key, _)| {
                let Some((_, entry)) = features::SHAPE_TABLE.lookup(key.as_str()) else {
                    return false;
                };
                match entry.access {
                    Access::SetAndAdd(
                        ShapeKey::Shadow
                        | ShapeKey::Glow
                        | ShapeKey::Reflection
                        | ShapeKey::SoftEdge
                        | ShapeKey::GradientFill
                        | ShapeKey::Hyperlink,
                    ) => false,
                    Access::SetAndAdd(
                        ShapeKey::Name
                        | ShapeKey::Alt
                        | ShapeKey::X
                        | ShapeKey::Y
                        | ShapeKey::Width
                        | ShapeKey::Height
                        | ShapeKey::Rotation
                        | ShapeKey::Flip
                        | ShapeKey::FlipH
                        | ShapeKey::FlipV
                        | ShapeKey::FlipBoth,
                    ) => true,
                    Access::SetAndAdd(_) | Access::Add(_) => add,
                    _ => false,
                }
            })
        })
}

// Only ordinal paths can reuse the anchor index. Selectors, effects,
// click links and image replacement use the whole-drawing editor.
pub(crate) fn drawing_batch(
    file: &Xlsx,
    items: &[crate::BatchItem<'_>],
    limits: &SemanticLimits,
    at: &mut usize,
) -> Option<super::super::BatchWrite> {
    use super::{Nav, NodePlacement, Predicate};
    use crate::batch::BatchOp;
    let budget = limits.max_snapshot_bytes();
    let source = file.editor_for_write_with_snapshot_limit(budget).ok()?;
    // The command loop joins only identical parent spellings. Resolve
    // that worksheet once, without looking up the target in the source
    // drawing again after each insertion or removal.
    let first = items.first()?;
    let sheet = if first.command == crate::batch::Command::Add {
        first.parent.as_deref().or(first.path.as_deref())?
    } else {
        first.path.as_deref()?.rsplit_once('/')?.0
    };
    let parent_path = crate::path::PathArg::parse(sheet).ok()?;
    let parent =
        super::parent(&crate::path::resolve::get(&Nav::new(file), &parent_path).ok()?).ok()?;
    if parent.reference.is_some() {
        return None;
    }
    let mut run = source
        .edit_drawings_with_options(part_edit_options(&source, budget))
        .ok()?
        .batch(parent.sheet)
        .ok()?;
    let mut outcomes = Vec::new();
    let mut image_bytes = 0usize;
    for (i, item) in items.iter().enumerate() {
        *at = i;
        let op = BatchOp::try_from(item).ok()?;
        let (name, index) = match &op {
            BatchOp::Add { node, .. }
                if matches!(node.placement(), None | Some(NodePlacement::End)) =>
            {
                (node.kind_name(), 0)
            },
            BatchOp::Set { target, .. } | BatchOp::Remove { target } => {
                let path = target.path()?;
                crate::path::arg::validate(path).ok()?;
                let [_, step] = path.path().steps() else {
                    return None;
                };
                let [Predicate::Index(index)] = step.predicates() else {
                    return None;
                };
                if !path.is_absolute() {
                    return None;
                }
                (step.name(), index.get())
            },
            _ => return None,
        };
        let picture = name.eq_ignore_ascii_case("picture");
        let kind = if picture {
            ElementKind::Picture
        } else if name.eq_ignore_ascii_case("shape") {
            ElementKind::Shape
        } else {
            return None;
        };
        // An out-of-range target has not touched the staging. Publish
        // its entire prefix once, then let normal resolution report it.
        if !matches!(op, BatchOp::Add { .. }) && index >= run.count(kind) {
            if i == 0 {
                return None;
            }
            break;
        }
        outcomes.push(match op {
            BatchOp::Add { node, .. } => {
                let count = Some(run.count(kind));
                let (tag, index) = if picture {
                    let (spec, format) = file
                        .picture_spec(&parent, node.props(), limits, count)
                        .ok()?;
                    image_bytes = image_bytes.checked_add(spec.image.len())?;
                    if image_bytes > budget {
                        return None;
                    }
                    let index = run.add_picture(&spec).ok()?;
                    if format != PictureFormat::default() {
                        run.set(kind, index, &Change::default(), &format).ok()?;
                    }
                    ("picture", index)
                } else {
                    let spec = file.shape_spec(&parent, node.props(), count).ok()?;
                    ("shape", run.add_shape(&spec).ok()?)
                };
                (
                    true,
                    Some(Box::new(feature_path(parent.sheet, tag, Some(index)))),
                )
            },
            BatchOp::Set { props, .. } => {
                let Assignment {
                    change,
                    format,
                    image: None,
                } = assignment(picture, run.placement(kind, index), &props, limits).ok()?
                else {
                    return None;
                };
                (run.set(kind, index, &change, &format).ok()?, None)
            },
            BatchOp::Remove { .. } => {
                run.remove(kind, index).ok()?;
                (true, None)
            },
            _ => return None,
        });
    }
    *at = outcomes.len();
    let (target, changed, charge) = super::split(run.commit().ok()?);
    let commit = file
        .publish_with_limit(source, target, changed, charge, budget)
        .ok()?;
    Some((commit, outcomes, Vec::new()))
}

#[cfg(test)]
mod tests {
    use super::{Props, batch_drawing_keys};

    #[test]
    fn whole_drawing_properties_do_not_start_an_anchor_run() {
        for key in ["src", "image", "path", "title"] {
            let props = Props::from_wire([(key, "picture")]);
            assert!(batch_drawing_keys("picture", true, Some(&props)), "{key}");
            assert!(!batch_drawing_keys("picture", false, Some(&props)), "{key}");
        }
        for key in [
            "shadow",
            "glow",
            "reflection",
            "softEdge",
            "gradientFill",
            "hyperlink",
        ] {
            let props = Props::from_wire([("alt", "caption"), (key, "true")]);
            for add in [true, false] {
                assert!(!batch_drawing_keys("shape", add, Some(&props)), "{key}");
            }
        }
        for key in ["hyperlink", "unknown"] {
            let props = Props::from_wire([("alt", "caption"), (key, "other")]);
            for add in [true, false] {
                assert!(!batch_drawing_keys("picture", add, Some(&props)), "{key}");
            }
        }
    }
}
