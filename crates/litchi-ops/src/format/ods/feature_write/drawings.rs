//! Atomic worksheet drawing requests and embedded image admission.
use super::{
    Code, ColorContext, Commit, Data, Feature, FileFormat, Frame, Kind, Ods, Operation, Parent,
    Path, Props, Result, SemanticLimits, admit, arg_color, drawing_kind, error, feature_path,
    features, invalid, missing, native, placement, publish, sf, shape_geometry, sheet_name, stroke,
};
use crate::format::ods::{
    drawing,
    features::{PictureKey, ShapeKey},
};
use litchi_ods::{
    advanced::sheet_features::{DrawingChange, DrawingSpec},
    document::{Collision, Resource},
};
#[inline(never)]
fn resource(file: &Ods, src: &str) -> Result<Resource> {
    use crate::format::odf_picture;
    let package = file.materialized()?;
    let limit = package.limits().max_resource_bytes();
    let load = || {
        if let Some(path) = src.strip_prefix("cid:") {
            if !path.starts_with("Pictures/") {
                return Err(invalid("src", "invalid embedded picture path"));
            }
            if package
                .picture_size(path)
                .map_err(native)?
                .is_some_and(|n| n > limit as u64)
            {
                return Err(invalid("src", "the image is too large"));
            }
            let image = package
                .resource(path)
                .map_err(native)?
                .ok_or_else(|| invalid("src", "missing embedded picture"))?;
            drawing::validate(&image)?;
            return Ok(image);
        }
        let (bytes, format, _) = odf_picture::payload(src, limit, FileFormat::Ods)?;
        package.picture_resource(bytes, format).map_err(native)
    };
    load().map_err(|e| e.with_property_wire("src"))
}

#[inline(never)]
pub(super) fn add_drawing(
    file: &Ods,
    parent: &Parent,
    picture: bool,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    let kind = if picture { Kind::Picture } else { Kind::Shape };
    let mut format = Vec::new();
    let mut frame = Frame::default();
    let original = &[];
    let mut spec = DrawingSpec {
        name: String::new(),
        description: None,
        title: None,
        frame: [0.0; 4],
        end_cell: None,
        geometry: (!picture).then(|| "rectangle".to_owned()),
        text: None,
        fill: None,
        line: None,
        image: None,
    };
    let mut effects = drawing::Effects::default();
    let mut position = placement::Position::default();
    let mut placement = sf::drawing::Placement::default();
    let mut src = None;
    let mut textbox = false;
    if picture {
        for (key, name, arg) in admit(&features::PICTURE_TABLE, Operation::Add, props)? {
            if let Some(attr) = key.attr() {
                drawing::stage(&mut format, original, attr, name, &arg)?;
                continue;
            }
            match key {
                PictureKey::Src => src = arg.text(),
                PictureKey::Name => spec.name = arg.text().unwrap_or_default(),
                PictureKey::Alt => spec.description = arg.text(),
                PictureKey::Title => spec.title = arg.text(),
                PictureKey::X => position.set(0, name, &arg)?,
                PictureKey::Y => position.set(1, name, &arg)?,
                PictureKey::Width => position.set(2, name, &arg)?,
                PictureKey::Height => position.set(3, name, &arg)?,
                PictureKey::Anchor => position.anchor = arg.text(),
                PictureKey::AnchorMode => position.mode = arg.text(),
                _ => effects.set(key, name, &arg)?,
            }
        }
    } else {
        for (key, name, arg) in admit(&features::SHAPE_TABLE, Operation::Add, props)? {
            let text = || arg.text().unwrap_or_default();
            if let Some(attr) = key.attr() {
                drawing::stage(&mut format, original, attr, name, &arg)?;
                continue;
            }
            match key {
                ShapeKey::Name => spec.name = text(),
                ShapeKey::Anchor => position.anchor = arg.text(),
                ShapeKey::Rotation => effects.set(PictureKey::Rotation, name, &arg)?,
                ShapeKey::Text => spec.text = Some(text().replace("\\n", "\n")),
                ShapeKey::Geometry => {
                    textbox = text().trim().eq_ignore_ascii_case("textbox");
                    spec.geometry = Some(shape_geometry(name, &text())?.to_owned());
                },
                ShapeKey::X => frame.set(0, name, &arg)?,
                ShapeKey::Y => frame.set(1, name, &arg)?,
                ShapeKey::Width => frame.set(2, name, &arg)?,
                ShapeKey::Height => frame.set(3, name, &arg)?,
                ShapeKey::Fill => {
                    let value = text();
                    spec.fill = Some(if value.trim().eq_ignore_ascii_case("none") {
                        None
                    } else {
                        Some(arg_color(name, &arg, ColorContext::Drawing)?)
                    });
                },
                ShapeKey::Line => spec.line = Some(stroke(name, &text())?),
                ShapeKey::Alt => spec.description = arg.text(),
                _ => {},
            }
        }
        if textbox {
            spec.fill.get_or_insert(None);
            spec.line.get_or_insert(None);
        }
    }
    // Defaults: a 5.08 cm square for a picture, a 5 by 2.5 cm shape, at
    // the parent cell's corner when the parent is a cell (approximated by
    // LibreOffice's default 2.258 cm columns and 0.452 cm rows).
    let origin = parent.reference.map_or([0.0, 0.0], |(row, column, _, _)| {
        [f64::from(column) * 2.258, f64::from(row) * 0.452]
    });
    let defaults = if picture {
        [origin[0], origin[1], 5.08, 5.08]
    } else {
        [origin[0], origin[1], 5.0, 2.5]
    };
    spec.frame = frame.resolve(defaults);
    let existing = features::list(file, parent.sheet, kind)?;
    if spec.name.is_empty() {
        let prefix = if picture { "Picture" } else { "Shape" };
        spec.name = format!("{prefix} {}", existing.len() + 1);
    }
    let position_key = position.anchor_key();
    if picture || position.anchor.is_some() {
        if !picture {
            position.frame = frame;
        }
        position.add(file, parent, &mut spec, &mut placement)?;
    }
    // Calc fits custom shapes to their text unless the style fixes the frame.
    if !picture && placement.cell.is_some() && effects.rotation.is_none() {
        effects.rotation = Some(0.);
    }
    let resource = if picture {
        let src = src.ok_or_else(|| missing("src", "a picture needs a src"))?;
        let image = resource(file, &src)?;
        spec.image = Some(image.path().to_owned());
        Some((image, Collision::ReuseEquivalent))
    } else {
        None
    };
    effects.apply(
        &mut format,
        spec.frame,
        resource
            .as_ref()
            .and_then(|(image, _)| drawing::extent(image.as_bytes())),
        None,
    )?;
    let name = sheet_name(file, parent.sheet)?;
    let mut index = 0;
    let commit = publish(file, limits, |edit| {
        index = edit
            .add_sheet_drawing_at(&name, &spec, resource, &placement)
            .map_err(|err| placement::refusal(err, position_key))?;
        if !format.is_empty() {
            edit.format_sheet_drawings(
                &name,
                &[sf::drawing::Assignment {
                    kind: drawing_kind(kind),
                    index,
                    format,
                }],
            )
            .map_err(native)?;
        }
        Ok(())
    })?;
    Ok((
        commit,
        feature_path(parent.sheet, features::step_name(kind), Some(index)),
    ))
}

/// Only drawing style changes are independent across distinct positions.
pub(in crate::format::ods) fn drawing_plan(
    feature: &Feature,
    props: &Props<'_>,
) -> Result<Option<sf::drawing::Assignment>> {
    let Data::Drawing(frame) = &feature.data else {
        return Ok(None);
    };
    let original = &frame.format;
    let mut format = Vec::new();
    if feature.kind == Kind::Picture {
        for (key, name, arg) in admit(&features::PICTURE_TABLE, Operation::Set, props)
            .map_err(|e| placement::spelled(e, props))?
        {
            let Some(attr) = key.attr() else {
                return Ok(None);
            };
            drawing::stage(&mut format, original, attr, name, &arg)
                .map_err(|e| placement::spelled(e, props))?;
        }
    } else {
        for (key, name, arg) in admit(&features::SHAPE_TABLE, Operation::Set, props)
            .map_err(|e| placement::spelled(e, props))?
        {
            let Some(attr) = key.attr() else {
                return Ok(None);
            };
            drawing::stage(&mut format, original, attr, name, &arg)
                .map_err(|e| placement::spelled(e, props))?;
        }
    }
    Ok(Some(sf::drawing::Assignment {
        kind: drawing_kind(feature.kind),
        index: feature.index as usize,
        format,
    }))
}

#[inline(never)]
pub(super) fn set_drawing(
    file: &Ods,
    sheet: u32,
    feature: &Feature,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let Data::Drawing(frame) = &feature.data else {
        return Err(error(
            Code::InternalError,
            "a drawing node holds no drawing",
        ));
    };
    let (drawing, original, info) = (&frame.drawing, &frame.format, &frame.image);
    let picture = feature.kind == Kind::Picture;
    let mut change = DrawingChange::default();
    let mut format = Vec::new();
    let mut set_name = |value: Option<String>| -> Result<()> {
        change.name = Some(
            value
                .filter(|name| !name.is_empty())
                .ok_or_else(|| invalid("name", "a drawing name cannot be empty"))?,
        );
        Ok(())
    };
    let mut position = placement::Position::default();
    let mut effects = drawing::Effects::default();
    let mut update = sf::drawing::Update::default();
    let mut description = None;
    if picture {
        for (key, name, arg) in admit(&features::PICTURE_TABLE, Operation::Set, props)? {
            if let Some(attr) = key.attr() {
                drawing::stage(&mut format, original, attr, name, &arg)?;
                continue;
            }
            match key {
                PictureKey::Name => set_name(arg.text())?,
                PictureKey::Alt => description = Some(arg.text()),
                PictureKey::X => position.set(0, name, &arg)?,
                PictureKey::Y => position.set(1, name, &arg)?,
                PictureKey::Width => position.set(2, name, &arg)?,
                PictureKey::Height => position.set(3, name, &arg)?,
                PictureKey::Title => update.title = Some(arg.text()),
                PictureKey::Src => {
                    let src = arg
                        .text()
                        .ok_or_else(|| invalid("src", "a picture needs a src"))?;
                    if Some(&src) != drawing.image.as_ref() {
                        let new = resource(file, &src)?;
                        let path = drawing
                            .image
                            .as_deref()
                            .and_then(|p| litchi_odf_common::package::resolve_package_path(p).ok());
                        let same = if let Some(path) = path {
                            path == new.path()
                                || (info.size == i64::try_from(new.as_bytes().len()).ok()
                                    && file
                                        .materialized()?
                                        .resource(&path)
                                        .ok()
                                        .flatten()
                                        .is_some_and(|old| old.as_bytes() == new.as_bytes()))
                        } else {
                            false
                        };
                        if !same {
                            update.resource = Some(new);
                        }
                    }
                },
                _ => effects.set(key, name, &arg)?,
            }
        }
        if update.title.as_ref() == Some(&drawing.title) {
            update.title = None;
        }
    } else {
        for (key, name, arg) in admit(&features::SHAPE_TABLE, Operation::Set, props)? {
            if let Some(attr) = key.attr() {
                drawing::stage(&mut format, original, attr, name, &arg)?;
                continue;
            }
            match key {
                ShapeKey::Name => set_name(arg.text())?,
                ShapeKey::Alt => description = Some(arg.text()),
                ShapeKey::Rotation => effects.set(PictureKey::Rotation, name, &arg)?,
                ShapeKey::X | ShapeKey::Y | ShapeKey::Width | ShapeKey::Height => {
                    let axis = match key {
                        ShapeKey::X => 0,
                        ShapeKey::Y => 1,
                        ShapeKey::Width => 2,
                        _ => 3,
                    };
                    if drawing.cell.is_some() {
                        position.set(axis, name, &arg)?;
                    } else {
                        position.frame.set(axis, name, &arg)?;
                    }
                },
                _ => {
                    return Err(
                        error(Code::UnsupportedProperty, "the property is not settable")
                            .with_property_wire(name),
                    );
                },
            }
        }
    }
    if change.name == drawing.name {
        change.name = None;
    }
    change.description = description.filter(|d| *d != drawing.description);
    let destination = position.change(file, sheet, drawing, &mut change)?;
    effects.change(
        file,
        drawing,
        original,
        info,
        &mut format,
        &mut change,
        update.resource.as_ref(),
    )?;
    let name = sheet_name(file, sheet)?;
    let kind = drawing_kind(feature.kind);
    let index = feature.index as usize;
    publish(file, limits, |edit| {
        if update.resource.is_some() || update.title.is_some() {
            edit.set_sheet_picture(&name, index, &change, &update)
                .map_err(|err| {
                    placement::refusal(
                        err,
                        if update.resource.is_some() {
                            "src"
                        } else {
                            "title"
                        },
                    )
                })?;
        } else if change != DrawingChange::default() {
            edit.set_sheet_drawing(&name, kind, index, &change)
                .map_err(native)?;
        }
        if !format.is_empty() {
            edit.format_sheet_drawings(
                &name,
                &[sf::drawing::Assignment {
                    kind,
                    index,
                    format,
                }],
            )
            .map_err(native)?;
        }
        if let Some(cell) = destination {
            let key = if drawing.cell.is_some_and(|old| old.1 != cell.1) {
                "x"
            } else {
                "y"
            };
            edit.move_sheet_drawing(&name, kind, index, cell)
                .map_err(|err| placement::refusal(err, key))?;
        }
        Ok(())
    })
}
