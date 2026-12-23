//! Worksheet picture insertion and formatting assignments.

use litchi_xlsx::drawing::edit::PictureSpec;

use super::{
    Arg, Code, Commit, Geometry, Kind, Operation, Parent, Path, PictureFormat, PictureKey, Props,
    Result, SemanticLimits, Xlsx, classify, error, feature_path, features, flip_value, invalid,
    link_target, measure, part_edit_options, read_source,
};

// Existing click targets are inert, including workbook jumps and schemes
// that cannot be authored. Keep duplicates for the normal admission error.
pub(super) fn without_unchanged_link<'a>(props: &'a Props<'_>, current: &str) -> Option<Props<'a>> {
    let mut links = props
        .iter()
        .filter(|(key, _)| key.as_str().eq_ignore_ascii_case("hyperlink"));
    if links.next()?.1.as_text()? != current || links.next().is_some() {
        return None;
    }
    let mut remaining = Props::with_capacity(props.len() - 1);
    for (key, value) in props.iter() {
        if !key.as_str().eq_ignore_ascii_case("hyperlink") {
            remaining.push(key.reborrow(), value.reborrow());
        }
    }
    Some(remaining)
}

pub(super) fn admit(
    operation: Operation,
    props: &Props<'_>,
) -> Result<Vec<(PictureKey, &'static str, Arg)>> {
    let unique = super::drawing::coalesce(props, true)?;
    let values = super::admit(
        &features::PICTURE_TABLE,
        operation,
        unique.as_ref().unwrap_or(props),
    )?;
    if values.iter().any(|(k, ..)| *k == PictureKey::Crop)
        && values.iter().any(|(k, ..)| k.side().is_some())
    {
        return Err(invalid("crop", "use crop or individual edges separately"));
    }
    Ok(values)
}

pub(super) fn picture_property(
    format: &mut PictureFormat,
    key: PictureKey,
    name: &'static str,
    arg: &Arg,
) -> Result<()> {
    use litchi_drawingml::lexical::{percentage, percentage_in};

    let raw = arg.text().unwrap_or_default();
    let value = raw.trim();
    let bad = || invalid(name, "invalid picture formatting value");
    let edge = |s: &str| {
        let s = s.trim();
        if s.ends_with('%') {
            percentage(s)
        } else {
            percentage(&format!("{s}%"))
        }
        .map_err(|_| bad())
    };
    match key {
        PictureKey::Shadow | PictureKey::Glow | PictureKey::Reflection | PictureKey::SoftEdge => {
            super::super::effects::set(format, name, arg.text().as_deref())?;
        },
        PictureKey::Decorative => format.decorative = Some(arg.flag()),
        PictureKey::Hyperlink => {
            format.hyperlink = Some(if value.is_empty() || value.eq_ignore_ascii_case("none") {
                None
            } else {
                if link_target(name, value)?.0.is_some() {
                    return Err(error(
                        Code::UnsupportedProperty,
                        "a drawing hyperlink needs an external target",
                    )
                    .with_property_wire(name));
                }
                if raw
                    .chars()
                    .any(|c| c.is_control() || matches!(c, '\u{fffe}' | '\u{ffff}'))
                {
                    return Err(invalid(
                        name,
                        "a drawing hyperlink cannot contain control characters",
                    ));
                }
                Some(raw)
            });
        },
        PictureKey::Opacity => {
            format.opacity = Some(if value.ends_with('%') {
                percentage_in(value, 0, 100_000).map_err(|_| bad())?
            } else {
                let fraction = arg.number(name)?;
                if !(0.0..=1.0).contains(&fraction) {
                    return Err(bad());
                }
                (fraction * 100_000.0).round() as i32
            });
        },
        PictureKey::Crop if value.contains('=') => {
            for assignment in value.split(',') {
                let (label, amount) = assignment.split_once('=').ok_or_else(bad)?;
                let index = ["l", "t", "r", "b"]
                    .iter()
                    .position(|key| label.trim().eq_ignore_ascii_case(key))
                    .ok_or_else(bad)?;
                if format.crop[index].replace(edge(amount)?).is_some() {
                    return Err(invalid(name, "a crop edge was assigned more than once"));
                }
            }
        },
        PictureKey::Crop => {
            let mut parts = value.split(',');
            let left = edge(parts.next().ok_or_else(bad)?)?;
            format.crop = match (parts.next(), parts.next(), parts.next(), parts.next()) {
                (None, None, None, None) => [left; 4],
                (Some(h), None, None, None) => {
                    let h = edge(h)?;
                    [h, left, h, left]
                },
                (Some(t), Some(r), Some(b), None) => [left, edge(t)?, edge(r)?, edge(b)?],
                _ => return Err(bad()),
            }
            .map(Some);
        },
        _ => {
            let Some(i) = key.side() else {
                return Err(bad());
            };
            format.crop[i] = Some(edge(value)?);
        },
    }
    Ok(())
}

impl Xlsx {
    pub(super) fn picture_spec(
        &self,
        parent: &Parent,
        props: &Props<'_>,
        limits: &SemanticLimits,
        count: Option<usize>,
    ) -> Result<(PictureSpec, PictureFormat)> {
        let mut src = None;
        let mut name = None;
        let mut description = None;
        let mut title = None;
        let mut rotation = None;
        let (mut flip_h, mut flip_v) = (false, false);
        let mut geometry = Geometry::default();
        let mut format = PictureFormat::default();
        for (key, name_key, arg) in admit(Operation::Add, props)? {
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
                    if matches!(
                        value.to_ascii_lowercase().as_str(),
                        "onecell" | "twocell" | "absolute"
                    ) {
                        geometry.mode = Some(value);
                    } else {
                        geometry.anchor = Some(value);
                    }
                },
                PictureKey::AnchorMode => geometry.mode = arg.text(),
                _ => picture_property(&mut format, key, name_key, &arg)?,
            }
        }
        let src = src.ok_or_else(|| {
            error(Code::MissingProperty, "a picture needs a src").with_property_wire("src")
        })?;
        let image = read_source(&src, limits.max_staged_bytes())?;
        let (content_type, extension) = classify(&image).ok_or_else(|| {
            error(
                Code::UnsupportedCapability,
                "the picture is not a PNG, JPEG, GIF, BMP or TIFF image",
            )
            .with_property_wire("src")
        })?;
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
                match count {
                    Some(count) => count,
                    None => self.drawing_count(parent.sheet, Kind::Picture)?,
                } + 1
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
        Ok((spec, format))
    }

    pub(super) fn add_picture(
        &self,
        parent: &Parent,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let (spec, format) = self.picture_spec(parent, props, limits, None)?;
        let source = self.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
        let mut edit = source
            .edit_drawings_with_options(part_edit_options(&source, limits.max_snapshot_bytes()))?;
        let index = edit
            .add_formatted_picture(parent.sheet, &spec, &format)
            .map_err(|e| super::drawing::format_error(e, &format))?;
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
        Ok((commit, feature_path(parent.sheet, "picture", Some(index))))
    }
}
