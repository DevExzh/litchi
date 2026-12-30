//! Resolve a picture source once per assignment, including query targets.
use super::{
    Code, Error, FileFormat, LimitKind, Plan, Result, SemanticLimits, bound, native_edit_error,
};
use base64::Engine as _;

pub(in crate::format::ppt) fn read(src: &str, maximum: usize) -> Result<Vec<u8>> {
    let check = |n| bound(LimitKind::StagedBytes, n, maximum);
    let Some(uri) = src.strip_prefix("data:") else {
        return crate::format::picture_bytes(src, maximum, check);
    };
    let invalid = || {
        Error::new(Code::InvalidValue, "expected a base64 picture data URI")
            .with_property_wire("src")
            .with_format(FileFormat::Ppt)
    };
    let (_, encoded) = uri
        .split_once(',')
        .filter(|(header, _)| header.ends_with(";base64"))
        .ok_or_else(invalid)?;
    let encoded = encoded.trim();
    let padding = encoded.len() - encoded.trim_end_matches('=').len();
    check((encoded.len() / 4 * 3).saturating_sub(padding.min(2)))?;
    base64::engine::general_purpose::STANDARD
        .decode(encoded)
        .map_err(|_| invalid())
}

pub(super) fn stage(
    edit: &mut litchi_ppt::package::edit::Edit,
    plans: &[Plan],
    limits: &SemanticLimits,
) -> Result<()> {
    let mut pictures = plans
        .iter()
        .filter_map(|p| match p {
            Plan::Picture(target, src) => Some((*target, src)),
            _ => None,
        })
        .peekable();
    if let Some((_, src)) = pictures.peek() {
        let data = read(src, limits.max_staged_bytes())?;
        let sources = pictures
            .map(|(target, _)| (target, data.as_slice(), None))
            .collect::<Vec<_>>();
        edit.set_picture_frames(&sources)
            .map_err(native_edit_error)?;
    }
    Ok(())
}

/// Unsupported frames are rejected before trying to open a local path.
pub(super) fn check_frame(node: &super::Node<'_>, props: &crate::Props<'_>) -> Result<()> {
    if node.native_shape_target().is_some()
        && node.shape().and_then(|s| s.as_picture()).is_some_and(|p| {
            (p.frame_kind() == litchi_ppt::shapes::PictureFrameKind::Picture
                || p.external_object_id().is_some())
                && p.blip_id().is_some()
        })
    {
        return Ok(());
    }
    let error = Error::new(
        Code::UnsupportedProperty,
        "PPT source replacement requires a top-level embedded picture or object with a stored preview",
    ).with_property_wire("src").with_format(FileFormat::Ppt);
    Err(super::text::authored_key(error, props))
}

/// A replay can point at a picture it already added instead of repeating its bytes.
pub(super) fn source(
    file: &super::Ppt,
    src: Option<&str>,
    limits: &SemanticLimits,
) -> Result<litchi_ppt::package::edit::PictureSource> {
    use litchi_ppt::package::edit::PictureSource;
    let src = src.ok_or_else(|| {
        Error::new(Code::MissingProperty, "a PPT picture requires src")
            .with_property_wire("src")
            .with_format(FileFormat::Ppt)
    })?;
    if src.starts_with("ppt:/") {
        let path = crate::path::raw::path(&src[4..])?;
        let node = crate::path::resolve::get(&super::Nav::new(file), &path)?;
        let id = node
            .shape()
            .and_then(|s| s.as_picture())
            .and_then(|p| p.blip_id())
            .ok_or_else(|| {
                super::invalid_geometry("select an embedded PPT picture").with_property_wire("src")
            })?;
        return Ok(PictureSource::Stored(id));
    }
    let maximum = limits.max_staged_bytes();
    let bytes = read(src, maximum)?;
    // A PICT frame begins with a size word and rectangle before the version
    // opcode. Standalone files can have a 512-byte application header.
    if [10, 522].into_iter().any(|at| {
        bytes
            .get(at..)
            .is_some_and(|b| matches!(b, [0x11, 1, ..] | [0, 0x11, 2, 0xff, ..]))
    }) && litchi_ppt::writer::blip::picture_payload(&bytes).is_err()
    {
        return render_pict(&bytes, maximum).map(PictureSource::File);
    }
    Ok(PictureSource::File(bytes))
}

/// PowerPoint for Windows opens native QuickDraw frames as empty boxes.
pub(crate) fn render_pict(data: &[u8], maximum: usize) -> Result<Vec<u8>> {
    #[cfg(feature = "images")]
    {
        use litchi_imgconv::{InputFormat, Options, OutputFormat, convert_metafile};
        let mut options = Options::default();
        options.limits.max_output_bytes = maximum.min(options.limits.max_output_bytes);
        if let Ok(image) = convert_metafile(data, InputFormat::Pict, OutputFormat::Png, options) {
            return Ok(image.bytes);
        }
    }
    #[cfg(not(feature = "images"))]
    let _ = (data, maximum);
    Err(Error::new(
        Code::UnsupportedProperty,
        "this PICT cannot be rendered for PowerPoint. Supply a PNG or enable the images feature",
    )
    .with_format(FileFormat::Ppt)
    .with_property_wire("src"))
}

/// Use the same inheritance, numeric units and input limits as get and add.
pub(crate) fn appearance(
    props: &mut crate::Props<'static>,
    native: &litchi_ppt::odraw::Shape<'_>,
    defaults: &litchi_ppt::slide_order::DrawingDefaults,
    anchor: litchi_ppt::Anchor,
) -> Option<()> {
    use crate::{Key, node::Value};
    use litchi_ppt::odraw::{Flags, prop::Id};
    let fields = native.props();
    let scalar = |id| fields.get_int(id).or_else(|| defaults.scalar(id));
    anchor.for_rotation(0, scalar(Id::Rotation)?).ok()?;
    let values = super::super::styles::read(fields, defaults);
    // An out-of-domain brightness or contrast is absent from the projection.
    for key in [
        "rotation",
        "brightness",
        "contrast",
        "cropLeft",
        "cropTop",
        "cropRight",
        "cropBottom",
    ] {
        let (_, value) = values.iter().find(|(k, _)| *k == key)?;
        if !matches!(value, Value::Int(0) | Value::Number(0.0)) {
            props.push(Key::wire(key), value.to_string());
        }
    }
    // The leaf reader does not report the visibility of a frame.
    if values
        .iter()
        .any(|(k, v)| *k == "hidden" && matches!(v, Value::Bool(true)))
    {
        props.push(Key::wire("hidden"), "true");
    }
    for (key, bit) in [("flipH", Flags::FLIP_H), ("flipV", Flags::FLIP_V)] {
        if native.flags().contains(bit) {
            props.push(Key::wire(key), "true");
        }
    }
    if let Some((_, shadow)) = values.iter().find(|(k, _)| *k == "shadow") {
        if !matches!(shadow, Value::Text(s) if s == "none") {
            props.push(Key::wire("shadow"), shadow.to_string());
        }
    } else if fields.get_bool(Id::Shadow) == Some(true) {
        return None;
    }
    super::admit_shape_props(props, super::Kind::Picture, &SemanticLimits::default()).ok()?;
    Some(())
}
