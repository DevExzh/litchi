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
    read(src, limits.max_staged_bytes()).map(PictureSource::File)
}
