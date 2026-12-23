//! Add image frames to the current slide without replacing other slide content.
use super::super::registry::{Setter, property_entry};
use super::{
    Kind, Node, Odp, Placement, Position, SemanticLimits, WriteCommit, admit, check_snapshot,
    finish, leaf_error, object_kind, owned_path,
};
use crate::{Code, Error, NewNode, Result};
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_odf_common::{
    core::package::Package,
    media::authoring::{Format, allocate_picture_path, validate_payload},
};
use litchi_odp::scene::{Change, PictureSource};

fn invalid(message: &'static str) -> Error {
    Error::new(Code::InvalidValue, message)
}

fn payload(src: &str, maximum: usize) -> Result<(Vec<u8>, Format, [u32; 2])> {
    let (bytes, media) =
        crate::format::picture_source::read(src, maximum, litchi_core::FileFormat::Odp)?;
    let format =
        validate_payload(&bytes).map_err(|_| invalid("expected a PNG, JPEG or GIF picture"))?;
    if let Some(media) = media
        && !format.media_type().eq_ignore_ascii_case(media)
        && !(format == Format::Jpeg && media.eq_ignore_ascii_case("image/jpg"))
    {
        return Err(invalid(
            "the data URI media type does not match the picture",
        ));
    }
    let size = litchi_imgconv::frame::dimensions(&bytes)
        .ok_or_else(|| invalid("invalid or incomplete picture header"))?;
    // This path retains compressed images, including large cameras and
    // panoramas. Rendering limits belong to the bitmap decoder.
    if u64::from(size[0]) * u64::from(size[1]) > 256 * 1024 * 1024 {
        return Err(Error::new(
            Code::LimitExceeded,
            "the picture exceeds the ODP limit of 268435456 pixels",
        ));
    }
    if !litchi_imgconv::frame::complete(&bytes) {
        return Err(invalid("invalid or incomplete picture"));
    }
    Ok((bytes, format, size))
}

// Compare payloads only for matching manifest types and uncompressed sizes.
fn embed(package: &litchi_odp::Package, bytes: Vec<u8>, format: Format) -> Result<PictureSource> {
    let archive = Package::new(package.as_bytes()).map_err(super::core_error)?;
    let manifest = archive.manifest();
    for (path, entry) in &manifest.entries {
        if path.starts_with("Pictures/")
            && entry.media_type == format.media_type()
            && archive
                .member_materialized_size(path)
                .map_err(super::core_error)?
                == Some(bytes.len() as u64)
            && archive.get_file(path).map_err(super::core_error)? == bytes
        {
            return Ok(PictureSource::Package(path.clone()));
        }
    }
    let path = allocate_picture_path(format.extension(), |path| {
        archive.has_file(path) || manifest.entries.contains_key(path)
    })
    .map_err(super::core_error)?;
    Ok(PictureSource::Embedded {
        path,
        bytes: bytes.into(),
    })
}

pub(super) fn add(
    file: &Odp,
    parent: &Node<'_>,
    page: usize,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    if !matches!(node.placement(), None | Some(Placement::End)) {
        return Err(super::unsupported_target(
            "pictures are appended to the slide",
        ));
    }
    let values = admit(None, Kind::Picture, node.props(), limits)?;
    let src = values.src.ok_or_else(|| {
        Error::new(Code::MissingProperty, "a picture needs a src").with_property_wire("src")
    })?;
    if !values.graphic.is_empty()
        && !file.scene()?.can_write_clip()
        && let Some((key, _)) = node.props().iter().find(|(key, _)| {
            property_entry(Kind::Picture, key.as_str()).is_ok_and(|(_, entry)| {
                matches!(
                    entry.access,
                    crate::registry::Access::SetAndAdd(Setter::Crop(_))
                )
            })
        })
    {
        return Err(super::admission::style_refusal().with_property_wire(key.as_str()));
    }
    let (bytes, format, _size) = payload(&src, limits.max_staged_bytes()).map_err(|error| {
        let key = node
            .props()
            .iter()
            .find(|(k, _)| k.eq_ignore_ascii_case("src"))
            .map_or("src", |(key, _)| key.as_str());
        error.with_property_wire(key)
    })?;
    let package = file.package()?;
    check_snapshot(package, limits)?;
    let mut edit = package.edit().map_err(leaf_error)?;
    let source = if file.is_flat() {
        PictureSource::Inline(STANDARD.encode(bytes))
    } else {
        embed(package, bytes, format)?
    };
    // Default to a two-inch square at the slide origin.
    let [x, y, width, height] = values.geometry;
    let geometry = [
        x.unwrap_or_else(|| "0cm".into()),
        y.unwrap_or_else(|| "0cm".into()),
        width.unwrap_or_else(|| "5.08cm".into()),
        height.unwrap_or_else(|| "5.08cm".into()),
    ];
    let change = Change::InsertPicture {
        page,
        name: values.name,
        geometry: Box::new(geometry),
        alt: values.alt,
        source,
    };
    edit.splice_scene(&[change]).map_err(leaf_error)?;
    let objects = file
        .scene()?
        .page(page)
        .ok_or_else(|| super::unsupported_target("missing ODP slide"))?
        .objects();
    if !values.graphic.is_empty() {
        edit.splice_scene(&[Change::SetGraphicProperties {
            object: litchi_odp::scene::ObjectRef::new(page, objects.len()),
            properties: values.graphic,
        }])
        .map_err(leaf_error)?;
    }
    let ordinal = objects
        .iter()
        .filter(|object| object_kind(object) == Kind::Picture)
        .count();
    let mut steps = parent.steps().to_vec();
    steps.push(crate::node::PathStep::at("picture", Position::new(ordinal)));
    Ok((finish(file, edit, 1, limits, false)?, owned_path(&steps)))
}
