//! Add image frames to the current slide without replacing other slide content.
use super::super::picture::size;
use super::{
    Kind, Node, Odp, SemanticLimits, WriteCommit, admit, check_snapshot, drawing_path, finish,
    leaf_error, stack,
};
use crate::format::odf_picture::{dimensions, payload};
use crate::{Code, Error, NewNode, Result};
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_odp::scene::{Change, PictureSource};

pub(super) fn add(
    file: &Odp,
    parent: &Node<'_>,
    page: usize,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    let values = admit(file, None, Kind::Picture, node.props(), limits)?;
    let src = values.src.ok_or_else(|| {
        Error::new(Code::MissingProperty, "a picture needs a src").with_property_wire("src")
    })?;
    let key = node
        .props()
        .iter()
        .find(|(k, _)| k.eq_ignore_ascii_case("src"))
        .map_or("src", |(key, _)| key.as_str());
    let existing = src
        .strip_prefix("odf:")
        .filter(|s| s.starts_with("Pictures/"));
    let (bytes, format, pixels) = if let Some(path) = existing {
        let invalid = || {
            Error::new(
                Code::InvalidValue,
                "expected an embedded PNG, JPEG or GIF under Pictures/",
            )
            .with_property_wire(key)
        };
        if litchi_odf_common::package::resolve_package_path(path)
            .ok()
            .as_deref()
            != Some(path)
        {
            return Err(invalid());
        }
        let bytes = file
            .picture_bytes(path, limits.max_staged_bytes())
            .map_err(|e| e.with_property_wire(key))?
            .ok_or_else(invalid)?;
        let format =
            litchi_odf_common::media::authoring::validate_payload(&bytes).map_err(|_| invalid())?;
        let pixels = dimensions(&bytes).map_err(|e| e.with_property_wire(key))?;
        (bytes, format, pixels)
    } else {
        payload(
            &src,
            limits.max_staged_bytes(),
            litchi_core::FileFormat::Odp,
        )
        .map_err(|e| e.with_property_wire(key))?
    };
    let extent = size::natural(&bytes, pixels);
    if let Some(key) = values.crop_key {
        if !file.scene()?.can_write_clip() {
            return Err(super::admission::style_refusal().with_property_wire(key));
        }
        size::validate(&values.graphic, extent).map_err(|e| e.with_property_wire(key))?;
    }
    let (order, mut edits, position) = stack::insertion(parent, page, node, None)?;
    let ordinal = stack::ordinal(
        parent.scene().pages()[page].objects(),
        Kind::Picture,
        &order,
        position,
    );
    let package = file.package()?;
    check_snapshot(package, limits)?;
    let mut edit = package.edit().map_err(leaf_error)?;
    let source = if let Some(path) = existing {
        PictureSource::Package(path.to_owned())
    } else if file.is_flat() {
        PictureSource::Inline(STANDARD.encode(bytes))
    } else {
        package
            .picture_source(bytes, format)
            .map_err(super::core_error)?
    };
    let geometry = size::geometry(values.geometry, extent);
    let mut graphic = values.graphic;
    let transform = values
        .placement
        .and_then(|request| request.of_new_picture(&geometry, &mut graphic));
    let change = Change::InsertPicture {
        page,
        name: values.name,
        transform,
        geometry: Box::new(geometry),
        alt: values.alt,
        source,
    };
    edit.splice_scene(&[change])
        .map_err(leaf_error)
        .map_err(|e| {
            if e.code() == Code::LimitExceeded {
                e.with_property_wire(key)
            } else {
                e
            }
        })?;
    let mut reorder = Vec::new();
    stack::reorder(page, order, &mut reorder);
    if !reorder.is_empty() {
        edit.splice_scene(&reorder).map_err(leaf_error)?;
    }
    if !graphic.is_empty() {
        edits.push(Change::SetGraphicProperties {
            object: litchi_odp::scene::ObjectRef::new(page, position),
            properties: graphic,
        });
    }
    if !edits.is_empty() {
        edit.splice_scene(&edits).map_err(leaf_error)?;
    }
    Ok((
        finish(file, edit, 1 + edits.len() + reorder.len(), limits, false)?,
        drawing_path(parent, Kind::Picture, ordinal),
    ))
}
