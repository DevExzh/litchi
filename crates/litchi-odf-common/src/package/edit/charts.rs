//! Embedded chart subdocuments and their replacement images.
use super::{MAX_CONTENT_REPLACEMENT_BYTES, is_signature_owner_path, preserve};
use crate::{constants, core::OwnedPackage};
use litchi_core::Error;

/// Replace the content of an existing embedded chart, preserving every
/// other member including the manifest and the host's replacement image.
///
/// # Errors
///
/// Returns an error for an invalid chart, a non-chart member or a package
/// whose other members cannot be preserved exactly.
pub fn replace_chart_content(
    source: &OwnedPackage,
    path: &str,
    xml: &str,
    limits: crate::XmlStreamLimits,
) -> std::result::Result<Vec<u8>, crate::Error> {
    let package = source.package()?;
    let media = path
        .strip_suffix("content.xml")
        .filter(|root| root.ends_with('/'))
        .and_then(|root| package.manifest().get_media_type(root));
    if !matches!(
        media,
        Some(constants::ODF_CHART | constants::ODF_CHART_TEMPLATE)
    ) || xml.len() > MAX_CONTENT_REPLACEMENT_BYTES
    {
        return Err(Error::Unsupported(
            "expected an embedded chart content part within the size limit".into(),
        )
        .into());
    }
    crate::chart::read(xml, limits)?;
    if source.get_file(path)? == xml.as_bytes() {
        return Ok(source.as_bytes().to_vec());
    }
    preserve(source, path, xml.as_bytes().to_vec(), true, Vec::new()).ok_or_else(|| {
        let reason = if package
            .files()
            .is_ok_and(|files| files.iter().any(|p| is_signature_owner_path(p)))
        {
            "editing the chart would invalidate the package signature"
        } else {
            "cannot preserve the other members of this chart package"
        };
        Error::Unsupported(reason.into()).into()
    })
}
