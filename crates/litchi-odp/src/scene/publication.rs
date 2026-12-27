//! Checked publication of scene splices.
use super::{Change, PictureSource, Result, Scene, change, change::Fragment};

/// Apply `changes` to the `content.xml` of `source` as checked splices.
///
/// Returns `None` when the changes are exact no-ops.
pub(crate) fn apply_changes(
    source: &crate::core::OwnedPackage,
    changes: &[Change],
) -> Result<Option<Vec<u8>>> {
    use litchi_odf_common::core::{AuthoredXmlFragment, XmlSourcePart, XmlSplicePublication};

    let part = XmlSourcePart::load(source, "content.xml")?;
    let content = std::str::from_utf8(part.bytes()).map_err(|error| {
        litchi_core::Error::InvalidFormat(format!("ODP content.xml is not UTF-8: {error}"))
    })?;
    let scene = Scene::parse(content)?;
    let plan = change::plan(content, &scene, changes)?;
    if plan.is_empty() {
        return Ok(None);
    }
    let updated = plan.assemble(content);
    let limit = litchi_odf_common::package::MAX_CONTENT_REPLACEMENT_BYTES;
    if updated.len() > limit
        && changes.iter().any(|c| {
            matches!(
                c,
                Change::InsertPicture {
                    source: PictureSource::Inline(_),
                    ..
                }
            )
        })
    {
        change::frame::check_inline_size(updated.len(), limit)?;
    }
    let mut publication = XmlSplicePublication::new(part.clone());
    for (range, fragment) in &plan.edits {
        let expected = content.as_bytes().get(range.clone()).ok_or_else(|| {
            litchi_core::Error::InvalidFormat("invalid ODP scene splice range".to_string())
        })?;
        let proof = part.checked_range(range.clone(), expected)?;
        let fragment = match fragment {
            Fragment::Text(text) => AuthoredXmlFragment::text(text.as_bytes().to_vec())?,
            Fragment::Markup(markup) => AuthoredXmlFragment::markup(markup.as_bytes().to_vec())?,
            Fragment::StartTag(tag) => AuthoredXmlFragment::start_tag(tag.as_bytes().to_vec())?,
            Fragment::EndTag(tag) => AuthoredXmlFragment::end_tag(tag.as_bytes().to_vec())?,
            Fragment::Group(group) => group.verified(&part)?,
            Fragment::Relocated(source) => AuthoredXmlFragment::relocated(&part, source.clone())?,
            Fragment::Delete => AuthoredXmlFragment::deletion(),
        };
        publication.replace(proof, fragment)?;
    }
    let bytes =
        litchi_odf_common::package::replace_content_xml_spliced(source, &updated, publication)?;
    change::frame::embed(bytes, changes).map(Some)
}
