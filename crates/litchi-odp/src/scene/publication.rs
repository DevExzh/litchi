//! Checked publication of scene splices.
use super::{Change, PictureSource, Result, Scene, change, change::Fragment, source_tags};

/// Apply `changes` to the `content.xml` of `source` as checked splices.
///
/// Returns `None` when the changes are exact no-ops.
pub(crate) fn apply_changes(
    source: &crate::core::OwnedPackage,
    changes: &[Change],
) -> Result<Option<Vec<u8>>> {
    apply_reporting(
        source,
        changes,
        &mut Vec::new(),
        &mut Vec::new(),
        &litchi_odf_common::XmlStreamLimits::owner_default_value(),
    )
}

pub(crate) fn apply_reporting(
    source: &crate::core::OwnedPackage,
    changes: &[Change],
    unchanged: &mut Vec<usize>,
    notices: &mut Vec<&'static str>,
    annotation_limits: &litchi_odf_common::XmlStreamLimits,
) -> Result<Option<Vec<u8>>> {
    use litchi_odf_common::core::{AuthoredXmlFragment, XmlSourcePart, XmlSplicePublication};

    let part = XmlSourcePart::load(source, "content.xml")?;
    let content = std::str::from_utf8(part.bytes()).map_err(|error| {
        litchi_core::Error::InvalidFormat(format!("ODP content.xml is not UTF-8: {error}"))
    })?;
    let scene = if changes.iter().any(|c| {
        matches!(
            c,
            Change::SetLinkPiece { .. } | Change::ReplaceInline { .. }
        )
    }) {
        Scene::parse_for_find(content)?
    } else {
        Scene::parse(content)?
    };
    let mut plan = change::plan_in(
        content,
        &scene,
        changes,
        Some(source),
        unchanged,
        notices,
        annotation_limits,
    )?;
    if plan.is_empty() {
        return Ok(None);
    }
    // The splices own their data. Retain just the new layout names while
    // assembling and compressing the replacement.
    let layouts = crate::model::page_layout::slide::additions(&scene, changes);
    drop(scene);
    let updated = plan.assemble(content, &mut Default::default())?;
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
    let mut layout = source_tags::Layout::default();
    let removing = changes
        .iter()
        .any(|c| matches!(c, Change::RemovePage { .. } | Change::RemoveObject { .. }));
    let mut removed = Vec::new();
    let (mut read, mut written) = (0, 0);
    for (range, fragment) in &mut plan.edits {
        written += range.start - read;
        read = range.end;
        let expected = content.as_bytes().get(range.clone()).ok_or_else(|| {
            litchi_core::Error::InvalidFormat("invalid ODP scene splice range".to_string())
        })?;
        let proof = part.checked_range(range.clone(), expected)?;
        let fragment = match fragment {
            Fragment::Text(text) => AuthoredXmlFragment::text(text.as_bytes().to_vec())?,
            Fragment::Markup(markup) => {
                // Inline edits can start with escaped text before the first
                // explicit whitespace control. Audit the two kinds in order.
                let first = markup.find('<').unwrap_or(0);
                if first == 0 {
                    layout.audit(markup, written, AuthoredXmlFragment::markup)?
                } else {
                    AuthoredXmlFragment::text(markup.as_bytes()[..first].to_vec())?.followed_by(
                        AuthoredXmlFragment::markup(markup.as_bytes()[first..].to_vec())?,
                    )
                }
            },
            Fragment::StartTag(tag) => {
                layout.audit(tag, written, AuthoredXmlFragment::start_tag)?
            },
            Fragment::EndTag(tag) => AuthoredXmlFragment::end_tag(tag.as_bytes().to_vec())?,
            Fragment::Group(group) => group.verified(&part)?,
            Fragment::Retagged(data) => {
                let (source, old_len, markup) = &**data;
                let new_len = markup.len() - (source.len() - old_len);
                layout.retag(written, *old_len, &markup[..new_len])?;
                let original = AuthoredXmlFragment::relocated(&part, source.clone())?;
                *fragment = Fragment::Relocated(source.clone());
                original
            },
            Fragment::Relocated(source) => AuthoredXmlFragment::relocated(&part, source.clone())?,
            Fragment::Delete => {
                let markup = &content[range.clone()];
                if removing
                    && markup.contains("href")
                    && ["image", "object", "plugin", "audio", "sound"]
                        .iter()
                        .any(|tag| markup.contains(tag))
                {
                    removed.push(range.clone());
                }
                AuthoredXmlFragment::deletion()
            },
        };
        written += fragment.bytes().len();
        publication.replace(proof, fragment)?;
    }
    let bytes = if layout.is_empty() {
        drop(plan);
        litchi_odf_common::package::replace_content_xml_spliced(source, &updated, publication)?
    } else {
        let mut joins = Default::default();
        let compact = plan.assemble(content, &mut joins)?;
        drop(plan);
        let stage =
            litchi_odf_common::package::replace_content_xml_spliced(source, &compact, publication)?;
        layout.finish(stage, &updated, &joins)?
    };
    let bytes = change::frame::embed(bytes, changes)?;
    let bytes = crate::model::page_layout::slide::define(bytes, layouts)?;
    if removed.is_empty() {
        return Ok(Some(bytes));
    }
    litchi_odf_common::package::edit::prune_drawings(bytes, content, &removed).map(Some)
}
