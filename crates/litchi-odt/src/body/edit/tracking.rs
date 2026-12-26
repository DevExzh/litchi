//! Only the switch changes. Keep the tracking table and all markers intact.
use super::{Body, BodyEdits, Ns, Result, page, rewrite_tag, xml};
use litchi_core::Error;

impl BodyEdits {
    #[cold]
    #[inline(never)]
    pub(crate) fn set_track_revisions(
        &mut self,
        body: Body<'_>,
        tracking: crate::metadata::Tracking,
        enabled: bool,
    ) -> Result<()> {
        let refused =
            || Error::Unsupported("protected or ambiguous ODT tracking declaration".into());
        if tracking.enabled == Some(enabled) {
            return Ok(());
        }
        if tracking.locked {
            return Err(refused());
        }
        let p = body.prefixes();
        let prefix = p.prefix(Ns::Text);
        if let Some(at) = tracking.at {
            let tag =
                &body.content[at..xml::tag_end(body.content.as_bytes(), at).ok_or_else(refused)?];
            let new = if let Some(i) = tracking.attribute {
                let (key, _) = xml::attributes(tag).nth(i).ok_or_else(refused)?;
                let mut changed = super::normalize_tag(tag);
                let (_, range) = xml::attribute_span(&changed, key).ok_or_else(refused)?;
                changed.replace_range(range, if enabled { "true" } else { "false" });
                changed
            } else {
                if !p.is(xml::tag_name(tag).as_bytes(), Ns::Text, "tracked-changes") {
                    return Err(refused());
                }
                rewrite_tag(
                    tag,
                    p,
                    &[(Ns::Text, "track-changes", Some(enabled.to_string()))],
                )
            };
            page::replace(body.content, &mut self.document_splices, tag, new, None);
        } else {
            let mut mark =
                format!(r#"<{prefix}:tracked-changes {prefix}:track-changes="{enabled}"/>"#);
            if !p.is_bound(Ns::Text) {
                mark.insert_str(
                    mark.len() - 2,
                    &format!(r#" xmlns:{prefix}="{}""#, Ns::Text.uri()),
                );
            }
            let tag = body.root().start_tag();
            page::replace(
                body.content,
                &mut self.document_splices,
                tag,
                tag.to_owned(),
                Some(mark),
            );
        }
        Ok(())
    }
}
