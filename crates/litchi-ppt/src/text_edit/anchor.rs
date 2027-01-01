//! Move shapes in one publication.

use super::{
    Error, PackageError, Refusal, Result, Target, inspect_anchor, native_shape_id, presentation,
    rewrite_anchor,
};
use crate::Anchor;

#[derive(Debug, Clone)]
pub(crate) struct AnchorRewrite {
    /// The new package, or `None` when no anchor changes.
    pub(crate) bytes: Option<Vec<u8>>,
    /// The anchor of each target before its replacement, in request order.
    pub(crate) before: Vec<Anchor>,
}

/// Replaces shape anchors in order and reads the published ones back.
pub(crate) fn replace_shape_anchors(
    bytes: &[u8],
    replacements: &[(Target, Anchor)],
) -> Result<AnchorRewrite> {
    let source = presentation(bytes)?;
    let slides = source.slides()?;
    let mut editor =
        crate::embedded::object::Editor::open_records(bytes.to_vec(), source.source_limits())?;
    let mut before = Vec::with_capacity(replacements.len());
    let mut published: Vec<(u32, u32, Anchor)> = Vec::new();
    for &(target, after) in replacements {
        let slide =
            slides
                .get(target.slide().get())
                .ok_or(Error::Refused(Refusal::SlideNotFound {
                    position: target.slide(),
                }))?;
        let shape = slide
            .shapes()?
            .get(target.shape().get())
            .ok_or(Error::Refused(Refusal::ShapeNotFound))?;
        let shape_id = native_shape_id(shape);
        // The editor returns the staged record of a slide with an earlier
        // replacement.
        let record = editor.persisted_record(slide.persist_id())?;
        let old = inspect_anchor(&record, shape_id)?;
        before.push(old);
        if old == after {
            continue;
        }
        if slide.is_attached_connector(shape_id)? {
            return Err(Error::Refused(Refusal::UnsupportedDependency));
        }
        let record = rewrite_anchor(&record, shape_id, &old.to_bytes(), &after.to_bytes())?;
        let record = if let Some(table) = shape.as_table()
            && (old.height() != after.height()
                || (table.embedded_grid.is_some() && old.width() != after.width()))
        {
            crate::slide_order::table::metro::resize(&record, table, after)
                .map_err(|_| Error::Refused(Refusal::UnsupportedDependency))?
        } else {
            record
        };
        let record =
            crate::slide_order::connector::follow(record, shape_id, source.source_limits());
        editor.replace_persisted_record(slide.persist_id(), record)?;
        let key = (slide.persist_id(), shape_id);
        match published.iter_mut().find(|p| (p.0, p.1) == key) {
            Some(earlier) => earlier.2 = after,
            None => published.push((key.0, key.1, after)),
        }
    }
    if published.is_empty() {
        return Ok(AnchorRewrite {
            bytes: None,
            before,
        });
    }
    let candidate = editor.finish()?;
    crate::font::validate_unrelated_streams(bytes, &candidate)?;
    let reopened = presentation(&candidate)?;
    let records =
        crate::embedded::object::Editor::open_records(candidate.clone(), reopened.source_limits())?;
    for (persist_id, shape_id, after) in published {
        if inspect_anchor(&records.persisted_record(persist_id)?, shape_id)? != after {
            return Err(PackageError::Corrupted(
                "published PPT shape anchor did not round-trip".into(),
            )
            .into());
        }
    }
    Ok(AnchorRewrite {
        bytes: Some(candidate),
        before,
    })
}
