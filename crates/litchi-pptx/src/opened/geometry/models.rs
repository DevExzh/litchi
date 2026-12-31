//! PowerPoint scales the fallback picture with its group, but measures
//! the model's frame extent and camera viewport in slide units.
use super::{Replacement, raw_attribute_value_span};
use crate::{
    Error, Result,
    model3d::resized,
    shape::zoom::frame::{self, Tag},
};
use std::ops::Range;

pub(super) struct Scale {
    pub span: Range<usize>,
    pub before: [i64; 2],
    pub after: [i64; 2],
}

pub(super) fn resize(xml: &[u8], groups: &mut [Scale], edits: &mut Vec<Replacement>) -> Result<()> {
    if groups.is_empty() {
        return Ok(());
    }
    litchi_core::private::sort_by_key(groups, |g| g.span.start);
    frame::scan_frames(xml, true, &mut |site| {
        let Some(model) = site.model else {
            return Ok(());
        };
        let at = groups.partition_point(|g| g.span.start <= site.block.start);
        let Some(group) = groups[..at].last().filter(|g| site.block.end <= g.span.end) else {
            return Ok(());
        };
        let refuse = || {
            Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedProperty,
                if group.before[0] != group.after[0] {
                    "width"
                } else {
                    "height"
                },
                "A grouped 3D model has an incomplete or out-of-range camera viewport. Resize it in PowerPoint.",
            )
        };
        if site.ambiguous {
            return Err(refuse());
        }
        let [_, _, w, h] = site.frame.bounds;
        let width = resized(w, group.before[0], group.after[0]).ok_or_else(refuse)?;
        let height = resized(h, group.before[1], group.after[1]).ok_or_else(refuse)?;
        let viewport = crate::model3d::resize_viewport(model.viewport, [w, h], [width, height])?;
        let mut set = |tag, key: &[u8], value: i64| -> Result<()> {
            let (_, span) = site
                .tags
                .iter()
                .find(|(t, _)| *t == tag)
                .ok_or_else(refuse)?;
            let raw = raw_attribute_value_span(&xml[span.clone()], key)?;
            edits.push(Replacement {
                span: span.start + raw.start..span.start + raw.end,
                value: value.to_string().into_bytes(),
            });
            Ok(())
        };
        for tag in [Tag::Extent, Tag::InnerExtent] {
            if w != width {
                set(tag, b"cx", width)?;
            }
            if h != height {
                set(tag, b"cy", height)?;
            }
        }
        if let Some(viewport) = viewport {
            set(Tag::Viewport, b"viewportSz", viewport)?;
        }
        Ok(())
    })
}
