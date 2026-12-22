//! The tab-stop collection belongs to a paragraph style, not the paragraph text.
use super::{Ns, Result, Splice, Style, direct_children, end_tag, invalid, open_form};
use crate::body::parts::{TabStop, read_tabs};
use std::ops::Range;

impl<'a> Style<'a> {
    fn tab_range(self) -> Result<Option<Range<usize>>> {
        let Some(open) = &self.data().paragraph else {
            return Ok(None);
        };
        let (source, p) = self.source();
        let at = open.end as usize;
        let rest = &source[at..self.data().end as usize];
        if source[..at].ends_with("/>") || !rest.contains("tab-stops") {
            return Ok(None);
        }
        let start = self.data().open_end as usize;
        let (_, paragraph) = direct_children(&source[start..self.data().end as usize])?
            .into_iter()
            .find(|(name, _)| p.is(name.as_bytes(), Ns::Style, "paragraph-properties"))
            .ok_or_else(|| invalid("missing paragraph properties"))?;
        Ok(direct_children(&source[at..start + paragraph.end])?
            .into_iter()
            .find(|(name, _)| p.is(name.as_bytes(), Ns::Style, "tab-stops"))
            .map(|(_, range)| at + range.start..at + range.end))
    }

    /// Local tab stops. An empty declaration overrides inherited stops.
    #[must_use]
    pub fn tab_stops(self) -> Option<Vec<TabStop<'a>>> {
        let range = self.tab_range().ok()??;
        let (source, p) = self.source();
        Some(read_tabs(&source[range], p))
    }

    /// Tab stops from the closest style that declares them.
    #[must_use]
    pub fn inherited_tab_stops(self) -> Option<Vec<TabStop<'a>>> {
        self.tab_stops()
            .or_else(|| self.parents().find_map(Self::tab_stops))
    }
}

pub(super) fn replace(
    style: Style<'_>,
    tag: &mut String,
    stops: &str,
    edits: &mut Vec<Splice>,
) -> Result<()> {
    if tag.ends_with("/>") {
        *tag = format!("{}{stops}{}", open_form(tag), end_tag(tag));
    } else if let Some(range) = style.tab_range()? {
        edits.push(Splice {
            range,
            bytes: stops.to_owned(),
            start_tag: false,
        });
    } else {
        let at = style
            .data()
            .paragraph
            .as_ref()
            .ok_or_else(|| invalid("missing paragraph properties"))?
            .end as usize;
        edits.push(Splice {
            range: at..at,
            bytes: stops.to_owned(),
            start_tag: false,
        });
    }
    Ok(())
}
