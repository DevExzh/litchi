//! Outline indexes. Only the requested source tokens and the generated
//! results change. The surrounding document keeps its original byte ranges.
mod entries;
mod replay;
mod templates;

use super::{
    Attribute, Body, BodyEdits, Claim, Fragment, Kind, NodeId, Ns, Placement, Result,
    apply_attribute, direct_children, end_tag, invalid, open_form, xml,
};
use std::ops::Range;

/// Changes to a table of contents. Absent values retain their source setting.
#[derive(Debug, Default)]
#[non_exhaustive]
pub struct ContentsUpdate {
    /// The deepest outline level to include.
    pub levels: Option<u8>,
    /// Title text. An empty string clears the title.
    pub title: Option<String>,
    /// Include hyperlinks to the headings.
    pub hyperlinks: Option<bool>,
    /// Include page number fields.
    pub page_numbers: Option<bool>,
    /// The character filling the gap before the page number, or no leader.
    pub leader: Option<Option<char>>,
}

impl ContentsUpdate {
    fn check(&self) -> Result<()> {
        if let Some(title) = &self.title {
            xml::check_text(title, "index title")?;
        }
        if self.levels.is_some_and(|n| !(1..=10).contains(&n)) {
            return Err(invalid("ODT outline levels run from 1 to 10"));
        }
        if let Some(Some(c)) = self.leader {
            xml::check_characters(&c.to_string(), "index leader")?;
        }
        Ok(())
    }
}

// Split an indexed element at its original tags, including the empty form.
pub(super) fn split(element: &str) -> (&str, &str) {
    let end = xml::tag_end(element.as_bytes(), 0).unwrap_or(element.len());
    let close = element.rfind("</").unwrap_or(end).max(end);
    (&element[..end], &element[end..close])
}

fn children<'a>(
    body: Body<'_>,
    inner: &'a str,
) -> Result<impl Iterator<Item = (&'a str, &'a str)>> {
    let prefixes = body.prefixes();
    Ok(direct_children(inner)?.into_iter().map(move |(_, range)| {
        let child = &inner[range];
        let tag = xml::tag_name(child);
        let local = match prefixes.resolve(tag.as_bytes()) {
            Some((Ns::Text, _)) => tag.rsplit(':').next().unwrap_or_default(),
            _ => "",
        };
        (local, child)
    }))
}

fn wrap(tag: &str, value: &str) -> String {
    open_form(tag) + value + &end_tag(tag)
}

// Both slices are from the same source. Keep an identical fragment in a
// comment or extension untouched.
fn replace(element: &mut String, source: &str, old: &str, new: &str) {
    let pos = old.as_ptr() as usize - source.as_ptr() as usize;
    element.replace_range(pos..pos + old.len(), new);
}

impl Body<'_> {
    /// The index ranges, including cached paragraphs, in document order.
    #[doc(hidden)]
    pub fn contents_ranges(self) -> impl ExactSizeIterator<Item = Range<usize>> {
        self.tree().contents.iter().map(move |&i| {
            let r = &self.tree().indexes[i as usize];
            r.start as usize..r.end as usize
        })
    }

    pub(super) fn index_at(self, at: usize) -> Option<usize> {
        let ranges = &self.tree().indexes;
        let i = ranges.partition_point(|r| (r.start as usize) < at);
        ranges[..i]
            .last()
            .filter(|r| at < r.end as usize)
            .map(|r| r.start as usize)
    }

    // Paragraphs in a generated result are visible through the normal body
    // paths. They are not insertion points for permanent body content.
    pub(super) fn check_index_boundary(self, at: usize) -> Result<()> {
        if let Some(start) = self.index_at(at) {
            let name = xml::tag_name(&self.content()[start..]);
            return Err(invalid(format!(
                "cannot insert inside {name}. Choose a position outside the index"
            )));
        }
        Ok(())
    }

    fn check_contents(self) -> Result<()> {
        if self.has_rebound_prefixes() {
            return Err(invalid(
                "this ODT document gives namespace prefixes a second meaning",
            ));
        }
        super::require_bound(self.prefixes(), Ns::Text)
    }
}

impl BodyEdits {
    fn publish_contents(
        &mut self,
        body: Body<'_>,
        range: Range<usize>,
        bytes: String,
    ) -> Result<()> {
        if !range.is_empty() {
            let id = NodeId(u32::MAX - self.fields.len() as u32);
            self.claim(body, id, range.clone(), Claim::Whole)?;
        }
        self.fields.push((range, bytes));
        Ok(())
    }

    pub(crate) fn add_contents(
        &mut self,
        body: Body<'_>,
        place: Placement,
        update: &ContentsUpdate,
        cache: Option<usize>,
    ) -> Result<usize> {
        body.check_contents()?;
        update.check()?;
        let root = body.root();
        let at = match place {
            Placement::Before(id) => super::child_of(body, root, id)?.block_range().start,
            Placement::After(id) => super::child_of(body, root, id)?.block_range().end,
            Placement::Start => super::first_offset(root).unwrap_or(root.content_range().start),
            Placement::End => root.content_range().end,
        };
        body.check_index_boundary(at)?;
        let tree = body.tree();
        let ordinal = tree
            .contents
            .partition_point(|&i| (tree.indexes[i as usize].start as usize) < at);
        let p = body.prefixes();
        let t = p.prefix(Ns::Text);
        let mut names = std::collections::HashSet::new();
        for r in body.contents_ranges() {
            if let Some(n) = xml::attribute(split(&body.content()[r]).0, p, Ns::Text, "name") {
                names.insert(n);
            }
        }
        let mut n = 1;
        while names.contains(format!("Table of Contents{n}").as_str()) {
            n += 1;
        }
        let name = format!("Table of Contents{n}");
        let mut out = format!("<{t}:table-of-content {t}:name=\"{name}\">");
        templates::new_source(body, update, &mut out);
        out.push_str(&format!("<{t}:index-body>"));
        let mut end = at;
        if let Some(cache) = cache {
            let mut blocks = root.children().skip_while(|n| n.block_range().start < at);
            for i in 0..cache {
                let next = blocks
                    .next()
                    .filter(|n| n.kind() == Kind::Paragraph)
                    .ok_or_else(|| invalid("the cached index needs consecutive body paragraphs"))?;
                let range = next.block_range();
                if !body.content()[end..range.start].trim().is_empty() {
                    return Err(invalid("the cached index crosses a body boundary"));
                }
                if i == 0
                    && let Some(value) = update.title.as_deref().filter(|s| !s.is_empty())
                    && next.text()? == value
                {
                    out.push_str(&format!(
                        "<{t}:index-title {t}:name=\"{name}_Head\">{}</{t}:index-title>",
                        &body.content()[end..range.end]
                    ));
                } else {
                    out.push_str(&body.content()[end..range.end]);
                }
                end = range.end;
            }
        } else {
            out.push_str(&entries::title(
                body,
                &name,
                update.title.as_deref().unwrap_or_default(),
            ));
            self.entries(body, update, &mut out)?;
        }
        out.push_str(&format!("</{t}:index-body></{t}:table-of-content>"));
        if end == at {
            if root.is_empty_element() {
                self.place(body, root, place, Fragment::Markup(out))?;
            } else {
                self.inserts
                    .entry(at)
                    .or_default()
                    .push(Fragment::Markup(out));
            }
        } else {
            self.publish_contents(body, at..end, out)?;
        }
        Ok(ordinal)
    }

    pub(crate) fn edit_contents(
        &mut self,
        body: Body<'_>,
        index: usize,
        update: Option<&ContentsUpdate>,
        refresh: bool,
    ) -> Result<bool> {
        self.missing_index_pages = 0;
        body.check_contents()?;
        let range = body
            .contents_ranges()
            .nth(index)
            .ok_or_else(|| invalid("missing ODT table of contents"))?;
        let Some(update) = update else {
            self.publish_contents(body, range, String::new())?;
            return Ok(true);
        };
        update.check()?;
        let old = &body.content()[range.clone()];
        let (tag, inner) = split(old);
        let mut source = None;
        let mut cache = None;
        for (local, child) in children(body, inner)? {
            match local {
                "table-of-content-source" => source = Some(child),
                "index-body" => cache = Some(child),
                _ => {},
            }
        }
        let Some(source) = source else {
            return Err(entries::unsupported());
        };
        let new_source = templates::edit(body, source, update)?;
        let mut out = old.to_owned();
        let changed = source != new_source;
        if let Some(cache) = cache {
            if cache.as_ptr() < source.as_ptr() {
                return Err(entries::unsupported());
            }
            let name = xml::attribute(tag, body.prefixes(), Ns::Text, "name").unwrap_or_default();
            let recalculate = changed
                && (update.levels.is_some()
                    || update.page_numbers.is_some()
                    || update.hyperlinks.is_some());
            if recalculate || refresh || update.title.is_some() {
                let value = self.cache(
                    body,
                    cache,
                    changed.then_some(&*name),
                    update,
                    &new_source,
                    refresh || recalculate,
                )?;
                replace(&mut out, old, cache, &value);
            }
        } else if refresh {
            return Err(entries::unsupported());
        }
        if changed {
            replace(&mut out, old, source, &new_source);
        }
        if out == old {
            return Ok(false);
        }
        self.publish_contents(body, range, out)?;
        Ok(true)
    }
}
