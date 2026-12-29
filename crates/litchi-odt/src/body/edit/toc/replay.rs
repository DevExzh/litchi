//! What replay can reconstruct from the plain heading and outline settings.
use super::{Body, ContentsUpdate, Ns, children, split, templates, xml};
use crate::body::{Node, parts::TableOfContents};

impl Node<'_> {
    /// Heading content not represented by the plain text, level and link targets.
    #[doc(hidden)]
    pub fn heading_omissions(self) -> Vec<&'static str> {
        let mut lost = Vec::new();
        let mut add = |what| {
            if !lost.contains(&what) {
                lost.push(what)
            }
        };
        let p = self.body().prefixes();
        if self.has_list_wrapper() {
            add("numbering");
        }
        for (key, _) in xml::attributes(self.start_tag()) {
            if !p.is(key.as_bytes(), Ns::Text, "outline-level") {
                if key.ends_with(":restart-numbering") || key.ends_with(":start-value") {
                    add("numbering");
                } else {
                    add("paragraph formatting");
                }
            }
        }
        let inner = &self.body().content()[self.content_range()];
        if !inner.contains('<') {
            return lost;
        }
        let Ok(nodes) = children(self.body(), inner) else {
            add("inline content");
            return lost;
        };
        for (name, child) in nodes {
            match name {
                "s" | "tab" | "line-break" => {},
                "bookmark"
                    if xml::attribute(child, p, Ns::Text, "name").is_some_and(|s| {
                        s.len() <= crate::body::MAX_TEXT_BYTES
                            && (s.starts_with("_Toc") || s.starts_with("__RefHeading__"))
                    }) => {},
                "bookmark" | "bookmark-start" | "bookmark-end" => add("bookmarks"),
                "note" => add("notes"),
                "a" => add("links"),
                "span" => add("run formatting"),
                "" if p.is(xml::tag_name(child).as_bytes(), Ns::Office, "annotation") => {
                    add("comments")
                },
                "" if p.is(xml::tag_name(child).as_bytes(), Ns::Draw, "frame") => {
                    add("pictures or frames")
                },
                _ => add("fields or other inline content"),
            }
        }
        lost
    }
}

impl Body<'_> {
    /// Whether the replayed index has the same name, attributes and source.
    #[doc(hidden)]
    pub fn keeps_index_source(self, toc: TableOfContents<'_>, ordinal: usize) -> bool {
        let Some(xml) = self.content().get(toc.range()) else {
            return false;
        };
        let (open, inner) = split(xml);
        if toc.name().is_none_or(|name| {
            name.strip_prefix("Table of Contents") != Some(ordinal.to_string().as_str())
        }) || xml::attributes(open).count() != 1
        {
            return false;
        }
        let mut expected = String::new();
        templates::new_source(
            self,
            &ContentsUpdate {
                levels: toc.outline_level().and_then(|n| n.try_into().ok()),
                title: toc.title().map(|v| v.into_owned()),
                hyperlinks: Some(toc.links()),
                page_numbers: Some(toc.page_numbers()),
                leader: toc.leader().map(|v| v.chars().next()),
            },
            &mut expected,
        );
        inner.starts_with(&expected)
    }
}
