//! Family and display-name lookups for named styles.
use super::{
    Body, Kind, Node, Style, StyleData, named,
    xml::{self, Ns, Prefixes},
};

#[derive(Clone, Copy, Debug)]
pub(super) enum Family {
    Text,
    Paragraph,
    Other,
}

// The ordinal breaks ties in document order for duplicate names.
#[inline(never)]
pub(super) fn sort_names(names: &mut [(Box<str>, u32)]) {
    names.sort_unstable();
}

pub(super) fn index(
    styles: &mut [StyleData],
    first: usize,
    source: &str,
    prefixes: &Prefixes,
) -> Vec<(Box<str>, u32)> {
    let mut names = Vec::with_capacity(styles.len() - first);
    for (index, style) in styles.iter_mut().enumerate().skip(first) {
        let tag = prefixes
            .tags
            .get(style.start as usize)
            .unwrap_or(&source[style.start as usize..style.open_end as usize]);
        let mut id = None;
        let mut family = None;
        for (name, value) in xml::attributes(tag) {
            match prefixes.resolve(name.as_bytes()) {
                Some((Ns::Style, b"name")) => id = Some(value),
                Some((Ns::Style, b"family")) => family = Some(value),
                _ => continue,
            }
            if id.is_some() && family.is_some() {
                break;
            }
        }
        style.family = match family.map(xml::unescape).as_deref() {
            Some("text") => Family::Text,
            Some("paragraph") => Family::Paragraph,
            _ => Family::Other,
        };
        if let Some(name) = id {
            names.push((
                xml::unescape(name).into_owned().into_boxed_str(),
                index as u32,
            ));
        }
    }
    sort_names(&mut names);
    names
}

impl<'a> Node<'a> {
    /// Resolve a previously read style name for text or paragraph formatting.
    /// Common styles with no formatting anywhere in the collection cannot
    /// contribute an inherited value.
    #[must_use]
    pub fn formatting_style(self, name: &str) -> Option<Style<'a>> {
        let tree = self.body.tree;
        if tree.automatic_names.is_empty() && !tree.has_common_formatting {
            return None;
        }
        let family = if matches!(self.kind(), Kind::Paragraph | Kind::Heading) {
            "paragraph"
        } else {
            "text"
        };
        self.body.style_in_family(name, family)
    }
}

impl Style<'_> {
    /// Position in the style collection of this part, starting at zero.
    #[must_use]
    pub fn ordinal(self) -> usize {
        self.index.saturating_sub(self.body.tree.automatic_count()) as usize
    }
}

impl<'a> Body<'a> {
    /// First common style and number of matches. Prefer an identifier over
    /// a display name unless checking display-name uniqueness.
    #[must_use]
    pub fn common_matches(
        self,
        key: &str,
        family: Option<&str>,
        display_only: bool,
    ) -> (Option<Style<'a>>, usize) {
        let mut result = None;
        let mut count = 0;
        for display in [false, true] {
            if display_only && !display {
                continue;
            }
            let names = if display {
                self.tree.display_names.get_or_init(|| {
                    let mut entries = Vec::new();
                    for style in self.common_styles() {
                        if let Some(name) = style.display_name() {
                            entries.push((name.into_owned().into_boxed_str(), style.index));
                        }
                    }
                    sort_names(&mut entries);
                    entries
                })
            } else {
                &self.tree.common_names
            };
            for (name, index) in named(names, key) {
                if name.as_ref() != key {
                    break;
                }
                let style = Style {
                    body: self,
                    index: *index,
                };
                if family.is_none_or(|f| style.family().as_deref() == Some(f)) {
                    count += 1;
                    result.get_or_insert(style);
                }
            }
            if result.is_some() {
                break;
            }
        }
        (result, count)
    }
}
