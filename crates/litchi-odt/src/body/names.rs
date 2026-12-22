//! Family and display-name lookups for named styles.
use super::{Body, Style, named};

#[derive(Clone, Copy, Debug)]
pub(super) enum Family {
    Text,
    Paragraph,
    Other,
}

impl Family {
    pub(super) fn from_name(name: Option<&str>) -> Self {
        match name {
            Some("text") => Self::Text,
            Some("paragraph") => Self::Paragraph,
            _ => Self::Other,
        }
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
                    entries.sort_unstable();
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
