//! Style names of an `OpenDocument` package.
//!
//! A `style:name` is an XML `NCName` (ODF 1.3 part 3, 19.502 and 18.3.29
//! `styleName`), while a style's display name may hold any text. A named
//! style keeps its display name in `style:display-name` and is referenced
//! through an encoded name; automatic styles get generated names such as
//! `P1`, `T2` or `ce3`. One [`Names`] allocator per package keeps every
//! name unique.

use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;
use std::hash::Hash;

/// Whether `character` may start an XML `NCName`.
fn is_name_start(character: char) -> bool {
    matches!(character,
        'A'..='Z' | '_' | 'a'..='z'
        | '\u{C0}'..='\u{D6}' | '\u{D8}'..='\u{F6}' | '\u{F8}'..='\u{2FF}'
        | '\u{370}'..='\u{37D}' | '\u{37F}'..='\u{1FFF}' | '\u{200C}'..='\u{200D}'
        | '\u{2070}'..='\u{218F}' | '\u{2C00}'..='\u{2FEF}' | '\u{3001}'..='\u{D7FF}'
        | '\u{F900}'..='\u{FDCF}' | '\u{FDF0}'..='\u{FFFD}' | '\u{10000}'..='\u{EFFFF}')
}

/// Whether `character` may continue an XML `NCName`.
fn is_name_char(character: char) -> bool {
    is_name_start(character)
        || matches!(character,
            '-' | '.' | '0'..='9' | '\u{B7}' | '\u{300}'..='\u{36F}' | '\u{203F}'..='\u{2040}')
}

/// Encodes a display name as a `style:name`: every character an `NCName`
/// cannot hold at its position, and every `_`, becomes `_<hex>_`, the
/// scheme LibreOffice uses (a space becomes `_20_`). Distinct display names
/// get distinct encodings; an empty display name becomes `_`.
pub(crate) fn encode(display: &str) -> String {
    if display.is_empty() {
        return "_".to_owned();
    }
    let mut encoded = String::with_capacity(display.len());
    for (index, character) in display.chars().enumerate() {
        let valid = if index == 0 {
            is_name_start(character)
        } else {
            is_name_char(character)
        };
        if valid && character != '_' {
            encoded.push(character);
        } else {
            let _ = write!(encoded, "_{:x}_", u32::from(character));
        }
    }
    encoded
}

/// The style names of one package.
///
/// Named styles reserve the encoding of their display name, suffixed with
/// a number when another style already holds it; automatic styles are
/// numbered per prefix, skipping names already taken. A name is unique
/// across the package whatever its style family.
#[derive(Debug, Default)]
pub(crate) struct Names {
    taken: HashSet<String>,
    next: HashMap<&'static str, u32>,
}

impl Names {
    /// An allocator with no name taken.
    pub(crate) fn new() -> Self {
        Self::default()
    }

    /// Reserves a name for the named style `display`.
    pub(crate) fn named(&mut self, display: &str) -> String {
        let base = encode(display);
        if self.taken.insert(base.clone()) {
            return base;
        }
        (2_u32..)
            .map(|suffix| format!("{base}_{suffix}"))
            .find(|candidate| self.taken.insert(candidate.clone()))
            .unwrap_or(base)
    }

    /// Reserves the next automatic name with `prefix`, such as `P1`.
    pub(crate) fn automatic(&mut self, prefix: &'static str) -> String {
        let next = self.next.entry(prefix).or_insert(1);
        loop {
            let candidate = format!("{prefix}{next}");
            *next = next.saturating_add(1);
            if self.taken.insert(candidate.clone()) {
                return candidate;
            }
        }
    }
}

/// Automatic styles deduplicated by their properties: equal properties
/// share one style name.
#[derive(Debug)]
pub(crate) struct AutoStyles<K> {
    prefix: &'static str,
    names: HashMap<K, String>,
    order: Vec<K>,
}

impl<K: Clone + Eq + Hash> AutoStyles<K> {
    /// Automatic styles named `<prefix><n>`.
    pub(crate) fn new(prefix: &'static str) -> Self {
        Self {
            prefix,
            names: HashMap::new(),
            order: Vec::new(),
        }
    }

    /// The name of the style with `properties`, allocating it from `names`
    /// on first use.
    pub(crate) fn name(&mut self, properties: &K, names: &mut Names) -> &str {
        if !self.names.contains_key(properties) {
            let name = names.automatic(self.prefix);
            self.names.insert(properties.clone(), name);
            self.order.push(properties.clone());
        }
        self.names.get(properties).map_or("", String::as_str)
    }

    /// Every style in the order it was first used, with its name.
    pub(crate) fn iter(&self) -> impl Iterator<Item = (&K, &str)> + '_ {
        self.order.iter().filter_map(|properties| {
            self.names
                .get(properties)
                .map(|name| (properties, name.as_str()))
        })
    }

    /// The number of styles.
    pub(crate) fn len(&self) -> usize {
        self.order.len()
    }

    /// Whether no style was used.
    pub(crate) fn is_empty(&self) -> bool {
        self.order.is_empty()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn display_names_encode_like_libreoffice() {
        assert_eq!(encode("Heading 1"), "Heading_20_1");
        assert_eq!(encode("Text_body"), "Text_5f_body");
        assert_eq!(encode("1st"), "_31_st");
        assert_eq!(encode("a:b/c"), "a_3a_b_2f_c");
        assert_eq!(encode("Überschrift"), "Überschrift");
        assert_eq!(encode("-x"), "_2d_x");
        assert_eq!(encode(""), "_");
        // Encoding is injective: an underscore is always escaped.
        assert_ne!(encode("a b"), encode("a_20_b"));
    }

    #[test]
    fn named_styles_stay_unique() {
        let mut names = Names::new();
        assert_eq!(names.named("Standard"), "Standard");
        assert_eq!(names.named("Standard"), "Standard_2");
        assert_eq!(names.named("Standard_2"), "Standard_5f_2");
        assert_eq!(names.named("Standard"), "Standard_3");
    }

    #[test]
    fn automatic_names_skip_taken_ones() {
        let mut names = Names::new();
        assert_eq!(names.named("P2"), "P2");
        assert_eq!(names.automatic("P"), "P1");
        assert_eq!(names.automatic("P"), "P3");
        assert_eq!(names.automatic("T"), "T1");
    }

    #[test]
    fn equal_properties_share_an_automatic_style() {
        let mut names = Names::new();
        let mut styles = AutoStyles::new("T");
        assert!(styles.is_empty());
        assert_eq!(styles.name(&("bold", 24), &mut names), "T1");
        assert_eq!(styles.name(&("italic", 24), &mut names), "T2");
        assert_eq!(styles.name(&("bold", 24), &mut names), "T1");
        assert_eq!(styles.len(), 2);
        let listed: Vec<_> = styles.iter().map(|(key, name)| (key.0, name)).collect();
        assert_eq!(listed, [("bold", "T1"), ("italic", "T2")]);
    }
}
