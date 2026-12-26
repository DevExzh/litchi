//! First occurrences in part order. Keep duplicate definitions visible in
//! the catalogue, but resolve a reference exactly as a forward scan would.
use std::collections::HashMap;

use super::{AbstractNum, Catalog, Num};

#[derive(Debug, Clone)]
pub(super) struct Index {
    pub definitions: HashMap<u32, usize>,
    pub instances: HashMap<u32, usize>,
    pub linked: Vec<Option<usize>>,
}

impl Index {
    pub(super) fn new(definitions: &[AbstractNum], instances: &[Num]) -> Self {
        let mut index = Self {
            definitions: HashMap::new(),
            instances: HashMap::new(),
            linked: Vec::new(),
        };
        for (at, num) in instances.iter().enumerate() {
            index.instances.entry(num.id).or_insert(at);
        }
        let mut styles = HashMap::new();
        for (at, definition) in definitions.iter().enumerate() {
            index.definitions.entry(definition.id).or_insert(at);
            if let Some(style) = definition.style_link() {
                styles.entry(style).or_insert(at);
            }
        }
        // Resolve the one permitted hop once, even for a long style name
        // shared by every list paragraph in the document.
        if !styles.is_empty() {
            index.linked = definitions
                .iter()
                .map(|d| styles.get(d.num_style_link()?).copied())
                .collect();
        }
        index
    }
}

impl Catalog {
    /// The zero-based position of abstract definition `id` and the definition
    /// supplying its levels. An empty definition can inherit all its levels
    /// from a numbering style. The position still identifies the original
    /// definition in [`Self::abstract_nums`] so its instances stay together.
    #[must_use]
    pub fn level_definition(&self, id: u32) -> Option<(usize, &AbstractNum)> {
        let at = *self.index.definitions.get(&id)?;
        let source = if self.abstracts[at].levels.is_empty() {
            self.index.linked.get(at).copied().flatten().unwrap_or(at)
        } else {
            at
        };
        Some((at, &self.abstracts[source]))
    }
}

#[test]
fn repeated_identifiers_keep_the_first_match() {
    let xml = format!(
        r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:abstractNum w:abstractNumId="99"><w:numStyleLink w:val="List"/></w:abstractNum>
        <w:abstractNum w:abstractNumId="99"/>
        <w:abstractNum w:abstractNumId="3"><w:styleLink w:val="List"/>{}<w:lvl w:ilvl="8"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>
        <w:abstractNum w:abstractNumId="4"><w:styleLink w:val="List"/></w:abstractNum>
        <w:num w:numId="5"><w:abstractNumId w:val="99"/></w:num>
        <w:num w:numId="5"><w:abstractNumId w:val="4"/></w:num></w:numbering>"#,
        r#"<w:lvl w:ilvl="0"/>"#.repeat(10)
    );
    let catalog = super::Catalog::from_xml(xml.into_bytes().into()).unwrap();
    let (at, source) = catalog.level_definition(99).unwrap();
    assert_eq!((at, source.id()), (0, 3));
    assert_eq!(catalog.format_of(5, 8), Some("bullet"));
    assert!(catalog.level_of(5, 9).is_none());
    assert_eq!(catalog.abstract_nums()[2].levels().len(), 11);
}
