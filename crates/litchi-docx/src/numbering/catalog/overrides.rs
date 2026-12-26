//! The levels that a numbering instance replaces as a whole
//! (`w:lvlOverride/w:lvl`), and what a level holds beside its settings.

use std::sync::Arc;

use super::{Catalog, LEVEL_ORDER, Lvl};
use crate::error::Result;
use crate::part_scan::qualified;

impl Catalog {
    /// The levels that numbering instance `num_id` states itself in place of
    /// those of its definition, as a catalog with one definition, or `None`
    /// when it replaces no level.
    ///
    /// ```
    /// use std::sync::Arc;
    /// use litchi_docx::numbering::catalog::Catalog;
    ///
    /// let xml = br#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"/><w:num w:numId="1"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="2"><w:lvl w:ilvl="2"><w:numFmt w:val="upperRoman"/></w:lvl></w:lvlOverride></w:num></w:numbering>"#;
    /// let catalog = Catalog::from_xml(Arc::new(xml.to_vec()))?;
    /// let replaced = catalog.replaced_levels(1)?.unwrap();
    /// let level = replaced.abstract_nums()[0].level(2).unwrap();
    /// assert_eq!(level.format(), Some("upperRoman"));
    /// # Ok::<(), litchi_docx::Error>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns an error for a replaced level that cannot be read.
    pub fn replaced_levels(&self, num_id: u32) -> Result<Option<Self>> {
        let Some(num) = self.num(num_id) else {
            return Ok(None);
        };
        let mut levels = Vec::new();
        for change in self.tree.children(num.element) {
            if self.tree.elements[change].is(b"lvlOverride")
                && let Some(level) = self.tree.child(change, b"lvl")
            {
                let level = &self.tree.elements[level];
                levels.extend_from_slice(&self.xml[level.start..level.end]);
            }
        }
        if levels.is_empty() {
            return Ok(None);
        }
        let root = self.tree.root()?;
        let definition = qualified(&root.prefix, "abstractNum");
        let id = qualified(&root.prefix, "abstractNumId");
        let mut xml = self.xml[root.start..root.tag_end].to_vec();
        xml.extend_from_slice(format!(r#"<{definition} {id}="0">"#).as_bytes());
        xml.append(&mut levels);
        let numbering = qualified(&root.prefix, "numbering");
        xml.extend_from_slice(format!("</{definition}></{numbering}>").as_bytes());
        Self::from_xml(Arc::new(xml)).map(Some)
    }

    /// The markup of numbering instance `num_id` and of its definition.
    #[must_use]
    pub fn markup_of(&self, num_id: u32) -> Option<[&[u8]; 2]> {
        let num = self.num(num_id)?;
        let definition = self.abstract_num(num.abstract_num_id()?)?;
        Some([num.element, definition.element].map(|element| {
            let element = &self.tree.elements[element];
            &self.xml[element.start..element.end]
        }))
    }

    /// What `level` has that its getters and property readers do not cover,
    /// such as a picture bullet or the text of a custom number `format`.
    pub fn other_level_content(&self, level: &Lvl) -> impl Iterator<Item = &'static str> {
        self.tree.children(level.element).filter_map(|child| {
            let child = &self.tree.elements[child];
            let format = |text: &[u8]| text.windows(6).any(|name| name == b"numFmt");
            Some(match () {
                () if child.is(b"lvlPicBulletId") => "lvlPicBulletId",
                () if child.is(b"legacy") => "legacy",
                () if child.is(b"numFmt") => {
                    child.attribute(b"format").filter(|text| !text.is_empty())?;
                    "format"
                },
                () if LEVEL_ORDER.iter().any(|name| child.is(name.as_bytes())) => return None,
                // The older form of a custom format, with one to fall back to.
                () if format(&self.xml[child.start..child.end]) => "format",
                () => "lvl",
            })
        })
    }
}
