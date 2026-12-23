//! Resolve a picture's embedded image without changing the drawing markup.

use super::{Layout, Node, Result, Unsupported};

impl Layout {
    /// Return the embedded image relationship of a unique top-level picture
    /// and whether another object could also use it.
    ///
    /// # Errors
    /// Rejects ambiguous IDs, linked pictures and alternative image sources.
    pub fn picture_relationship(mut self, id: u32) -> Result<(String, bool)> {
        self.check_edit()?;
        let root = self.root.ok_or(Unsupported)?;
        if root.name != "xdr:wsDr" || id == 0 || root.matches_id(id) != 1 {
            return Err(Unsupported);
        }
        let anchor = root
            .children
            .iter()
            .find(|n| n.matches_id(id) != 0)
            .ok_or(Unsupported)?;
        if !matches!(
            anchor.name.as_str(),
            "xdr:oneCellAnchor" | "xdr:twoCellAnchor" | "xdr:absoluteAnchor"
        ) {
            return Err(Unsupported);
        }
        let picture = anchor.unique("xdr:pic")?;
        let identity = picture.unique("xdr:nvPicPr")?.unique("xdr:cNvPr")?;
        if identity.attr("id").and_then(|s| s.parse().ok()) != Some(id)
            || picture.image_sources() != 1
        {
            return Err(Unsupported);
        }
        let fill = picture.unique("xdr:blipFill")?;
        let blip = fill.unique("a:blip")?;
        let (prefix, relationship) = blip
            .attrs
            .iter()
            .find_map(|(key, value)| key.strip_suffix(":embed").map(|prefix| (prefix, value)))
            .ok_or(Unsupported)?;
        let declaration = format!("xmlns:{prefix}");
        let namespace = [blip, fill, picture, anchor, &root]
            .into_iter()
            .find_map(|n| n.attr(&declaration));
        if namespace != Some("http://schemas.openxmlformats.org/officeDocument/2006/relationships")
        {
            return Err(Unsupported);
        }
        let shared = root.references(relationship) != 1;
        Ok((relationship.clone(), shared))
    }
}

impl Node {
    fn unique(&self, name: &str) -> Result<&Node> {
        Ok(&self.children[self.position(name)?.ok_or(Unsupported)?])
    }

    fn image_sources(&self) -> usize {
        self.attrs
            .iter()
            .filter(|(key, _)| matches!(key.rsplit(':').next(), Some("link" | "embed")))
            .count()
            + self.children.iter().map(Node::image_sources).sum::<usize>()
    }

    // Include references with other prefixes and in unprojected group members.
    fn references(&self, id: &str) -> usize {
        self.attrs
            .iter()
            .filter(|(key, value)| key.contains(':') && value == id)
            .count()
            + self
                .children
                .iter()
                .map(|n| n.references(id))
                .sum::<usize>()
    }
}
