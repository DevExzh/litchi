//! Publication checks for XML consumed by Word's block readers.
//!
//! Work from the bytes that will actually be published, after all splices
//! and compaction. A small change can alter how another block is read when
//! it inserts or removes the compatibility namespace URI.

use litchi_ooxml_common::mce;

use crate::error::Result;
use crate::parts::{document_part::body_block_index, memo::VisiblePayload};

/// Far below the per-attribute limit, even after XML escaping.
const LARGE_VALUE: usize = 64 * 1024;

/// A single XML attribute or text value cannot span a literal '<'. Skip
/// ordinary collections of short tags, including large paragraph batches.
pub(super) fn risky(xml: &[u8]) -> bool {
    if mce::mentions_namespace(xml) {
        return true;
    }
    let mut rest = xml;
    while rest.len() > LARGE_VALUE {
        let Some(next) = rest[1..=LARGE_VALUE].iter().rposition(|b| *b == b'<') else {
            return true;
        };
        rest = &rest[next + 1..];
    }
    false
}

/// Skip equal edges in blocks so a local edit needs no second XML parse.
/// Keep the complete enclosing tag and text on each side of the change:
/// even replacing a single character can break a URI or enlarge a value.
fn changed(before: &[u8], after: &[u8]) -> bool {
    if std::ptr::eq(before, after) {
        return false;
    }
    let mut start = 0;
    let mut common = before.len().min(after.len());
    let mut suffix = 0;
    for size in [8192, 128, 1] {
        while common >= size && before[start..start + size] == after[start..start + size] {
            start += size;
            common -= size;
        }
        while common >= size
            && before[before.len() - suffix - size..before.len() - suffix]
                == after[after.len() - suffix - size..after.len() - suffix]
        {
            suffix += size;
            common -= size;
        }
    }
    if start == before.len() && start == after.len() {
        return false;
    }
    let left = before[..start]
        .iter()
        .rposition(|b| *b == b'<')
        .unwrap_or(0);
    let right = before[before.len() - suffix..]
        .iter()
        .position(|b| *b == b'<')
        .unwrap_or(suffix);
    risky(&before[left..before.len() - suffix + right])
        || risky(&after[left..after.len() - suffix + right])
}

impl super::Snapshot {
    /// Verify a replacement main document before publishing it over this
    /// snapshot. Native transactions perform the same check at commit.
    ///
    /// # Errors
    /// Returns the visible document reader's error if a change involving
    /// large values or compatibility processing would make blocks unreadable.
    pub fn validate_replacement(&self, after: &[u8]) -> Result<()> {
        if changed(self.xml_bytes(), after) {
            let visible = VisiblePayload::project(after)?;
            body_block_index(
                visible.projected().map_or(after, |v| v.as_slice()),
                visible.positions(),
            )?;
        }
        Ok(())
    }
}

/// A transaction can replace or remove a part several times. Remember
/// identities only, then resolve the surviving stories through the same
/// relationships as the reader. OPC part names compare ignoring ASCII case.
#[derive(Default)]
pub(crate) struct AffectedParts {
    names: std::collections::BTreeSet<String>,
    relationships: std::collections::BTreeSet<String>,
}

impl AffectedParts {
    pub(crate) fn record(&mut self, change: &super::GraphChange, forward: bool) {
        if forward {
            self.inserted(&change.parts, &change.relationships);
        }
        self.names.extend(
            change
                .replaced
                .iter()
                .map(|part| part.name.to_ascii_lowercase()),
        );
    }

    pub(crate) fn inserted(
        &mut self,
        parts: &[super::TransferPart],
        relationships: &[super::TransferRelationship],
    ) {
        self.names
            .extend(parts.iter().map(|part| part.name.to_ascii_lowercase()));
        self.relationships
            .extend(relationships.iter().map(|rel| rel.id.clone()));
    }

    pub(crate) fn validate(mut self, opc: &litchi_opc::OpcPackage) -> Result<()> {
        if self.names.is_empty() && self.relationships.is_empty() {
            return Ok(());
        }
        let main = opc.main_document_part()?;
        let entries = crate::header_footer::catalog::entries_of(main.rels())?;
        for entry in &entries {
            if self.relationships.contains(entry.relationship_id()) {
                self.names.insert(entry.name().to_ascii_lowercase());
            }
        }
        for entry in entries {
            if self.names.remove(&entry.name().to_ascii_lowercase()) {
                let name =
                    litchi_opc::PackURI::new(entry.name().to_owned()).map_err(crate::Error::Uri)?;
                let part = opc.get_part(&name)?;
                crate::header_footer::Story::from_shared_bytes(
                    part.blob_arc(),
                    Default::default(),
                )?
                .blocks()?;
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const URI: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    #[test]
    fn ordinary_edits_and_batches_in_large_documents_skip_readback() {
        let prefix = format!(r#"<w:document xmlns:mc="{URI}"><w:body>"#);
        let body = "<w:p><w:r><w:t>ordinary</w:t></w:r></w:p>".repeat(10_000);
        let xml = format!("{prefix}{body}</w:body></w:document>");
        for edited in [
            xml.replacen("ordinary", "updated", 1),
            xml.replace("ordinary", "batch"),
            xml.replace("</w:body>", "<w:p/></w:body>"),
            xml.clone(),
        ] {
            assert!(!changed(xml.as_bytes(), edited.as_bytes()));
        }
    }

    #[test]
    fn both_edges_of_a_changed_value_are_checked() {
        for value in [URI.to_string(), "a".repeat(LARGE_VALUE + 1)] {
            let before = format!(r#"<w:p><w:r w:val="{value}"/></w:p>"#);
            let after = before.replacen(&value, "short", 1);
            assert!(changed(before.as_bytes(), after.as_bytes()));
            assert!(changed(after.as_bytes(), before.as_bytes()));
            let last = before.replace(&value, &value[..value.len() - 1]);
            assert!(changed(before.as_bytes(), last.as_bytes()));
        }
        assert!(changed(
            b"<w:t>short</w:t>",
            format!("<w:t>{URI}</w:t>").as_bytes()
        ));
    }
}
