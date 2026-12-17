//! Publication checks for XML consumed by Word's block readers.
//!
//! Record risk at each splice and check the final bytes after compaction.
//! A small change can alter how another block is read when
//! it inserts or removes the compatibility namespace URI.

use std::collections::BTreeSet;

use litchi_ooxml_common::mce;

use crate::error::Result;
use crate::parts::{document_part::body_block_index, memo::VisiblePayload};

/// Far below the per-attribute limit, even after XML escaping.
const LARGE_VALUE: usize = 64 * 1024;

/// A single XML attribute or text value cannot span a literal '<'. Skip
/// ordinary collections of short tags, including large paragraph batches.
pub(super) fn risky(xml: &[u8]) -> bool {
    if xml.len() < mce::NAMESPACE.len() {
        return false;
    }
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

/// A block-reader check for a main-document replacement built from
/// known XML splices. Keep one check for the entire transaction.
#[derive(Clone, Copy, Debug, Default)]
pub struct BlockReadback {
    needed: bool,
}

impl BlockReadback {
    /// Record a complete removed and inserted XML fragment, including
    /// the full attribute or text value for changes inside a value.
    pub fn record(&mut self, before: &[u8], after: &[u8]) {
        // Check both sides, including the last occurrence of the URI.
        // Only narrow the change inside an already suspicious fragment.
        if !self.needed && (risky(before) || risky(after)) {
            self.needed = changed(before, after);
        }
    }

    /// Check the final main part when a recorded change can affect the
    /// compatibility projection or a block reader limit.
    ///
    /// # Errors
    /// Returns the reader's error if it cannot index the visible blocks.
    pub fn validate(self, after: &[u8]) -> Result<()> {
        if self.needed {
            let visible = VisiblePayload::project(after)?;
            body_block_index(
                visible.projected().map_or(after, |v| v.as_slice()),
                visible.positions(),
            )?;
        }
        Ok(())
    }
}

impl super::Snapshot {
    /// Verify a replacement main document before publishing it over this
    /// snapshot. Native transactions perform the same check at commit.
    ///
    /// # Errors
    /// Returns the visible document reader's error if a change involving
    /// large values or compatibility processing would make blocks unreadable.
    pub fn validate_replacement(&self, after: &[u8]) -> Result<()> {
        BlockReadback {
            needed: changed(self.xml_bytes(), after),
        }
        .validate(after)
    }
}

/// A transaction may replace or remove a part several times. Keep only
/// identities until the final graph is available. OPC names compare
/// ignoring ASCII case.
#[derive(Clone, Default)]
pub(crate) struct AffectedParts {
    stories: BTreeSet<String>,
    candidates: BTreeSet<String>,
    introduced: BTreeSet<String>,
}

fn story_relationship(kind: &str) -> bool {
    use litchi_opc::constants::relationship_type::{FOOTER, HEADER};
    matches!(
        kind,
        HEADER
            | FOOTER
            | "http://purl.oclc.org/ooxml/officeDocument/relationships/header"
            | "http://purl.oclc.org/ooxml/officeDocument/relationships/footer"
    )
}

/// Probe only the root. A pre-existing relationship can point at a
/// different kind of part. Its presence cannot turn styles or numbering
/// into a story. The actual story reader checks the final payload.
fn story_root(xml: &[u8]) -> bool {
    use quick_xml::events::Event;
    let start = xml
        .strip_prefix(b"\xef\xbb\xbf")
        .unwrap_or(xml)
        .trim_ascii_start();
    if !start.starts_with(b"<") {
        return false;
    }
    let mut reader = quick_xml::Reader::from_reader(xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(tag) | Event::Empty(tag)) => {
                return matches!(tag.local_name().as_ref(), b"hdr" | b"ftr");
            },
            Ok(Event::Decl(_) | Event::Comment(_) | Event::PI(_) | Event::DocType(_)) => {},
            Ok(Event::Text(text)) if text.as_ref().trim_ascii().is_empty() => {},
            Ok(Event::CData(data)) if data.as_ref().trim_ascii().is_empty() => {},
            _ => return false,
        }
    }
}

impl AffectedParts {
    pub(crate) fn is_empty(&self) -> bool {
        self.stories.is_empty() && self.candidates.is_empty() && self.introduced.is_empty()
    }

    pub(crate) fn record(&mut self, change: &super::GraphChange, forward: bool) {
        if forward {
            self.inserted(&change.parts, &change.relationships);
        } else {
            for part in &*change.parts {
                let name = part.name.to_ascii_lowercase();
                self.stories.remove(&name);
                self.candidates.remove(&name);
            }
            for rel in &*change.relationships {
                self.introduced.remove(&rel.id);
            }
        }
        for part in &*change.replaced {
            match part.story_splices {
                Some(check) => {
                    // An explicitly edited story is already identified by
                    // its name and root, even with a noncanonical MIME type.
                    if check.needed && story_root(&part.before) {
                        self.stories.insert(part.name.to_ascii_lowercase());
                    }
                },
                None => {
                    // A raw replacement can change the root itself.
                    if story_root(&part.before) || story_root(&part.after) {
                        self.candidates.insert(part.name.to_ascii_lowercase());
                    }
                },
            }
        }
    }

    pub(crate) fn inserted(
        &mut self,
        parts: &[super::TransferPart],
        relationships: &[super::TransferRelationship],
    ) {
        for rel in relationships {
            if !rel.external && story_relationship(&rel.relationship_type) {
                self.introduced.insert(rel.id.clone());
            }
        }
        // A newly added part can also satisfy a pre-existing relationship.
        for part in parts {
            if story_root(&part.blob) {
                self.candidates.insert(part.name.to_ascii_lowercase());
            }
        }
    }

    fn resolve_candidates(&mut self, rels: &litchi_opc::Relationships) {
        if self.candidates.is_empty() {
            return;
        }
        // Directory normalization leaves the last ordinary segment intact.
        // Let OPC resolve ambiguous endings and full paths for possible hits.
        let filenames: BTreeSet<_> = self
            .candidates
            .iter()
            .filter_map(|name| name.rsplit('/').next())
            .collect();
        for rel in rels.iter() {
            if rel.is_external() || !story_relationship(rel.reltype()) {
                continue;
            }
            let last = rel.target_path().rsplit('/').next().unwrap_or_default();
            if !matches!(last, "" | "." | "..")
                && !filenames.contains(last.to_ascii_lowercase().as_str())
            {
                continue;
            }
            // An invalid pre-existing target cannot address a changed part.
            // Leave its diagnosis to package validation, just as on open.
            if let Ok(target) = rel.target_partname() {
                let name = target.as_str().to_ascii_lowercase();
                if self.candidates.contains(&name) {
                    self.stories.insert(name);
                }
            }
        }
    }

    pub(crate) fn validate(mut self, opc: &litchi_opc::OpcPackage) -> Result<()> {
        if !self.introduced.is_empty() || !self.candidates.is_empty() {
            let rels = opc.main_document_part()?.rels();
            // A new story must resolve, even if the new payload has a bad root.
            for id in &self.introduced {
                if let Some(rel) = rels.get(id) {
                    let name = rel.target_partname()?.as_str().to_ascii_lowercase();
                    self.candidates.remove(&name);
                    self.stories.insert(name);
                }
            }
            self.resolve_candidates(rels);
        }
        for name in self.stories {
            let uri = litchi_opc::PackURI::new(name).map_err(crate::Error::Uri)?;
            let part = opc.get_part(&uri)?;
            crate::header_footer::Story::from_part(part, Default::default())?.blocks()?;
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
    fn ordinary_splices_do_not_read_untouched_blocks_between_them() {
        use super::super::{ParagraphTextReplacement, Snapshot};
        use litchi_core::Position;

        // An unaddressable block between the two changes detects any
        // readback of this otherwise valid native document.
        let p = "<w:p><w:r><w:t>Original</w:t></w:r></w:p>";
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{p}<w:tbl><w:tblPr><w:tblCaption w:val="{}"/></w:tblPr></w:tbl>{p}</w:body></w:document>"#,
            "x".repeat(crate::document::MAX_BLOCK_ATTRIBUTE_BYTES + 1)
        );
        let source = Snapshot::from_xml(xml.into_bytes()).unwrap();
        for (value, risky) in [
            ("changed", false),
            (URI, true),
            (&"a".repeat(LARGE_VALUE + 1), true),
        ] {
            let mut edit = source.edit();
            edit.replace_body_paragraph_texts(&[
                ParagraphTextReplacement::new(Position::new(0), "first"),
                ParagraphTextReplacement::new(Position::new(1), value),
            ])
            .unwrap();
            assert_eq!(edit.commit().is_err(), risky);
        }
    }

    #[test]
    fn story_readback_skips_ordinary_splices_but_checks_unknown_and_risky_edits() {
        use crate::document::{NewStory, StoryTarget};
        use crate::header_footer::{Kind, Role};
        use litchi_core::Position;

        for role in [Role::Header, Role::Footer] {
            let mut edit = crate::Package::new().unwrap().edit().unwrap();
            let name = edit
                .add_header_footer(role, Kind::Primary, &NewStory::new("Before"))
                .unwrap();
            let file = edit.commit().unwrap().into_package();
            // As in the body test, a pre-existing unaddressable block
            // detects an unnecessary index of the entire story.
            let mut graph = file.edit_opc();
            let uri = litchi_opc::PackURI::new(name.clone()).unwrap();
            let part = graph.package_mut().get_part_mut(&uri).unwrap();
            let xml = std::str::from_utf8(part.blob()).unwrap().replace(
                "</w:p>",
                &format!(
                    r#"</w:p><w:tbl><w:tblPr><w:tblCaption w:val="{}"/></w:tblPr></w:tbl>"#,
                    "x".repeat(crate::document::MAX_BLOCK_ATTRIBUTE_BYTES + 1)
                ),
            );
            part.set_blob(xml.clone().into_bytes());
            let file = graph.commit().unwrap().into_package();

            let mut edit = file.edit().unwrap();
            edit.edit_story(StoryTarget::Part(&name), |story| {
                story
                    .replace_paragraph_text(Position::new(0), "Title")
                    .map(|_| ())
            })
            .unwrap();
            let result = edit.commit().unwrap().into_package();
            assert!(
                String::from_utf8_lossy(&result.part_xml(&name).unwrap().unwrap())
                    .contains("Title")
            );

            for value in [URI.to_owned(), "z".repeat(LARGE_VALUE + 1)] {
                let mut edit = file.edit().unwrap();
                edit.edit_story(StoryTarget::Part(&name), |story| {
                    story
                        .replace_paragraph_text(Position::new(0), value)
                        .map(|_| ())
                })
                .unwrap();
                assert!(matches!(
                    edit.commit(),
                    Err(crate::document::Error::Document(
                        crate::Error::BlockReadLimit { .. }
                    ))
                ));
            }
            let mut edit = file.edit().unwrap();
            edit.replace_part(&name, xml.replace("Before", "Title").into_bytes())
                .unwrap();
            assert!(matches!(
                edit.commit(),
                Err(crate::document::Error::Document(
                    crate::Error::BlockReadLimit { .. }
                ))
            ));
        }
    }

    #[test]
    fn only_new_standard_story_relationships_require_a_story_root() {
        use litchi_opc::constants::relationship_type::{FOOTER, HEADER};
        for (kind, standard) in [
            (HEADER, true),
            (FOOTER, true),
            (
                "http://purl.oclc.org/ooxml/officeDocument/relationships/header",
                true,
            ),
            (
                "http://purl.oclc.org/ooxml/officeDocument/relationships/footer",
                true,
            ),
            ("https://example.org/graphics/header", false),
            ("https://example.org/graphics/footer", false),
        ] {
            let mut edit = crate::Package::new().unwrap().edit().unwrap();
            edit.add_related_part(
                kind,
                "",
                "part",
                ".xml",
                "application/xml",
                b"<graphics/>".to_vec(),
            )
            .unwrap();
            assert_eq!(edit.commit().is_err(), standard, "{kind}");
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
