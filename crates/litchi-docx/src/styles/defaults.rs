//! The document defaults in the styles part (ECMA-376 §17.7.5).

use super::catalog::Catalog;
use crate::document;
use crate::error::{Error, Result};
use crate::namespace::{STRICT_WORDPROCESSINGML_NAMESPACE, WORDPROCESSINGML_NAMESPACE};
use crate::part_scan::{self, Child, Element, Tree, qualified, wrap};
use crate::properties;

/// Formatting inherited before named styles and direct formatting are applied.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct Defaults {
    /// The direct properties in `w:rPrDefault`.
    pub run: properties::Run,
    /// The direct properties in `w:pPrDefault`.
    pub paragraph: properties::Paragraph,
}

impl Catalog {
    /// Read the document defaults, leaving absent properties unset.
    ///
    /// # Errors
    ///
    /// Returns an error for malformed property markup.
    pub fn document_defaults(&self) -> Result<Defaults> {
        let tree = locate(self.xml())?;
        let Some(index) = tree.child(0, b"docDefaults") else {
            return Ok(Defaults::default());
        };
        let mut defaults = Defaults::default();
        if let Some(run) = tree.child(index, b"rPrDefault") {
            defaults.run =
                properties::parse_run(&fragment(self.xml(), &tree, run, "r"), &tree.bindings(run))?;
        }
        if let Some(para) = tree.child(index, b"pPrDefault") {
            defaults.paragraph = properties::parse_paragraph(
                &fragment(self.xml(), &tree, para, "p"),
                &tree.bindings(para),
            )?;
        }
        Ok(defaults)
    }

    pub(crate) fn with_defaults(&self, target: &Defaults) -> document::Result<Option<Vec<u8>>> {
        let xml = self.xml();
        let tree = locate(xml)?;
        let defaults = tree.child(0, b"docDefaults");
        let mut changes = Vec::new();
        // CT_DocDefaults puts rPrDefault before pPrDefault. The inner markup
        // has exactly the shape the direct-property readers and splicers use.
        for (local, tag) in [("rPrDefault", "r"), ("pPrDefault", "p")] {
            let child = defaults.and_then(|index| tree.child(index, local.as_bytes()));
            let scope = child.or(defaults).unwrap_or(0);
            let element_prefix = &tree.elements[scope].prefix;
            let mut bindings = tree.bindings(scope);
            let (prefix, declaration) = property_prefix(element_prefix, &mut bindings)?;
            let inner = child.map_or(&[][..], |index| {
                let element = &tree.elements[index];
                &xml[element.tag_end..element.close]
            });
            let wrapper = wrap(&prefix, tag, inner);
            let spliced = if tag == "r" {
                let current = properties::parse_run(&wrapper, &bindings)?;
                properties::splice_run(&wrapper, &current, &target.run, &bindings)
            } else {
                let current = properties::parse_paragraph(&wrapper, &bindings)?;
                properties::splice_paragraph(
                    &wrapper,
                    &current,
                    &target.paragraph,
                    self.is_strict(),
                    &bindings,
                )
            }
            .map_err(|error| match error {
                properties::SpliceError::Refused(reason) => document::Error::Refused {
                    position: 0,
                    reason,
                },
                properties::SpliceError::Document(error) => document::Error::Document(error),
                properties::SpliceError::Transaction(error) => error,
            })?;
            let Some(spliced) = spliced else { continue };
            let content = part_scan::unwrap(&prefix, tag, &spliced)?;
            let mut bytes = match child {
                Some(index) => fill(xml, &tree.elements[index], local, content),
                None => wrap(element_prefix, local, content),
            };
            if let Some(declaration) = declaration {
                let at = 1 + local.len();
                bytes.splice(at..at, declaration.bytes());
            }
            changes.push(Child {
                local,
                bytes: Some(bytes),
            });
        }
        if changes.is_empty() {
            return Ok(None);
        }
        if let Some(index) = defaults {
            return Ok(Some(part_scan::rewrite_children(
                xml,
                &tree,
                index,
                "docDefaults",
                &changes,
                &["rPrDefault", "pPrDefault"],
            )?));
        }
        // CT_Styles starts with docDefaults, before latentStyles and style.
        let root = tree.root()?;
        let mut content = Vec::new();
        for child in changes {
            if let Some(bytes) = child.bytes {
                content.extend(bytes);
            }
        }
        let bytes = wrap(&root.prefix, "docDefaults", &content);
        Ok(Some(if root.empty {
            part_scan::splice(
                xml,
                root.start,
                root.end,
                &fill(xml, root, "styles", &bytes),
            )
        } else {
            part_scan::splice(xml, root.tag_end, root.tag_end, &bytes)
        }))
    }
}

/// Keep attributes and local namespace declarations, including on empty tags.
fn fill(xml: &[u8], element: &Element, local: &str, content: &[u8]) -> Vec<u8> {
    let mut bytes = xml[element.start..element.tag_end].to_vec();
    if element.empty {
        bytes.truncate(bytes.len() - 2);
        bytes.push(b'>');
    }
    bytes.extend_from_slice(content);
    if element.empty {
        bytes.extend_from_slice(format!("</{}>", qualified(&element.prefix, local)).as_bytes());
    } else {
        bytes.extend_from_slice(&xml[element.close..element.end]);
    }
    bytes
}

fn fragment(xml: &[u8], tree: &Tree, index: usize, tag: &str) -> Vec<u8> {
    let element = &tree.elements[index];
    wrap(&element.prefix, tag, &xml[element.tag_end..element.close])
}

// A default namespace applies to elements only. The property splicer needs
// a named binding for attributes such as w:val, even on an unprefixed part.
fn property_prefix(
    prefix: &[u8],
    bindings: &mut part_scan::Bindings,
) -> Result<(Vec<u8>, Option<String>)> {
    if !prefix.is_empty() {
        return Ok((prefix.to_vec(), None));
    }
    let (_, namespace) = bindings
        .iter()
        .find(|(name, _)| name.is_none())
        .ok_or_else(|| Error::InvalidFormat("missing default Word namespace".into()))?;
    if let Some((Some(name), _)) = bindings
        .iter()
        .find(|(name, uri)| name.is_some() && uri == namespace)
    {
        return Ok((name.clone(), None));
    }
    let mut name = String::from("w");
    while bindings
        .iter()
        .any(|(bound, _)| bound.as_deref() == Some(name.as_bytes()))
    {
        name.push('w');
    }
    let declaration = format!(r#" xmlns:{name}="{}""#, String::from_utf8_lossy(namespace));
    let prefix = name.into_bytes();
    bindings.push((Some(prefix.clone()), namespace.clone()));
    Ok((prefix, Some(declaration)))
}

// Keep this scan out of ordinary style lookups. A foreign element with the
// same local name must never become the target of a defaults edit.
fn locate(xml: &[u8]) -> Result<Tree> {
    let mut tree = part_scan::scan_kept(xml, 2, |local| local == b"docDefaults")?;
    for index in 0..tree.elements.len() {
        let prefix = &tree.elements[index].prefix;
        if !tree.bindings(index).iter().any(|(name, namespace)| {
            name.as_deref().unwrap_or_default() == prefix.as_ref()
                && matches!(
                    namespace.as_slice(),
                    WORDPROCESSINGML_NAMESPACE | STRICT_WORDPROCESSINGML_NAMESPACE
                )
        }) {
            if index == 0 {
                return Err(Error::InvalidFormat(
                    "the styles root is outside WordprocessingML".into(),
                ));
            }
            tree.elements[index].parent = None;
        }
    }
    Ok(tree)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::properties::Justification;

    fn catalog(body: &str) -> Catalog {
        let xml = format!(
            r#"<x:styles xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:e="urn:extra">{body}</x:styles>"#
        );
        Catalog::from_xml(xml.into_bytes().into()).unwrap()
    }

    #[test]
    fn defaults_precede_styles_and_run_defaults_precede_paragraph_defaults() {
        let tail = r#"<x:latentStyles/><x:style x:styleId="Normal"/>"#;
        for body in [
            "",
            "<x:docDefaults/>",
            "<x:docDefaults><x:pPrDefault/></x:docDefaults>",
        ] {
            let styles = catalog(&format!("{body}{tail}"));
            let mut defaults = styles.document_defaults().unwrap();
            defaults.paragraph.justification = Some(Justification::Center);
            let xml = styles.with_defaults(&defaults).unwrap().unwrap();
            let styles = Catalog::from_xml(xml.into()).unwrap();
            defaults.run.bold = Some(true);
            let xml = styles.with_defaults(&defaults).unwrap().unwrap();
            let text = std::str::from_utf8(&xml).unwrap();
            assert!(text.contains("<x:docDefaults><x:rPrDefault><x:rPr><x:b/></x:rPr></x:rPrDefault><x:pPrDefault>"), "{text}");
            assert!(text.ends_with(&format!("</x:docDefaults>{tail}</x:styles>")));
            let styles = Catalog::from_xml(xml.into()).unwrap();
            assert_eq!(styles.document_defaults().unwrap(), defaults);
            assert!(styles.with_defaults(&defaults).unwrap().is_none());
        }
    }

    #[test]
    fn unprefixed_defaults_bind_new_attributes_without_shadowing_extensions() {
        let xml = br#"<styles xmlns="http://purl.oclc.org/ooxml/wordprocessingml/main" xmlns:w="urn:other"><docDefaults><rPrDefault><w:other/></rPrDefault></docDefaults></styles>"#;
        let styles = Catalog::from_xml(xml.to_vec().into()).unwrap();
        let mut target = styles.document_defaults().unwrap();
        target.run.size = Some(properties::HalfPoints(24));
        let bytes = styles.with_defaults(&target).unwrap().unwrap();
        assert!(std::str::from_utf8(&bytes).unwrap().contains("<w:other/>"));
        assert_eq!(
            Catalog::from_xml(bytes.into())
                .unwrap()
                .document_defaults()
                .unwrap(),
            target
        );
    }

    #[test]
    fn font_edit_preserves_themes_and_foreign_markup() {
        let styles = catalog(
            r#"<e:docDefaults/><x:docDefaults><e:rPrDefault/><x:rPrDefault e:attr="yes"><x:rPr><x:rFonts x:asciiTheme="minorHAnsi" x:hAnsi="Other" e:id="1"/><e:b/></x:rPr><e:extra/></x:rPrDefault></x:docDefaults>"#,
        );
        let mut defaults = styles.document_defaults().unwrap();
        assert_eq!(defaults.run.bold, None);
        defaults.run.fonts.as_mut().unwrap().ascii = Some("A & B".into());
        let xml = styles.with_defaults(&defaults).unwrap().unwrap();
        let expected = std::str::from_utf8(styles.xml())
            .unwrap()
            .replace(r#"e:id="1""#, r#"e:id="1" x:ascii="A &amp; B""#);
        assert_eq!(std::str::from_utf8(&xml).unwrap(), expected);
    }
}
