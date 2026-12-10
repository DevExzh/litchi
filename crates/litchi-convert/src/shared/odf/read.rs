//! Namespace-aware access to the XML parts exposed by the ODF package facades.

use crate::{Error, FileFormat, Options, Result};
use litchi_odf_common::namespace::STYLENS;
use roxmltree::{Document, Node, ParsingOptions};
use std::collections::HashMap;

pub(crate) fn open_options(
    options: &Options,
) -> std::result::Result<litchi_odf_common::OpenOptions, litchi_odf_common::Error> {
    let limits = options.reopen_limits;
    let source = litchi_odf_common::SourceLimits::builder()
        .max_input_bytes(limits.max_input_bytes)?
        .max_entry_bytes(limits.max_entry_bytes)?
        .max_aggregate_bytes(limits.max_aggregate_bytes)?
        .build()?;
    Ok(litchi_odf_common::OpenOptions::new().source_limits(source))
}

pub(crate) fn document(source: &str, format: FileFormat) -> Result<Document<'_>> {
    Document::parse_with_options(
        source,
        ParsingOptions {
            nodes_limit: 4_000_000,
            ..Default::default()
        },
    )
    .map_err(|e| Error::read(format, litchi_core::Error::InvalidFormat(e.to_string())))
}

pub(crate) fn child<'a>(node: Node<'a, '_>, ns: &str, tag: &str) -> Option<Node<'a, 'a>> {
    node.children().find(|n| n.has_tag_name((ns, tag)))
}

/// Content-local automatic styles override common styles of the same family and name.
pub(crate) struct Styles<'a> {
    named: HashMap<(&'a str, &'a str), Node<'a, 'a>>,
}

impl<'a> Styles<'a> {
    pub(crate) fn new(docs: impl IntoIterator<Item = &'a Document<'a>>) -> Self {
        let mut named = HashMap::new();
        for doc in docs {
            for n in doc.descendants().filter(Node::is_element) {
                if n.has_tag_name((STYLENS, "style")) || n.has_tag_name((STYLENS, "default-style"))
                {
                    if let Some(family) = n.attribute((STYLENS, "family")) {
                        named.insert((family, n.attribute((STYLENS, "name")).unwrap_or("")), n);
                    }
                } else if let Some(name) = n
                    .attribute((STYLENS, "name"))
                    .or_else(|| n.attribute((litchi_odf_common::namespace::DRAWNS, "name")))
                {
                    named.insert((n.tag_name().name(), name), n);
                }
            }
        }
        Self { named }
    }

    pub(crate) fn get(&self, family: &str, name: &str) -> Option<Node<'a, 'a>> {
        self.named.get(&(family, name)).copied()
    }

    pub(crate) fn property(
        &self,
        family: &str,
        name: &str,
        element: &str,
        ns: &str,
        attr: &str,
    ) -> Option<&'a str> {
        let mut style = self.get(family, name);
        for _ in 0..64 {
            let Some(node) = style else { break };
            if let Some(value) = (if element.is_empty() {
                Some(node)
            } else {
                child(node, STYLENS, element)
            })
            .and_then(|p| p.attribute((ns, attr)))
            {
                return Some(value);
            }
            style = node
                .attribute((STYLENS, "parent-style-name"))
                .and_then(|parent| self.get(family, parent));
        }
        self.get(family, "")
            .and_then(|n| child(n, STYLENS, element))?
            .attribute((ns, attr))
    }
}

pub(crate) fn package(
    input: &[u8],
    kind: super::package::Kind,
    options: &Options,
) -> Result<litchi_odf_common::core::Package> {
    let format = kind.format();
    let err = |e| Error::read(format, e);
    let ceiling = options.reopen_limits.max_input_bytes;
    if input.len() as u64 > ceiling {
        return Err(err(litchi_odf_common::Error::Limit {
            kind: litchi_odf_common::LimitKind::Source(
                litchi_odf_common::SourceLimitKind::InputBytes,
            ),
            observed: input.len() as u64,
            maximum: ceiling,
        }));
    }
    let marker = format!("<{}", kind.body_element());
    litchi_odf_common::core::Package::from_bytes_with_options(
        input.to_vec(),
        open_options(options).map_err(err)?,
        kind.mimetype(),
        &marker,
        kind.body_element(),
    )
    .map_err(err)
}

/// Collect displayed paragraph text, including the whitespace represented by ODF elements.
pub(crate) fn paragraph(node: Node<'_, '_>, format: FileFormat) -> Result<String> {
    use litchi_odf_common::namespace::TEXTNS;
    let mut text = String::new();
    for n in node.descendants() {
        if n.is_text() {
            text.push_str(n.text().unwrap_or_default());
        } else if n.has_tag_name((TEXTNS, "s")) {
            let n = n
                .attribute((TEXTNS, "c"))
                .and_then(|v| v.parse().ok())
                .unwrap_or(1usize);
            checked_spaces(&mut text, n, format)?;
        } else if n.has_tag_name((TEXTNS, "tab")) {
            text.push('\t');
        } else if n.has_tag_name((TEXTNS, "line-break")) {
            text.push('\n');
        }
    }
    Ok(text)
}

pub(crate) fn checked_spaces(out: &mut String, count: usize, format: FileFormat) -> Result<()> {
    let maximum = litchi_odf_common::SemanticLimits::default().max_content_bytes();
    let observed = out.len().saturating_add(count) as u64;
    if observed > maximum {
        return Err(Error::read(
            format,
            litchi_odf_common::Error::Limit {
                kind: litchi_odf_common::LimitKind::Semantic(
                    litchi_odf_common::SemanticLimitKind::ContentBytes,
                ),
                observed,
                maximum,
            },
        ));
    }
    out.extend(std::iter::repeat_n(' ', count));
    Ok(())
}
