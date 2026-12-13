//! Namespace-aware access to the XML parts exposed by the ODF package facades.

pub(crate) use super::consumption::{Document, Node};
use crate::{Error, FileFormat, Options, Result};
use litchi_odf_common::namespace::STYLENS;
use roxmltree::ParsingOptions;
use std::{cell::Cell, collections::HashMap};

/// The deepest element nesting accepted in an ODF part. The readers walk
/// groups, lists and spans recursively, and the ODS package reader applies
/// the same ceiling to `content.xml`.
pub(crate) const MAX_XML_DEPTH: u64 = 1024;

/// The spaces the `text:s` elements of one document may expand to, in total.
/// A `text:c` count is a few bytes of XML but can ask for gigabytes of text.
pub(crate) const MAX_EXPANDED_SPACES: u64 = 16 * 1024 * 1024;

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
    let doc = roxmltree::Document::parse_with_options(
        source,
        ParsingOptions {
            nodes_limit: 4_000_000,
            ..Default::default()
        },
    )
    .map_err(|e| Error::read(format, litchi_core::Error::InvalidFormat(e.to_string())))?;
    Document::checked(doc, format)
}

pub(crate) fn limit(
    format: FileFormat,
    kind: litchi_odf_common::SemanticLimitKind,
    observed: u64,
    maximum: u64,
) -> Error {
    Error::read(
        format,
        litchi_odf_common::Error::Limit {
            kind: litchi_odf_common::LimitKind::Semantic(kind),
            observed,
            maximum,
        },
    )
}

/// Bytes materialised by whitespace expansion and repeated content in one document.
#[derive(Debug, Default)]
pub(crate) struct Expansion(Cell<u64>);

impl Expansion {
    /// Appends `count` spaces to `out`, charging them to the document's
    /// allowance before allocating.
    pub(crate) fn spaces(&self, out: &mut String, count: u64, format: FileFormat) -> Result<()> {
        self.charge(count, format)?;
        out.extend(std::iter::repeat_n(' ', count as usize));
        Ok(())
    }

    /// Reserve the additional storage before copying a repeated value.
    pub(crate) fn charge(&self, count: u64, format: FileFormat) -> Result<()> {
        let maximum = litchi_odf_common::SemanticLimits::default()
            .max_content_bytes()
            .min(MAX_EXPANDED_SPACES);
        let observed = self.0.get().saturating_add(count);
        if observed > maximum {
            return Err(limit(
                format,
                litchi_odf_common::SemanticLimitKind::ContentBytes,
                observed,
                maximum,
            ));
        }
        self.0.set(observed);
        Ok(())
    }
}

pub(crate) fn child<'a>(node: Node<'a, '_>, ns: &str, tag: &str) -> Option<Node<'a, 'a>> {
    node.children()
        .find(|n| n.has_tag_name((ns, tag)))
        .map(Node::consumed)
}

/// Content-local automatic styles override common styles of the same family and name.
/// It also carries the document's whitespace allowance, since every text
/// reader of the document receives it.
pub(crate) struct Styles<'a> {
    named: HashMap<(&'a str, &'a str), Definition<'a>>,
    defaults: Vec<(&'a str, Definition<'a>)>,
    last_named: Cell<Option<StyleMatch<'a>>>,
    pub(crate) expansion: Expansion,
}

type StyleMatch<'a> = ((&'a str, &'a str), Node<'a, 'a>);

/// Names are indexed without claiming them. Reading the same named style
/// many times accounts for its identifying attributes only once.
struct Definition<'a> {
    key: (&'a str, &'a str),
    node: Node<'a, 'a>,
    used: Cell<bool>,
}

impl<'a> Definition<'a> {
    fn new(key: (&'a str, &'a str), node: Node<'a, 'a>) -> Self {
        Self {
            key,
            node,
            used: Cell::new(false),
        }
    }
    fn read(&self) -> Node<'a, 'a> {
        let n = self.node;
        if !self.used.replace(true) {
            use litchi_odf_common::namespace::DRAWNS;
            if n.tag_name().namespace() == Some(DRAWNS) {
                n.accept((DRAWNS, "name"));
            } else {
                n.accept((STYLENS, "name"));
                if matches!(n.tag_name().name(), "style" | "default-style") {
                    n.accept((STYLENS, "family"));
                }
            }
            n.consumed();
        }
        n
    }
}

fn reference_family<'a>(
    n: roxmltree::Node<'a, 'a>,
    a: roxmltree::Attribute<'a, 'a>,
) -> Option<&'a str> {
    use litchi_odf_common::namespace::*;
    Some(match (a.namespace(), a.name()) {
        (Some(TABLENS), "style-name") => match n.tag_name().name() {
            "table" => "table",
            "table-cell" | "covered-table-cell" => "table-cell",
            "table-row" => "table-row",
            "table-column" => "table-column",
            _ => return None,
        },
        (Some(TABLENS), "default-cell-style-name") => "table-cell",
        (Some(DRAWNS), "style-name")
            if n.has_tag_name((DRAWNS, "page")) || n.has_tag_name((STYLENS, "master-page")) =>
        {
            "drawing-page"
        },
        (Some(DRAWNS), "style-name") => "graphic",
        (Some(PRESENTATIONNS), "style-name") => "presentation",
        (Some(PRESENTATIONNS), "presentation-page-layout-name") => "presentation-page-layout",
        (Some(DRAWNS | STYLENS), "master-page-name") => "master-page",
        (Some(TEXTNS), "style-name") => match n.tag_name().name() {
            "p" | "h" => "paragraph",
            "list" => "list-style",
            _ => "text",
        },
        (Some(STYLENS), "parent-style-name") => n.attribute((STYLENS, "family")).unwrap_or(""),
        (Some(STYLENS), "page-layout-name") => "page-layout",
        (Some(STYLENS), "font-name" | "font-name-asian" | "font-name-complex") => "font-face",
        (Some(DRAWNS), "fill-gradient-name") => "gradient",
        (Some(DRAWNS), "fill-image-name") => "fill-image",
        (Some(STYLENS), "data-style-name") => "data-style",
        (Some(STYLENS | CALCEXTNS), "apply-style-name") => "table-cell",
        (Some(DRAWNS), "text-style-name") => "paragraph",
        (Some(TEXTNS), "list-style-name") => "list-style",
        _ => return None,
    })
}

impl<'a> Styles<'a> {
    pub(crate) fn new(docs: impl IntoIterator<Item = &'a Document<'a>>) -> Self {
        use litchi_odf_common::namespace::{DRAWNS, NUMBERNS, OFFICENS, TEXTNS};
        let mut named = HashMap::new();
        let mut defaults: Vec<(&str, Definition<'_>)> = Vec::new();
        let docs: Vec<_> = docs.into_iter().collect();
        let mut automatic = Vec::new();
        for (part, doc) in docs.iter().enumerate() {
            for group in doc.root().children().filter(|n| {
                n.tag_name().namespace() == Some(OFFICENS)
                    && matches!(
                        n.tag_name().name(),
                        "styles" | "automatic-styles" | "font-face-decls" | "master-styles"
                    )
            }) {
                for n in group.descendants().skip(1).filter(Node::is_element) {
                    let tag = n.tag_name();
                    match (tag.namespace(), tag.name()) {
                        (Some(STYLENS), "style" | "default-style") => {
                            let Some(family) = n.attribute((STYLENS, "family")) else {
                                continue;
                            };
                            let name = n.attribute((STYLENS, "name")).unwrap_or("");
                            if !name.is_empty()
                                && n.parent() == Some(group)
                                && group.has_tag_name((OFFICENS, "automatic-styles"))
                                && tag.name() == "style"
                            {
                                automatic.push(((part, family, name), n));
                                continue;
                            }
                            if !matches!(
                                family,
                                "table"
                                    | "table-cell"
                                    | "table-row"
                                    | "table-column"
                                    | "text"
                                    | "paragraph"
                                    | "graphic"
                                    | "presentation"
                                    | "drawing-page"
                            ) {
                                continue;
                            }
                            if n.has_tag_name((STYLENS, "default-style")) {
                                if let Some((_, d)) =
                                    defaults.iter_mut().find(|(key, _)| *key == family)
                                {
                                    *d = Definition::new((family, ""), n);
                                } else {
                                    defaults.push((family, Definition::new((family, ""), n)));
                                }
                            } else if !name.is_empty() {
                                named.insert((family, name), Definition::new((family, name), n));
                            }
                        },
                        (
                            Some(NUMBERNS),
                            "number-style" | "date-style" | "time-style" | "percentage-style"
                            | "currency-style" | "text-style" | "boolean-style",
                        )
                        | (Some(TEXTNS), "list-style")
                        | (
                            Some(STYLENS),
                            "page-layout"
                            | "presentation-page-layout"
                            | "font-face"
                            | "master-page",
                        ) => {
                            if let Some(name) = n.attribute((STYLENS, "name")) {
                                if n.parent() == Some(group)
                                    && group.has_tag_name((OFFICENS, "automatic-styles"))
                                    && !name.is_empty()
                                {
                                    let family = if tag.namespace() == Some(NUMBERNS) {
                                        "data-style"
                                    } else {
                                        tag.name()
                                    };
                                    automatic.push(((part, family, name), n));
                                    continue;
                                }
                                named.insert(
                                    (tag.name(), name),
                                    Definition::new((tag.name(), name), n),
                                );
                            }
                        },
                        (Some(DRAWNS), "gradient" | "fill-image") => {
                            if let Some(name) = n.attribute((DRAWNS, "name")) {
                                named.insert(
                                    (tag.name(), name),
                                    Definition::new((tag.name(), name), n),
                                );
                            }
                        },
                        _ => {},
                    }
                }
            }
        }
        // Automatic styles are local to the declaring XML part and
        // family. Track the dependency graph so an unused cell style
        // cannot keep a number style alive, even through a cycle.
        let mut unreferenced = automatic
            .iter()
            .map(|(key, _)| *key)
            .collect::<std::collections::HashSet<_>>();
        let mut indirect = HashMap::<_, Vec<_>>::new();
        let mut definitions = automatic.iter().peekable();
        'parts: for (part, doc) in docs.iter().enumerate() {
            let mut owner = None;
            let mut end = 0;
            for n in doc.xml.descendants().filter(roxmltree::Node::is_element) {
                if unreferenced.is_empty() {
                    break 'parts;
                }
                if n.id().get() > end {
                    owner = None;
                }
                if let Some((key, node)) = definitions.peek()
                    && key.0 == part
                    && node.raw == n
                {
                    owner = Some(*key);
                    end = n.descendants().next_back().unwrap_or(n).id().get();
                    definitions.next();
                }
                for a in n.attributes() {
                    if !a.name().ends_with("-name") {
                        continue;
                    }
                    let Some(family) = reference_family(n, a) else {
                        continue;
                    };
                    let key = (part, family, a.value());
                    if let Some(source) = owner {
                        if unreferenced.contains(&key) {
                            indirect.entry(source).or_default().push(key)
                        }
                    } else {
                        unreferenced.remove(&key);
                    }
                }
            }
        }
        let mut pending = indirect
            .keys()
            .copied()
            .filter(|name| !unreferenced.contains(name))
            .collect::<Vec<_>>();
        while let Some(source) = pending.pop() {
            if let Some(edges) = indirect.remove(&source) {
                pending.extend(edges.into_iter().filter(|n| unreferenced.remove(n)));
            }
        }
        for (key, node) in automatic {
            if unreferenced.contains(&key) {
                node.unused_automatic();
                continue;
            }
            // Install only reachable overrides. An inactive automatic
            // definition must not mask a common style (including Default).
            let family = if key.1 == "data-style" {
                node.tag_name().name()
            } else {
                key.1
            };
            let id = (family, key.2);
            named.insert(id, Definition::new(id, node));
        }
        Self {
            named,
            defaults,
            last_named: Cell::new(None),
            expansion: Expansion::default(),
        }
    }

    /// Certify the family of a referenced definition. A lookup that fell back
    /// to the default does not account for a missing or wrong-family style.
    pub(super) fn resolves(
        &self,
        n: roxmltree::Node<'_, '_>,
        a: roxmltree::Attribute<'_, '_>,
    ) -> bool {
        use litchi_odf_common::namespace::*;
        if !a.name().ends_with("name") {
            return true;
        }
        let Some(family) = reference_family(n, a) else {
            return !(a.namespace() == Some(TABLENS) && a.name() == "style-name");
        };
        if family == "data-style" {
            return [
                "number-style",
                "date-style",
                "time-style",
                "percentage-style",
                "currency-style",
                "text-style",
                "boolean-style",
            ]
            .iter()
            .any(|tag| self.named.contains_key(&(*tag, a.value())));
        }
        self.named.contains_key(&(family, a.value()))
    }

    pub(crate) fn get(&self, family: &str, name: &str) -> Option<Node<'a, 'a>> {
        if name.is_empty() {
            return self
                .defaults
                .iter()
                .find(|(f, _)| *f == family)
                .map(|(_, d)| d.read());
        }
        let key = (family, name);
        if let Some((cached, n)) = self.last_named.get()
            && cached == key
        {
            return Some(n);
        }
        let d = self.named.get(&key)?;
        let n = d.read();
        self.last_named.set(Some((d.key, n)));
        Some(n)
    }

    /// ODF font-name values identify font-face declarations and can differ
    /// from the actual font family selected for rendering.
    pub(crate) fn font_family<'b>(
        &self,
        face: Option<&'b str>,
        family: Option<&'b str>,
    ) -> Option<&'b str>
    where
        'a: 'b,
    {
        let declared = face
            .and_then(|id| self.get("font-face", id))
            .and_then(|n| n.copied((litchi_odf_common::namespace::SVGNS, "font-family")));
        declared.or(family).or(face)
    }

    #[cfg(feature = "ods")]
    pub(crate) fn cell_data_style(&self, name: &str) -> Option<&'a str> {
        self.property("table-cell", name, "", STYLENS, "data-style-name")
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
            .and_then(|p| p.copied((ns, attr)))
            {
                return Some(value);
            }
            style = node.map_attribute((STYLENS, "parent-style-name"), |parent| {
                self.get(family, parent)
            });
        }
        // Calc uses the common named Default after exhausting the cell's
        // parent chain. An empty property element does not reset a field.
        if family == "table-cell"
            && name != "Default"
            && matches!(
                (element, ns, attr),
                ("", STYLENS, "data-style-name")
                    | (
                        "paragraph-properties",
                        litchi_odf_common::namespace::FONS,
                        "text-align"
                    )
                    | (
                        "text-properties",
                        litchi_odf_common::namespace::FONS,
                        "color"
                    )
            )
        {
            return self.property(family, "Default", element, ns, attr);
        }
        self.get(family, "")
            .and_then(|n| child(n, STYLENS, element))?
            .copied((ns, attr))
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

/// Impress collapses XML whitespace within a paragraph, even when a span
/// splits the run. Explicit ODF controls are content, not collapsible spaces.
#[derive(Default)]
pub(crate) struct ParagraphSpace {
    can_space: bool,
}

impl ParagraphSpace {
    pub(crate) fn literal(&mut self, text: &str, out: &mut String) {
        for c in text.chars() {
            if matches!(c, ' ' | '\t' | '\n' | '\r') {
                if self.can_space {
                    out.push(' ');
                    self.can_space = false;
                }
            } else {
                out.push(c);
                self.can_space = true;
            }
        }
    }

    pub(crate) fn explicit(&mut self) {
        self.can_space = true;
    }
}

/// Collect displayed paragraph text, including the whitespace represented by ODF elements.
pub(crate) fn paragraph(
    node: Node<'_, '_>,
    expansion: &Expansion,
    format: FileFormat,
) -> Result<String> {
    use litchi_odf_common::namespace::TEXTNS;
    node.consumed();
    let mut text = String::new();
    let mut space = ParagraphSpace::default();
    for n in node.descendants() {
        if n.is_text() {
            let literal = n.text().unwrap_or_default();
            if format == FileFormat::Odp {
                space.literal(literal, &mut text);
            } else {
                // Calc preserves literal whitespace as part of the cell value.
                text.push_str(literal);
            }
        } else if n.has_tag_name((TEXTNS, "s")) {
            n.consumed();
            space.explicit();
            expansion.spaces(&mut text, space_count(n), format)?;
        } else if n.has_tag_name((TEXTNS, "tab")) {
            n.consumed();
            space.explicit();
            text.push('\t');
        } else if n.has_tag_name((TEXTNS, "line-break")) {
            n.consumed();
            space.explicit();
            text.push('\n');
        }
    }
    Ok(text)
}

/// The spaces a `text:s` element stands for.
pub(crate) fn space_count(n: Node<'_, '_>) -> u64 {
    n.map_attribute((litchi_odf_common::namespace::TEXTNS, "c"), |v| {
        v.parse().ok()
    })
    .unwrap_or(1)
}

/// Visit auxiliary parts through the same bounded parser as content and styles.
pub(crate) fn auxiliary(
    pkg: &litchi_odf_common::core::Package,
    format: FileFormat,
    target: FileFormat,
    rec: &mut crate::report::Recorder<'_>,
    rendering: &mut super::verified::Rendering,
    mut settings: impl FnMut(&Document<'_>, &mut crate::report::Recorder<'_>) -> Result<()>,
) -> Result<()> {
    use litchi_odf_common::namespace::{DCNS, METANS, OFFICENS};
    let source = pkg.package();
    for part in ["settings.xml", "meta.xml"] {
        if !source.has_file(part).map_err(|e| Error::read(format, e))? {
            continue;
        }
        let bytes = source.get_file(part).map_err(|e| Error::read(format, e))?;
        let xml = std::str::from_utf8(&bytes)
            .map_err(|e| Error::read(format, litchi_core::Error::InvalidFormat(e.to_string())))?;
        let doc = document(xml, format)?;
        if part == "settings.xml" {
            settings(&doc, rec)?;
        } else if target != FileFormat::Xlsb
            && let Some(metadata) = pkg.metadata()
        {
            let keywords = if litchi_core::metadata::keywords::join(&metadata.keywords).is_ok() {
                metadata
                    .keywords
                    .iter()
                    .map(String::as_str)
                    .collect::<std::collections::HashSet<_>>()
            } else {
                Default::default()
            };
            for n in doc.descendants().filter(|n| {
                n.parent()
                    .is_some_and(|p| p.has_tag_name((OFFICENS, "meta")))
            }) {
                let t = n.text();
                let mapped = match (n.tag_name().namespace(), n.tag_name().name()) {
                    (Some(DCNS), "title") => t == metadata.title.as_deref(),
                    (Some(DCNS), "subject") => t == metadata.subject.as_deref(),
                    (Some(DCNS), "description") => t == metadata.description.as_deref(),
                    (Some(DCNS), "creator") => t == metadata.last_modified_by.as_deref(),
                    (Some(METANS), "initial-creator") => t == metadata.author.as_deref(),
                    (Some(DCNS), "language") => t == metadata.language.as_deref(),
                    (Some(METANS), "keyword") => t.is_some_and(|v| keywords.contains(v)),
                    (Some(DCNS), "date") => t
                        .and_then(|v| v.parse().ok())
                        .is_some_and(|time| Some(time) == metadata.modified),
                    (Some(METANS), "creation-date") => t
                        .and_then(|v| v.parse().ok())
                        .is_some_and(|time| Some(time) == metadata.created),
                    _ => false,
                };
                if mapped {
                    n.consumed();
                }
            }
        }
        doc.finish(part, format, None, rec)?;
        rendering.part(part, &doc);
    }
    Ok(())
}
