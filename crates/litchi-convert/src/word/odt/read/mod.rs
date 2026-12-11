//! Lower OpenDocument text stories into the shared Word composition model.
//! Mixed content must be read in document order, including markers between runs.

mod body;
mod drawings;
mod fidelity;
mod layout;
mod styles;

use std::collections::{HashMap, HashSet};

use crate::error::{Error, Result};
use crate::report::{Category, Location, Reason, Recorder, Story};
use crate::shared::odf::units::parse_length;
use crate::word::{bridge, model::*};
use litchi_core::{FileFormat, Metadata};
use litchi_odf_common::namespace::*;
use litchi_odf_common::{SemanticLimitKind, SemanticLimits};
use roxmltree::{Document as Xml, Node};

type Element<'a> = Node<'a, 'a>;

fn read_error(e: impl Into<crate::LeafError>) -> Error {
    Error::read(FileFormat::Odt, e)
}

fn invalid(message: &str) -> Error {
    read_error(litchi_core::Error::InvalidFormat(message.into()))
}

fn parse(xml: &str) -> Result<Xml<'_>> {
    let dom = Xml::parse_with_options(
        xml,
        roxmltree::ParsingOptions {
            nodes_limit: SemanticLimits::DEFAULT.max_units() as u32,
            ..Default::default()
        },
    )
    .map_err(|e| invalid(&e.to_string()))?;
    // Story lowering is recursive; check the longest path once, iteratively.
    let mut path = Vec::new();
    for node in dom.descendants() {
        while path.last().copied() != node.parent().map(|v| v.id()) {
            path.pop();
        }
        path.push(node.id());
        if path.len() > 128 {
            return Err(read_error(litchi_odf_common::Error::Limit {
                kind: litchi_odf_common::LimitKind::Semantic(SemanticLimitKind::Depth),
                observed: path.len() as u64,
                maximum: 128,
            }));
        }
    }
    Ok(dom)
}

fn child<'a>(n: Element<'a>, ns: &str, name: &str) -> Option<Element<'a>> {
    n.children().find(|c| c.has_tag_name((ns, name)))
}

fn tag(n: Element<'_>) -> (&str, &str) {
    (n.tag_name().namespace().unwrap_or(""), n.tag_name().name())
}

fn twips(value: &str) -> Option<i32> {
    parse_length(value)?.twips()?.value.try_into().ok()
}

fn emu(value: &str) -> Option<i64> {
    Some(parse_length(value)?.emu()?.value)
}

fn open_options(rec: &Recorder<'_>) -> Result<litchi_odf_common::OpenOptions> {
    use litchi_odf_common::{OpenOptions, SourceLimits};
    let lim = rec.options().reopen_limits;
    let max = SourceLimits::MAXIMUM;
    let bounds = SourceLimits::builder()
        .max_input_bytes(lim.max_input_bytes.min(max.max_input_bytes()))
        .and_then(|b| b.max_entry_bytes(lim.max_entry_bytes.min(max.max_entry_bytes())))
        .and_then(|b| b.max_aggregate_bytes(lim.max_aggregate_bytes.min(max.max_aggregate_bytes())))
        .and_then(|b| b.build())
        .map_err(read_error)?;
    Ok(OpenOptions::new().source_limits(bounds))
}

fn audit_user_properties(dom: &Xml<'_>, rec: &mut Recorder<'_>) -> Result<()> {
    if let Some(meta) = child(dom.root_element(), OFFICENS, "meta") {
        for _ in meta
            .children()
            .filter(|n| n.has_tag_name((METANS, "user-defined")))
        {
            rec.dropped(
                Category::Metadata,
                Location::Document,
                Reason::NotYetSupported,
            )?;
        }
    }
    Ok(())
}

pub(in crate::word) fn read(bytes: &[u8], rec: &mut Recorder<'_>) -> Result<Document> {
    let options = open_options(rec)?;
    if bytes.starts_with(litchi_core::detection::utils::ZIP_SIGNATURE) {
        let package =
            litchi_odt::Package::from_bytes_with_options(bytes, options).map_err(read_error)?;
        let source = package.document().map_err(read_error)?;
        let part = |name| source.member_data(name).map_err(read_error);
        for (member, category) in [
            (
                "META-INF/documentsignatures.xml",
                Category::DigitalSignatures,
            ),
            ("META-INF/macrosignatures.xml", Category::DigitalSignatures),
            ("Basic/script-lc.xml", Category::Macros),
            ("Scripts/script-lc.xml", Category::Macros),
        ] {
            if part(member)?.is_some() {
                rec.dropped(category, Location::Document, Reason::NotRepresentable)?;
            }
        }
        if let Some(meta) = part("meta.xml")?
            && let Ok(s) = std::str::from_utf8(&meta)
        {
            let dom = parse(s)?;
            audit_user_properties(&dom, rec)?;
        }
        let content = part("content.xml")?.ok_or_else(|| invalid("missing ODT content.xml"))?;
        let styles = part("styles.xml")?;
        let utf8 =
            |bytes| std::str::from_utf8(bytes).map_err(|_| invalid("invalid UTF-8 in ODT XML"));
        let content = parse(utf8(&content)?)?;
        let styles = styles
            .as_deref()
            .map(utf8)
            .transpose()?
            .map(parse)
            .transpose()?;
        lower(
            &content,
            styles.as_ref(),
            source.metadata().map_err(read_error)?,
            Some(&source),
            rec,
        )
    } else {
        let source = litchi_odt::flat::Document::from_bytes_with_options(bytes, options)
            .map_err(read_error)?;
        let content = parse(source.xml())?;
        audit_user_properties(&content, rec)?;
        lower(
            &content,
            None,
            source.metadata().map_err(read_error)?,
            None,
            rec,
        )
    }
}

struct Reader<'a, 'r, 'o> {
    doc: Document,
    rec: &'r mut Recorder<'o>,
    package: Option<&'a litchi_odt::Document>,
    styles: styles::Catalog<'a>,
    list_defs: HashMap<&'a str, usize>,
    list_ids: HashMap<&'a str, usize>,
    last_list: HashMap<usize, usize>,
    bookmark_ids: HashMap<String, u32>,
    next_bookmark: u32,
    ends: HashSet<&'a str>,
    comments: HashMap<&'a str, usize>,
    changes: HashMap<&'a str, Element<'a>>,
    expanding_changes: HashSet<&'a str>,
    active_changes: Vec<(&'a str, Revision)>,
    nested_note_refs: Vec<Inline>,
    image_ids: HashMap<&'a str, usize>,
    masters: Vec<Element<'a>>,
    layouts: HashMap<&'a str, Element<'a>>,
    section_starts: Vec<(usize, Option<Element<'a>>, Option<Element<'a>>)>,
    retained: usize,
    spaces: usize,
    grid_columns: usize,
    story: Story,
    paragraph: usize,
}

fn lower<'a>(
    content: &'a Xml<'a>,
    styles: Option<&'a Xml<'a>>,
    metadata: Metadata,
    package: Option<&'a litchi_odt::Document>,
    rec: &mut Recorder<'_>,
) -> Result<Document> {
    let mut reader = Reader {
        doc: Document {
            metadata,
            ..Default::default()
        },
        rec,
        package,
        styles: styles::Catalog::default(),
        list_defs: HashMap::new(),
        list_ids: HashMap::new(),
        last_list: HashMap::new(),
        bookmark_ids: HashMap::new(),
        next_bookmark: 0,
        ends: HashSet::new(),
        comments: HashMap::new(),
        changes: HashMap::new(),
        expanding_changes: HashSet::new(),
        active_changes: Vec::new(),
        nested_note_refs: Vec::new(),
        image_ids: HashMap::new(),
        masters: Vec::new(),
        layouts: HashMap::new(),
        section_starts: Vec::new(),
        retained: 0,
        spaces: 0,
        grid_columns: 0,
        story: Story::Main,
        paragraph: 0,
    };
    for dom in styles.into_iter().chain(std::iter::once(content)) {
        reader.index(dom.root_element())?;
    }
    reader.styles.link(&mut reader.doc, reader.rec)?;
    let body = child(content.root_element(), OFFICENS, "body")
        .and_then(|b| child(b, OFFICENS, "text"))
        .ok_or_else(|| invalid("missing office:text"))?;
    reader.doc.body = reader.blocks(body, None)?;
    reader.sections()?;
    if !reader.bookmark_ids.is_empty() {
        reader.loss(Category::Bookmarks)?;
    }
    if !reader.comments.is_empty() {
        reader.loss(Category::Comments)?;
    }
    if !reader.active_changes.is_empty() {
        reader.loss(Category::TrackedChanges)?;
    }
    bridge::count(&reader.doc, reader.rec);
    Ok(reader.doc)
}

impl<'a> Reader<'a, '_, '_> {
    fn location(&self) -> Location {
        Location::Paragraph {
            story: self.story,
            index: self.paragraph.saturating_sub(1),
        }
    }

    fn loss(&mut self, category: Category) -> Result<()> {
        self.rec
            .degraded(category, self.location(), Reason::NotYetSupported)
    }

    fn charge(&mut self, bytes: usize) -> Result<()> {
        self.retained = self.retained.saturating_add(bytes);
        SemanticLimits::DEFAULT
            .check_usize(SemanticLimitKind::ContentBytes, self.retained)
            .map_err(read_error)
    }

    fn index(&mut self, root: Element<'a>) -> Result<()> {
        for n in root.children().filter(Node::is_element) {
            match tag(n) {
                (OFFICENS, "styles" | "automatic-styles" | "master-styles" | "font-face-decls") => {
                    for definition in n.children().filter(Node::is_element) {
                        let name = definition.attribute((STYLENS, "name")).unwrap_or("");
                        match tag(definition) {
                            (STYLENS, "style" | "default-style") => {
                                self.styles.add(definition, &mut self.doc, self.rec)?
                            },
                            (STYLENS, "font-face") => {
                                self.styles.fonts.insert(
                                    name,
                                    definition
                                        .attribute((SVGNS, "font-family"))
                                        .unwrap_or(name)
                                        .trim_matches('\''),
                                );
                            },
                            (TEXTNS, "list-style") => self.list_definition(name, definition)?,
                            (STYLENS, "master-page") => self.masters.push(definition),
                            (STYLENS, "page-layout") => {
                                self.layouts.insert(name, definition);
                            },
                            (
                                TEXTNS,
                                "outline-style"
                                | "notes-configuration"
                                | "linenumbering-configuration",
                            ) => self.loss(Category::Numbering)?,
                            _ => self.loss(Category::Styles)?,
                        }
                    }
                },
                (OFFICENS, "scripts") if n.children().any(|c| c.is_element()) => {
                    self.loss(Category::Macros)?
                },
                (OFFICENS, "body" | "meta" | "scripts") => {},
                _ => self.loss(Category::Settings)?,
            }
        }
        for n in root.descendants().filter(Node::is_element) {
            fidelity::attributes(n, self.rec)?;
            match tag(n) {
                (OFFICENS, "annotation-end") => {
                    if let Some(name) = n.attribute((OFFICENS, "name")) {
                        self.ends.insert(name);
                    }
                },
                (TEXTNS, "changed-region") => {
                    if let (Some(id), Some(change)) = (
                        n.attribute((TEXTNS, "id"))
                            .or_else(|| n.attribute((XMLNS, "id"))),
                        n.children().find(Node::is_element),
                    ) {
                        self.changes.insert(id, change);
                    }
                },
                _ => {},
            }
        }
        Ok(())
    }
}
