//! Lower OpenDocument text stories into the shared Word composition model.
//! Mixed content must be read in document order, including markers between runs.

mod body;
mod coverage;
mod drawings;
mod fidelity;
mod layout;
mod styles;

use std::collections::HashMap;

use crate::error::{Error, Result};
use crate::report::{Category, Location, Reason, Recorder, Story};
use crate::shared::odf::units::parse_length;
use crate::word::{
    bridge,
    model::*,
    retained::{self, Budget},
    verified::Rendering,
};
use coverage::{Element, Xml};
use layout::{ListPosition, Marker};
use litchi_core::{FileFormat, Metadata};
use litchi_odf_common::namespace::*;
use litchi_odf_common::{SemanticLimitKind, SemanticLimits};
use roxmltree::Node;

fn read_error(e: impl Into<crate::LeafError>) -> Error {
    Error::read(FileFormat::Odt, e)
}

fn invalid(message: &str) -> Error {
    read_error(litchi_core::Error::InvalidFormat(message.into()))
}

fn parse(xml: &str) -> Result<Xml<'_>> {
    parse_bounded(xml, SemanticLimits::DEFAULT.max_units() as u32)
}

fn parse_bounded(xml: &str, nodes_limit: u32) -> Result<Xml<'_>> {
    let dom = roxmltree::Document::parse_with_options(
        xml,
        roxmltree::ParsingOptions {
            nodes_limit,
            ..Default::default()
        },
    )
    .map_err(|e| match e {
        roxmltree::Error::NodesLimitReached => read_error(litchi_odf_common::Error::Limit {
            kind: litchi_odf_common::LimitKind::Semantic(SemanticLimitKind::Units),
            observed: u64::from(nodes_limit) + 1,
            maximum: u64::from(nodes_limit),
        }),
        _ => invalid(&e.to_string()),
    })?;
    // Story lowering is recursive; check the longest path once, iteratively.
    let mut path = Vec::with_capacity(129);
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
    Xml::new(dom)
}

fn child<'a>(n: Element<'a>, ns: &str, name: &str) -> Option<Element<'a>> {
    n.children()
        .find(|c| c.has_tag_name((ns, name)))
        .map(Element::consume)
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

// Use the index's actual lookup key, including family and part for
// automatic styles. Reuse the budgeted insertion so checking uniqueness
// needs no additional set, even for an unused definition.
fn insert_definition<K: Eq + std::hash::Hash, V>(
    budget: &mut Budget,
    map: &mut HashMap<K, V>,
    key: K,
    value: V,
    category: Category,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let previous = budget.insert(map, key, value)?;
    if previous.is_some() && rec.options().on_loss == crate::OnLoss::Fail {
        rec.degraded(category, Location::Document, Reason::DuplicateStyleName)?;
    }
    Ok(())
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

pub(in crate::word) fn read(
    bytes: &[u8],
    target: FileFormat,
    rec: &mut Recorder<'_>,
) -> Result<Composition> {
    read_model(bytes, target, rec).map(|(doc, _)| doc)
}

pub(in crate::word) fn read_model(
    bytes: &[u8],
    target: FileFormat,
    rec: &mut Recorder<'_>,
) -> Result<(Composition, crate::word::equivalence::SourceDefaults)> {
    let options = open_options(rec)?;
    let mut rendering = Rendering::new(target);
    if bytes.starts_with(litchi_core::detection::utils::ZIP_SIGNATURE) {
        rendering.defaults.packaged = true;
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
        let mut metadata = source.metadata().map_err(read_error)?;
        for name in ["meta.xml", "settings.xml"] {
            if let Some(bytes) = part(name)? {
                let dom = parse(
                    std::str::from_utf8(&bytes).map_err(|_| invalid("invalid UTF-8 in ODT XML"))?,
                )?;
                fidelity::auxiliary(dom.root_element(), &mut metadata, rec)?;
                dom.finish(rec, &mut rendering)?;
            }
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
            metadata,
            Some(&source),
            rec,
            rendering,
            target,
        )
    } else {
        let source = litchi_odt::flat::Document::from_bytes_with_options(bytes, options)
            .map_err(read_error)?;
        let content = parse(source.xml())?;
        lower(
            &content,
            None,
            source.metadata().map_err(read_error)?,
            None,
            rec,
            rendering,
            target,
        )
    }
}

struct Reader<'a, 'r, 'o> {
    target: FileFormat,
    doc: Document,
    rendering: Rendering,
    resources: CompositionResources,
    rec: &'r mut Recorder<'o>,
    package: Option<&'a litchi_odt::Document>,
    styles: styles::Catalog<'a>,
    value_styles: litchi_odt::elements::text::ValueStyles,
    list_defs: HashMap<&'a str, usize>,
    outline: Option<Element<'a>>,
    list_styles: litchi_odt::elements::text::ListStyles<'a>,
    lists: layout::ListStory<'a>,
    sequences: Vec<layout::Sequence>,
    last_instance: [HashMap<usize, usize>; 2],
    note_restarts: Vec<usize>,
    consecutive: HashMap<usize, ()>,
    bookmark_ids: HashMap<&'a str, u32>,
    next_bookmark: u32,
    ends: HashMap<&'a str, ()>,
    comments: HashMap<&'a str, usize>,
    changes: HashMap<&'a str, Element<'a>>,
    expanding_changes: HashMap<&'a str, ()>,
    active_changes: Vec<(&'a str, Revision)>,
    nested_note_refs: Vec<Inline>,
    image_ids: HashMap<(&'a str, Option<&'a str>), usize>,
    first_master: Option<&'a str>,
    masters: Vec<Element<'a>>,
    layouts: HashMap<&'a str, Element<'a>>,
    section_starts: Vec<(usize, Option<Element<'a>>, Option<Element<'a>>)>,
    budget: Budget,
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
    rendering: Rendering,
    target: FileFormat,
) -> Result<(Composition, crate::word::equivalence::SourceDefaults)> {
    let mut reader = Reader::new(metadata, package, rec, target);
    reader.rendering = rendering;
    reader
        .budget
        .charge(retained::metadata_bytes(&reader.doc.metadata))?;
    for dom in styles.into_iter().chain(std::iter::once(content)) {
        reader.budget.charge(dom.bytes())?;
        fidelity::auxiliary(dom.root_element(), &mut reader.doc.metadata, reader.rec)?;
        reader.index(dom.root_element().consume())?;
    }
    reader.styles.link(&mut reader.doc, reader.rec)?;
    // Resolve percentage styles against declared parents first. The
    // renderer fallback is twelve points, expressed in half points.
    reader.doc.defaults.run.size.get_or_insert(24);
    let body = child(content.root_element(), OFFICENS, "body")
        .and_then(|b| child(b, OFFICENS, "text"))
        .ok_or_else(|| invalid("missing office:text"))?;
    let xml = content.root_element().document().input_text();
    let style_xml = styles.map(|part| part.root_element().document().input_text());
    reader.value_styles = litchi_odt::elements::text::ValueStyles::for_display(xml, style_xml);
    reader.list_styles = litchi_odt::elements::text::ListStyles::from_xml(xml, style_xml);
    reader.doc.body = reader.blocks(body, None)?;
    reader.sections()?;
    reader.materialize_note_starts()?;
    if !reader.bookmark_ids.is_empty() {
        reader.loss(Category::Bookmarks)?;
    }
    if !reader.comments.is_empty() {
        reader.loss(Category::Comments)?;
    }
    if !reader.active_changes.is_empty() {
        reader.loss(Category::TrackedChanges)?;
    }
    for dom in styles.into_iter().chain(std::iter::once(content)) {
        dom.finish(reader.rec, &mut reader.rendering)?;
    }
    reader.rendering.finish(&mut reader.doc, reader.rec)?;
    bridge::count(&reader.doc, reader.rec);
    Ok(((reader.doc, reader.resources), reader.rendering.defaults))
}

impl<'a, 'r, 'o> Reader<'a, 'r, 'o> {
    fn new(
        metadata: Metadata,
        package: Option<&'a litchi_odt::Document>,
        rec: &'r mut Recorder<'o>,
        target: FileFormat,
    ) -> Self {
        Self {
            target,
            rendering: Default::default(),
            resources: Default::default(),
            doc: Document {
                metadata,
                ..Default::default()
            },
            rec,
            package,
            styles: styles::Catalog::default(),
            value_styles: Default::default(),
            list_defs: HashMap::new(),
            outline: None,
            list_styles: Default::default(),
            lists: Default::default(),
            sequences: Vec::new(),
            last_instance: Default::default(),
            note_restarts: Vec::new(),
            consecutive: HashMap::new(),
            bookmark_ids: HashMap::new(),
            next_bookmark: 0,
            ends: HashMap::new(),
            comments: HashMap::new(),
            changes: HashMap::new(),
            expanding_changes: HashMap::new(),
            active_changes: Vec::new(),
            nested_note_refs: Vec::new(),
            image_ids: HashMap::new(),
            first_master: None,
            masters: Vec::new(),
            layouts: HashMap::new(),
            section_starts: Vec::new(),
            budget: Budget::new(FileFormat::Odt),
            spaces: 0,
            grid_columns: 0,
            story: Story::Main,
            paragraph: 0,
        }
    }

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
        self.budget.charge(bytes)
    }

    fn index(&mut self, root: Element<'a>) -> Result<()> {
        for n in root.children().filter(Element::is_element) {
            match tag(n) {
                (OFFICENS, "styles" | "automatic-styles" | "master-styles" | "font-face-decls") => {
                    n.consume();
                    for definition in n.children().filter(Element::is_element) {
                        let name = definition.attribute((STYLENS, "name")).unwrap_or("");
                        match tag(definition) {
                            (STYLENS, "style" | "default-style") => self.styles.add(
                                definition,
                                &mut self.doc,
                                self.rec,
                                &mut self.budget,
                            )?,
                            (STYLENS, "font-face") => {
                                definition.consume();
                                use litchi_docx::font::{Family, Font, Pitch};
                                let family = definition
                                    .attribute((SVGNS, "font-family"))
                                    .unwrap_or(name)
                                    .trim_matches('\'');
                                insert_definition(
                                    &mut self.budget,
                                    &mut self.styles.fonts,
                                    name,
                                    family,
                                    Category::Fonts,
                                    self.rec,
                                )?;
                                if let Ok(mut face) = Font::new(family) {
                                    let generic = match definition
                                        .raw
                                        .attribute((STYLENS, "font-family-generic"))
                                    {
                                        Some("roman") => Some(Family::Roman),
                                        Some("swiss") => Some(Family::Swiss),
                                        Some("modern") => Some(Family::Modern),
                                        Some("script") => Some(Family::Script),
                                        Some("decorative") => Some(Family::Decorative),
                                        _ => None,
                                    };
                                    if let Some(generic) = generic {
                                        definition.attribute((STYLENS, "font-family-generic"));
                                        face = face.with_family(generic);
                                    }
                                    if let Some(pitch @ ("fixed" | "variable")) =
                                        definition.raw.attribute((STYLENS, "font-pitch"))
                                    {
                                        definition.attribute((STYLENS, "font-pitch"));
                                        face = face.with_pitch(if pitch == "fixed" {
                                            Pitch::Fixed
                                        } else {
                                            Pitch::Variable
                                        });
                                    }
                                    self.budget.font(
                                        &mut self.resources.font_faces,
                                        face,
                                        self.rec,
                                    )?;
                                } else {
                                    self.loss(Category::Fonts)?;
                                }
                            },
                            (TEXTNS, "list-style") => self.list_definition(name, definition)?,
                            (STYLENS, "master-page") => {
                                self.budget.reserve(&mut self.masters, 1)?;
                                self.masters.push(definition);
                            },
                            (STYLENS, "page-layout") => {
                                insert_definition(
                                    &mut self.budget,
                                    &mut self.layouts,
                                    name,
                                    definition,
                                    Category::Sections,
                                    self.rec,
                                )?;
                            },
                            (TEXTNS, "outline-style") => self.outline = Some(definition),
                            (TEXTNS, "notes-configuration" | "linenumbering-configuration") => {
                                self.loss(Category::Numbering)?
                            },
                            _ => self.loss(Category::Styles)?,
                        }
                    }
                },
                (OFFICENS, "scripts") if n.children().any(|c| c.is_element()) => {
                    self.loss(Category::Macros)?
                },
                (OFFICENS, "body" | "meta" | "settings" | "scripts") => {},
                _ => self.loss(Category::Settings)?,
            }
        }
        for n in root.descendants().filter(Element::is_element) {
            fidelity::measures(n, self.rec)?;
            match tag(n) {
                (OFFICENS, "annotation-end") => {
                    if let Some(name) = n.attribute((OFFICENS, "name")) {
                        self.budget.insert(&mut self.ends, name, ())?;
                    }
                },
                (TEXTNS, "changed-region") => {
                    if let (Some(id), Some(change)) = (
                        n.attribute((TEXTNS, "id"))
                            .or_else(|| n.attribute((XMLNS, "id"))),
                        n.children().find(Element::is_element),
                    ) {
                        n.consume();
                        self.budget.insert(&mut self.changes, id, change)?;
                    }
                },
                _ => {},
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn direct_body_reserves_only_the_blocks_it_emits() {
        let paragraphs = "<text:p>Body</text:p>".repeat(257);
        let xml = format!(
            r#"<office:text xmlns:office="{OFFICENS}" xmlns:text="{TEXTNS}" xmlns:table="{TABLENS}"><office:forms/><text:sequence-decls/>{paragraphs}<table:table><table:table-row><table:table-cell><text:p>Cell</text:p></table:table-cell></table:table-row></table:table><text:p>End</text:p></office:text>"#
        );
        let dom = parse(&xml).unwrap();
        let options = crate::Options::new();
        let mut rec = Recorder::new(&options);
        let mut reader = Reader::new(Metadata::default(), None, &mut rec, FileFormat::Docx);
        let blocks = reader.blocks(dom.root_element(), None).unwrap();
        assert_eq!(blocks.len(), 259);
        assert_eq!(blocks.capacity(), blocks.len());
        assert!(matches!(blocks[257], Block::Table(_)));
        assert!(reader.budget.used >= blocks.capacity() * size_of::<Block>());
    }

    #[test]
    fn frame_breaks_match_the_reopened_word_story() {
        let options = crate::Options::new();
        let mut rec = Recorder::new(&options);
        let source = include_bytes!("../../../../../../test-data/odf/odt/frame-content.fodt");
        let (doc, _) = read(source, FileFormat::Docx, &mut rec).unwrap();
        let package = write(&doc).unwrap().package;
        let (reopened, _) = litchi_docx::compose::read(&package).unwrap();
        let content = |document: &Document| {
            crate::word::compose_story_content_as(document, Story::Main, crate::word::Form::Written)
        };
        assert_eq!(content(&doc), content(&reopened));
        assert!(content(&doc).contains("Host\rBefore after\rNested caption"));
    }

    #[test]
    fn node_ceiling_reports_the_first_excess_semantic_unit() {
        assert!(parse_bounded("<p><span/></p>", 3).is_ok());
        let error = parse_bounded("<p><span>X</span></p>", 3).err().unwrap();
        assert!(error.to_string().contains("observed 4, maximum 3"));
        assert!(matches!(
            error,
            Error::Read {
                source: crate::LeafError::Odf(litchi_odf_common::Error::Limit {
                    kind: litchi_odf_common::LimitKind::Semantic(SemanticLimitKind::Units),
                    observed: 4,
                    maximum: 3
                }),
                ..
            }
        ));
    }

    #[test]
    fn repeated_cells_charge_the_owned_field_instruction_in_each_copy() {
        let retained = |suffix: &str| {
            let xml = format!(
                r#"<table:table xmlns:table="{TABLENS}" xmlns:text="{TEXTNS}" xmlns:xlink="{XLINKNS}"><table:table-row><table:table-cell table:number-columns-repeated="2"><text:p><text:a xlink:href="https://example.org/{suffix}">link</text:a></text:p></table:table-cell></table:table-row></table:table>"#
            );
            let dom = parse(&xml).unwrap();
            let options = crate::Options::new();
            let mut rec = Recorder::new(&options);
            let mut reader = Reader::new(Metadata::default(), None, &mut rec, FileFormat::Docx);
            let table = reader.table(dom.root_element()).unwrap();
            assert_eq!(table.rows[0].cells.len(), 2);
            let mut codes = Vec::new();
            for cell in &table.rows[0].cells {
                let Block::Paragraph(p) = &cell.blocks[0] else {
                    panic!("expected a cell paragraph")
                };
                assert!(reader.budget.used >= p.inlines.capacity() * size_of::<Inline>());
                codes.extend(p.inlines.iter().filter_map(|i| match i {
                    Inline::FieldCode { code, .. } => Some(code.capacity()),
                    _ => None,
                }));
            }
            assert_eq!(codes.len(), 2);
            (reader.budget.used, codes.iter().sum::<usize>())
        };
        let (small, short_codes) = retained("a");
        let (large, long_codes) = retained(&"a".repeat(80));
        assert!(long_codes > short_codes);
        assert_eq!(large - small, long_codes - short_codes);
    }
    #[test]
    fn hyperlink_table_budget_covers_all_owned_body_buffers() {
        let xml = format!(
            r#"<text:section xmlns:table="{TABLENS}" xmlns:text="{TEXTNS}" xmlns:xlink="{XLINKNS}"><table:table><table:table-row><table:table-cell table:number-columns-repeated="2"><text:p><text:a xlink:href="https://example.org/link">link</text:a></text:p></table:table-cell></table:table-row></table:table></text:section>"#
        );
        let dom = parse(&xml).unwrap();
        let options = crate::Options::new();
        let mut rec = Recorder::new(&options);
        let mut reader = Reader::new(Metadata::default(), None, &mut rec, FileFormat::Docx);
        let blocks = reader.blocks(dom.root_element(), None).unwrap();
        let Block::Table(table) = &blocks[0] else {
            panic!()
        };
        let mut owned = blocks.capacity() * size_of::<Block>()
            + table.rows.capacity() * size_of::<Row>()
            + table.grid.capacity() * size_of::<i32>();
        for row in &table.rows {
            owned += row.cells.capacity() * size_of::<Cell>();
            for cell in &row.cells {
                owned += cell.blocks.capacity() * size_of::<Block>();
                let Block::Paragraph(p) = &cell.blocks[0] else {
                    panic!()
                };
                owned += p.inlines.capacity() * size_of::<Inline>()
                    + retained::run_heap(&p.mark)
                    + retained::para_heap(&p.props);
                owned += p.inlines.iter().map(retained::inline_heap).sum::<usize>();
            }
        }
        assert!(
            reader.budget.used >= owned,
            "charged {}, measured {owned}",
            reader.budget.used
        );
    }
}
