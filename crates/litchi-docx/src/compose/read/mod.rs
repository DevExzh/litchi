//! DOCX to model: lowers the WordprocessingML parts of a `litchi_docx`
//! package into a [`Document`].
//!
//! The parts are read through the package's OPC graph and walked as
//! bounded element trees, so every construct of a story (fields, ranges,
//! revisions, content controls, drawings) is seen in document order.

mod dom;
mod props;
mod revisions;
mod table_look;
mod text_boxes;
pub(crate) mod theme;
mod unread;

use std::collections::HashMap;

use litchi_opc::{OpcPackage, PackURI};

use self::dom::Node;
use self::props::Ids;
use crate::Result;
use crate::compose::model::{
    Block, BreakKind, BuiltinStyle, Cell, Comment, CommentDate, Defaults, Document, Floating,
    HeaderFooterSet, HorizontalFrom, ImageData, Inline, LevelAlignment, LevelSuffix, LevelText,
    ListDefinition, ListInstance, ListKind, ListLevel, Note, NoteKind, NumberFormat, Paragraph,
    Picture, Protection, Revision, RevisionKind, Row, RunProps, Section, Settings, Style,
    StyleKind, Table, VerticalFrom, Wrap,
};
use crate::compose::model::{CompositionResources, ImageKind};
use crate::compose::notice::{Aspect, Cause, Notice, Place, Recorder, StoryKind};
use crate::compose::vocab;

/// Reads `package` into the model.
///
/// # Errors
///
/// Never fails for a readable package: unreadable parts and constructs the
/// model cannot hold are listed as notices.
pub fn read(package: &crate::Package) -> Result<(Document, Vec<Notice>)> {
    read_document(package, default_equation_limits(), Images::Owned, None)
}

/// Reads a DOCX package with explicit equation conversion bounds.
#[cfg(feature = "equation")]
pub fn read_with_limits(
    package: &crate::Package,
    equation_limits: &litchi_equation::Limits,
) -> Result<(Document, Vec<Notice>)> {
    read_document(package, *equation_limits, Images::Owned, None)
}

/// Reads the written stories for conversion verification. Picture indices,
/// kinds and notices come from the actual package parts. The returned model
/// omits image payloads, so use [`read_with_limits`] for further conversion.
#[cfg(feature = "equation")]
pub fn read_for_verification(
    package: &crate::Package,
    equation_limits: &litchi_equation::Limits,
) -> Result<(Document, Vec<Notice>)> {
    // Check shared-image titles as in read_with_resources, even though
    // verification does not need to keep the resources or media bytes.
    let mut resources = CompositionResources::default();
    read_document(
        package,
        *equation_limits,
        Images::Inspect,
        Some(&mut resources),
    )
}

enum Images {
    Owned,
    #[cfg(feature = "equation")]
    Inspect,
}

/// Read the extended composition, including picture titles and crops,
/// using the default limits. Pass the document and its resources together
/// to [`super::write_with_resources`].
///
/// # Errors
/// Returns the same document errors as [`read`].
pub fn read_extended(
    package: &crate::Package,
) -> Result<(Document, CompositionResources, Vec<Notice>)> {
    extended(package, default_equation_limits())
}

/// Reads a document with picture titles and per-placement crops.
///
/// A shared image with inconsistent placement titles produces a notice.
///
/// # Errors
/// Returns the same document errors as [read_with_limits].
#[cfg(feature = "equation")]
pub fn read_with_resources(
    package: &crate::Package,
    equation_limits: &litchi_equation::Limits,
) -> Result<(Document, CompositionResources, Vec<Notice>)> {
    extended(package, *equation_limits)
}

fn extended(
    package: &crate::Package,
    limits: EquationLimits,
) -> Result<(Document, CompositionResources, Vec<Notice>)> {
    let mut resources = CompositionResources::default();
    let (document, notices) = read_document(package, limits, Images::Owned, Some(&mut resources))?;
    Ok((document, resources, notices))
}

#[cfg(feature = "equation")]
type EquationLimits = litchi_equation::Limits;

#[cfg(not(feature = "equation"))]
type EquationLimits = std::marker::PhantomData<()>;

#[cfg(feature = "equation")]
fn default_equation_limits() -> EquationLimits {
    litchi_equation::Limits::DEFAULT
}

#[cfg(not(feature = "equation"))]
const fn default_equation_limits() -> EquationLimits {
    std::marker::PhantomData
}

fn read_document(
    package: &crate::Package,
    equation_limits: EquationLimits,
    image_mode: Images,
    resources: Option<&mut CompositionResources>,
) -> Result<(Document, Vec<Notice>)> {
    #[cfg(not(feature = "equation"))]
    let _equation_limits = equation_limits;
    let opc = package.opc_package();
    let main = opc
        .main_document_part()
        .map(|part| part.partname().to_string())
        .unwrap_or_else(|_| "/word/document.xml".to_owned());
    let mut recorder = Recorder::default();
    let mut reader = Reader {
        opc,
        recorder: &mut recorder,
        model: Document::default(),
        resources,
        ids: Ids {
            styles: HashMap::new(),
            lists: HashMap::new(),
            theme: theme::ThemeFonts::default(),
            unread: unread::Unread::default(),
        },
        images: HashMap::new(),
        image_mode,
        footnotes: HashMap::new(),
        endnotes: HashMap::new(),
        comments: HashMap::new(),
        paragraphs: HashMap::new(),
        reported: Vec::new(),
        table_styles: table_look::Styles::default(),
        table_text: table_look::TextResolver::new(package),
        conditional_tables: 0,
        mirrored: false,
        #[cfg(feature = "equation")]
        equation_limits,
    };
    if let Some(metadata) = package.metadata() {
        reader.model.metadata = metadata.clone();
    }
    let parts = reader.related_parts(&main);
    let bytes = |kind| parts.get(kind).and_then(|part| reader.part_bytes(part));
    let (theme, settings) = (bytes("theme"), bytes("settings"));
    reader.table_text.theme = theme;
    reader.table_text.settings = settings;
    if let Some(theme) = theme {
        reader.ids.theme = theme::ThemeFonts::read(theme, settings);
    }
    let styles = parts.get("styles").and_then(|part| reader.part_tree(part));
    let styles = styles.as_ref().map(|tree| tree.root());
    if let Some(styles) = styles {
        reader.read_styles(styles);
    }
    if let Some(numbering) = parts.get("numbering") {
        reader.read_numbering(numbering);
        if let Some(styles) = styles {
            reader.number_styles(styles);
        }
    }
    if let Some(settings) = parts.get("settings") {
        reader.read_settings(settings);
    }
    if let Some(footnotes) = parts.get("footnotes") {
        reader.read_notes(footnotes, NoteKind::Footnote)?;
    }
    if let Some(endnotes) = parts.get("endnotes") {
        reader.read_notes(endnotes, NoteKind::Endnote)?;
    }
    if let Some(comments) = parts.get("comments") {
        reader.read_comments(comments)?;
    }
    reader.read_body(&main)?;
    let uneven = |section: &Section| {
        section.props.gutter != 0 || section.props.margin_left != section.props.margin_right
    };
    if reader.mirrored && reader.model.sections.iter().any(uneven) {
        reader.ids.unread.note(Aspect::Sections, "mirrored margins");
    }
    std::mem::take(&mut reader.ids.unread).report(reader.recorder)?;
    if reader.conditional_tables > 0 {
        let cause = Cause::Property {
            name: "table style row and column formatting",
            count: reader.conditional_tables,
        };
        reader
            .recorder
            .dropped(Aspect::Tables, Place::Document, cause)?;
    }
    #[cfg(feature = "vba-inspection")]
    if let Ok(Some(project)) = package.vba()
        && let Ok(part) = opc.get_part(project.project_part_name())
    {
        reader.model.vba_project = Some(part.blob().to_vec());
    }
    if !package.custom_props().is_empty() {
        reader.model.custom_props = Some(package.custom_props().clone());
    }
    if parts.contains_key("vbaProject") {
        reader
            .recorder
            .dropped(Aspect::Macros, Place::Document, Cause::NotSupported)?;
    }
    Ok((reader.model, recorder.notices))
}

/// The most elements and attribute bytes read again for lists that share the
/// levels of another definition.
const MAX_LIST_COPIES: usize = 16 << 20;

/// Whether `definition` may be read once more under the remaining `copies`.
fn copy_of(definition: Node<'_>, copies: &mut usize) -> bool {
    if *copies == 0 {
        return false;
    }
    match copies.checked_sub(definition.size()) {
        Some(rest) => {
            *copies = rest;
            true
        },
        None => {
            *copies = 0;
            false
        },
    }
}

struct Reader<'p, 'r> {
    opc: &'p OpcPackage,
    recorder: &'r mut Recorder,
    model: Document,
    resources: Option<&'r mut CompositionResources>,
    ids: Ids,
    /// Image part name to model image index (`None` when unreadable).
    images: HashMap<String, Option<usize>>,
    image_mode: Images,
    footnotes: HashMap<i64, usize>,
    endnotes: HashMap<i64, usize>,
    comments: HashMap<i64, usize>,
    paragraphs: HashMap<StoryKind, usize>,
    #[cfg(feature = "equation")]
    equation_limits: EquationLimits,
    /// (category, reason) pairs already reported once per document.
    reported: Vec<(Aspect, Cause)>,
    table_styles: table_look::Styles,
    table_text: table_look::TextResolver<'p>,
    /// Whether the margins of even pages are those of odd ones exchanged.
    mirrored: bool,
    /// Tables with conditional formatting outside the model.
    conditional_tables: u32,
}

/// The story a walk belongs to, and the relationships of its part.
#[derive(Clone, Copy)]
struct Context<'a> {
    story: StoryKind,
    part: &'a str,
    revision: Option<&'a Revision>,
}

impl<'p> Reader<'p, '_> {
    /// The parts `part` relates to, by relationship type suffix
    /// (`styles`, `numbering`, ...).
    fn related_parts(&self, part: &str) -> HashMap<String, String> {
        let mut out = HashMap::new();
        let Ok(uri) = PackURI::new(part) else {
            return out;
        };
        let Ok(part) = self.opc.get_part(&uri) else {
            return out;
        };
        for relationship in part.rels().iter() {
            if relationship.is_external() {
                continue;
            }
            let kind = relationship
                .reltype()
                .rsplit('/')
                .next()
                .unwrap_or_default()
                .to_owned();
            if let Ok(target) = relationship.target_partname() {
                out.entry(kind).or_insert_with(|| target.to_string());
            }
        }
        out
    }

    /// The target of relationship `id` of `part`: a part name, or an
    /// external URL with `true`.
    fn relationship(&self, part: &str, id: &str) -> Option<(String, bool)> {
        let uri = PackURI::new(part).ok()?;
        let part = self.opc.get_part(&uri).ok()?;
        let relationship = part.rels().get(id)?;
        if relationship.is_external() {
            return Some((relationship.target_ref().to_owned(), true));
        }
        Some((relationship.target_partname().ok()?.to_string(), false))
    }

    fn part_bytes(&self, name: &str) -> Option<&'p [u8]> {
        let uri = PackURI::new(name).ok()?;
        let part = self.opc.get_part(&uri).ok()?;
        Some(part.blob())
    }

    fn part_tree(&self, name: &str) -> Option<dom::Tree<'p>> {
        self.part_bytes(name).and_then(dom::parse)
    }

    fn location(&mut self, story: StoryKind) -> Place {
        let counter = self.paragraphs.entry(story).or_insert(0);
        let index = *counter;
        *counter += 1;
        Place::Paragraph { story, index }
    }

    /// Records a loss once per document.
    fn loss_once(
        &mut self,
        category: Aspect,
        location: Place,
        reason: Cause,
        dropped: bool,
    ) -> Result<()> {
        if self.reported.contains(&(category, reason)) {
            return Ok(());
        }
        self.reported.push((category, reason));
        if dropped {
            self.recorder.dropped(category, location, reason)
        } else {
            self.recorder.degraded(category, location, reason)
        }
    }

    fn read_styles(&mut self, root: Node<'_>) {
        if let Some(defaults) = root.child("docDefaults") {
            let run = defaults
                .child("rPrDefault")
                .and_then(|node| node.child("rPr"));
            let paragraph = defaults
                .child("pPrDefault")
                .and_then(|node| node.child("pPr"));
            self.model.defaults = Defaults {
                run: props::run(run, &self.ids),
                paragraph: props::paragraph(paragraph, &self.ids),
            };
        }
        let styles: Vec<Node<'_>> = root.children_named("style").collect();
        for style in &styles {
            let Some(id) = style.attr("styleId") else {
                continue;
            };
            if !self.ids.styles.contains_key(id) {
                self.ids.styles.insert(id.to_owned(), self.ids.styles.len());
            }
        }
        let mut model_styles: Vec<Option<Style>> = vec![None; self.ids.styles.len()];
        for style in styles {
            let Some(id) = style.attr("styleId") else {
                continue;
            };
            let Some(&index) = self.ids.styles.get(id) else {
                continue;
            };
            if model_styles[index].is_some() {
                continue;
            }
            let kind = match style.attr("type").unwrap_or("paragraph") {
                "character" => StyleKind::Character,
                "table" => StyleKind::Table,
                "numbering" => StyleKind::Numbering,
                _ => StyleKind::Paragraph,
            };
            let name = style.child_val("name").unwrap_or(id).to_owned();
            let reference = |element: &str| {
                style
                    .child_val(element)
                    .and_then(|other| self.ids.styles.get(other).copied())
                    .filter(|other| *other != index)
            };
            let is_default = matches!(style.attr("default"), Some("1" | "true" | "on"));
            let table = (kind == StyleKind::Table).then(|| {
                let mut table = props::table(style.child("tblPr"), &self.ids);
                self.table_styles
                    .insert(index, style, is_default, &mut table, &self.table_text);
                table
            });
            let mut paragraph = props::paragraph(style.child("pPr"), &self.ids);
            paragraph.style = None;
            let mut run = props::run(style.child("rPr"), &self.ids);
            run.style = None;
            model_styles[index] = Some(Style {
                id: id.to_owned(),
                builtin: builtin_style(&name),
                name,
                kind,
                based_on: reference("basedOn"),
                next: reference("next"),
                linked: reference("link"),
                is_default,
                hidden: style.child("hidden").is_some(),
                semi_hidden: style.child("semiHidden").is_some(),
                unhide_when_used: style.child("unhideWhenUsed").is_some(),
                quick_format: style.child("qFormat").is_some(),
                locked: style.child("locked").is_some(),
                priority: style
                    .child_val("uiPriority")
                    .and_then(|value| value.parse().ok()),
                run,
                paragraph,
                table,
            });
        }
        self.model.styles = model_styles
            .into_iter()
            .enumerate()
            .map(|(index, style)| {
                style.unwrap_or_else(|| Style {
                    id: format!("Style{index}"),
                    name: format!("Style{index}"),
                    kind: StyleKind::Paragraph,
                    based_on: None,
                    next: None,
                    linked: None,
                    builtin: None,
                    is_default: false,
                    hidden: true,
                    semi_hidden: true,
                    unhide_when_used: false,
                    quick_format: false,
                    locked: false,
                    priority: None,
                    run: RunProps::default(),
                    paragraph: Default::default(),
                    table: None,
                })
            })
            .collect();
    }

    /// Adds the list that an `abstractNum` defines, with the levels of its own
    /// that `instance` states. A list without levels takes those of the list
    /// style that it refers to.
    fn add_list(
        &mut self,
        linked: &HashMap<&str, Node<'_>>,
        definition: Node<'_>,
        instance: Option<Node<'_>>,
        id: u32,
        copies: &mut usize,
    ) -> usize {
        let own = |ilvl: usize| {
            instance?
                .children_named("lvlOverride")
                .find(|level| level.attr("ilvl").and_then(|v| v.parse().ok()) == Some(ilvl))?
                .child("lvl")
        };
        let hex = |value: Option<&str>| value.and_then(|value| u32::from_str_radix(value, 16).ok());
        let source = definition
            .child_val("numStyleLink")
            .and_then(|style| linked.get(style).copied())
            .filter(|source| definition.child("lvl").is_none() && copy_of(*source, copies))
            .unwrap_or(definition);
        // Levels are large, and most lists have all nine.
        let mut levels = Vec::with_capacity(9);
        for (ilvl, level) in source.children_named("lvl").take(9).enumerate() {
            levels.push(self.list_level(own(ilvl).unwrap_or(level)));
        }
        let list = ListDefinition {
            id: hex(definition.child_val("nsid"))
                .filter(|_| instance.is_none())
                .unwrap_or(id),
            template: hex(definition.child_val("tmpl")),
            kind: match source.child_val("multiLevelType") {
                Some("singleLevel") => ListKind::Single,
                Some("hybridMultilevel") => ListKind::HybridMulti,
                _ => ListKind::Multi,
            },
            levels,
            name: definition
                .child_val("name")
                .filter(|_| instance.is_none())
                .map(str::to_owned),
        };
        self.model.numbering.definitions.push(list);
        self.model.numbering.definitions.len() - 1
    }

    fn list_level(&self, level: Node<'_>) -> ListLevel {
        let format = level
            .child_val("numFmt")
            .and_then(vocab::parse_number_format)
            .unwrap_or(NumberFormat::DECIMAL);
        let mut paragraph = props::paragraph(level.child("pPr"), &self.ids);
        paragraph.style = None;
        paragraph.numbering = None;
        let mut run = props::run(level.child("rPr"), &self.ids);
        run.style = None;
        ListLevel {
            start: level
                .child_val("start")
                .and_then(|value| value.parse().ok())
                .unwrap_or(1),
            format,
            text: level_text(level.child_val("lvlText").unwrap_or("")),
            alignment: match level.child_val("lvlJc") {
                Some("center") => LevelAlignment::Center,
                Some("right" | "end") => LevelAlignment::Right,
                _ => LevelAlignment::Left,
            },
            suffix: match level.child_val("suff") {
                Some("space") => LevelSuffix::Space,
                Some("nothing") => LevelSuffix::Nothing,
                _ => LevelSuffix::Tab,
            },
            restart_after: level
                .child_val("lvlRestart")
                .and_then(|value| value.parse().ok()),
            legal: level.child("isLgl").is_some(),
            style: level
                .child_val("pStyle")
                .and_then(|id| self.ids.styles.get(id).copied()),
            paragraph,
            run,
        }
    }

    fn read_numbering(&mut self, part: &str) {
        let Some(tree) = self.part_tree(part) else {
            return;
        };
        let root = tree.root();
        let mut abstracts: HashMap<String, usize> = HashMap::new();
        let mut sources = Vec::new();
        let mut copies = MAX_LIST_COPIES;
        // The definitions that list styles name.
        let mut linked = HashMap::new();
        for definition in root.children_named("abstractNum") {
            if let Some(style) = definition.child_val("styleLink") {
                linked.entry(style).or_insert(definition);
            }
        }
        for definition in root.children_named("abstractNum") {
            let Some(id) = definition.attr("abstractNumId") else {
                continue;
            };
            let index = self.model.numbering.definitions.len();
            let list_id = 0x1000_0000 + u32::try_from(index).unwrap_or(0);
            self.add_list(&linked, definition, None, list_id, &mut copies);
            abstracts.insert(id.to_owned(), index);
            sources.push(definition);
        }
        for instance in root.children_named("num") {
            let Some(id) = instance.attr("numId").and_then(|id| id.parse::<u32>().ok()) else {
                continue;
            };
            let Some(&(mut definition)) = instance
                .child_val("abstractNumId")
                .and_then(|abstract_id| abstracts.get(abstract_id))
            else {
                continue;
            };
            // A list with levels of its own gets a definition of its own.
            let source = sources[definition];
            let own = |level: Node<'_>| level.child("lvl").is_some();
            if instance.children_named("lvlOverride").any(own) && copy_of(source, &mut copies) {
                let list_id = 0x2000_0000_u32.wrapping_add(id);
                definition = self.add_list(&linked, source, Some(instance), list_id, &mut copies);
            }
            let start_overrides = instance
                .children_named("lvlOverride")
                .filter_map(|level| {
                    let ilvl: u8 = level.attr("ilvl")?.parse().ok()?;
                    let start = level.child_val("startOverride")?.parse().ok()?;
                    Some((ilvl.min(8), start))
                })
                .collect();
            self.ids
                .lists
                .insert(id, self.model.numbering.instances.len());
            self.model.numbering.instances.push(ListInstance {
                definition,
                start_overrides,
            });
        }
    }

    /// Sets the lists of the styles. Lists refer to styles too, so that these
    /// are read first.
    fn number_styles(&mut self, root: Node<'_>) {
        let mut seen = vec![false; self.model.styles.len()];
        for style in root.children_named("style") {
            let index = style.attr("styleId").and_then(|id| self.ids.styles.get(id));
            // The first of several styles with one identifier counts.
            let Some(&index) = index.filter(|index| !std::mem::replace(&mut seen[**index], true))
            else {
                continue;
            };
            self.model.styles[index].paragraph.numbering = style
                .child("pPr")
                .and_then(|node| node.child("numPr"))
                .and_then(|node| props::numbering_ref(node, &self.ids));
        }
    }

    fn read_settings(&mut self, part: &str) {
        let Some(tree) = self.part_tree(part) else {
            return;
        };
        let root = tree.root();
        let mut settings = Settings {
            even_and_odd_headers: props::toggle(root, "evenAndOddHeaders").unwrap_or(false),
            default_tab_stop: root
                .child_val("defaultTabStop")
                .and_then(|value| value.parse().ok()),
            protection: None,
            track_revisions: root.child("trackRevisions").is_some(),
        };
        if let Some(protection) = root.child("documentProtection")
            && matches!(protection.attr("enforcement"), Some("1" | "true" | "on"))
        {
            settings.protection = match protection.attr("edit") {
                Some("readOnly") => Some(Protection::ReadOnly),
                Some("comments") => Some(Protection::Comments),
                Some("trackedChanges") => Some(Protection::TrackedChanges),
                Some("forms") => Some(Protection::Forms),
                _ => None,
            };
        }
        self.model.settings = settings;
        self.mirrored = props::toggle(root, "mirrorMargins").unwrap_or(false);
        if props::toggle(root, "autoHyphenation").unwrap_or(false) {
            self.ids
                .unread
                .note(Aspect::ParagraphFormatting, "automatic hyphenation");
        }
    }

    fn read_notes(&mut self, part: &str, kind: NoteKind) -> Result<()> {
        let Some(tree) = self.part_tree(part) else {
            return Ok(());
        };
        let root = tree.root();
        let (element, story) = match kind {
            NoteKind::Footnote => ("footnote", StoryKind::Footnote),
            NoteKind::Endnote => ("endnote", StoryKind::Endnote),
        };
        for note in root.children_named(element) {
            if matches!(
                note.attr("type"),
                Some("separator" | "continuationSeparator" | "continuationNotice")
            ) {
                continue;
            }
            let Some(id) = note.attr("id").and_then(|id| id.parse::<i64>().ok()) else {
                continue;
            };
            let context = Context {
                story,
                part,
                revision: None,
            };
            let blocks = self.blocks(note, context)?;
            let notes = match kind {
                NoteKind::Footnote => &mut self.model.footnotes,
                NoteKind::Endnote => &mut self.model.endnotes,
            };
            let index = notes.len();
            notes.push(Note { blocks });
            match kind {
                NoteKind::Footnote => self.footnotes.insert(id, index),
                NoteKind::Endnote => self.endnotes.insert(id, index),
            };
        }
        Ok(())
    }

    fn read_comments(&mut self, part: &str) -> Result<()> {
        let Some(tree) = self.part_tree(part) else {
            return Ok(());
        };
        let root = tree.root();
        for comment in root.children_named("comment") {
            let Some(id) = comment.attr("id").and_then(|id| id.parse::<i64>().ok()) else {
                continue;
            };
            let context = Context {
                story: StoryKind::Comment,
                part,
                revision: None,
            };
            let blocks = self.blocks(comment, context)?;
            self.comments.insert(id, self.model.comments.len());
            self.model.comments.push(Comment {
                author: comment.attr("author").unwrap_or_default().to_owned(),
                initials: comment.attr("initials").unwrap_or_default().to_owned(),
                date: comment.attr("date").and_then(parse_date),
                blocks,
            });
        }
        Ok(())
    }

    fn read_body(&mut self, part: &str) -> Result<()> {
        let Some(tree) = self.part_tree(part) else {
            self.recorder
                .dropped(Aspect::Text, Place::Document, Cause::Unreadable)?;
            self.model.sections.push(default_section(0));
            return Ok(());
        };
        let root = tree.root();
        let Some(body) = root.child("body") else {
            self.model.sections.push(default_section(0));
            return Ok(());
        };
        let context = Context {
            story: StoryKind::Main,
            part,
            revision: None,
        };
        let mut blocks = Vec::with_capacity(Self::direct_blocks(body));
        let mut sections = Vec::new();
        self.body_blocks(body, context, &mut blocks, &mut sections, &mut false)?;
        let final_section = match body.child("sectPr") {
            Some(properties) => self.section(properties, part, blocks.len(), sections.len())?,
            None => default_section(blocks.len()),
        };
        sections.push(final_section);
        self.model.body = blocks;
        self.model.sections = sections;
        Ok(())
    }

    /// Walks the main story's block containers, closing a section at each
    /// paragraph-level section break.
    fn body_blocks(
        &mut self,
        parent: Node<'_>,
        context: Context<'_>,
        blocks: &mut Vec<Block>,
        sections: &mut Vec<Section>,
        join: &mut bool,
    ) -> Result<()> {
        for node in parent.elements() {
            match node.name() {
                "p" => {
                    let (paragraph, join_next) = self.paragraph(node, context)?;
                    if *join && let Some(Block::Paragraph(previous)) = blocks.last_mut() {
                        previous.inlines.extend(paragraph.inlines);
                        previous.props = paragraph.props;
                        previous.mark = paragraph.mark;
                    } else {
                        blocks.push(Block::Paragraph(paragraph));
                    }
                    *join = join_next;
                    if let Some(properties) = node.child("pPr").and_then(|ppr| ppr.child("sectPr"))
                    {
                        *join = false;
                        sections.push(self.section(
                            properties,
                            context.part,
                            blocks.len(),
                            sections.len(),
                        )?);
                    }
                },
                "tbl" => blocks.push(Block::Table(self.table(node, context)?)),
                "sdt" => {
                    self.content_control(context)?;
                    if let Some(content) = node.child("sdtContent") {
                        self.body_blocks(content, context, blocks, sections, join)?;
                    }
                },
                "del" | "moveFrom" => self.accepted_deletion(),
                "customXml" | "ins" | "moveTo" => {
                    self.body_blocks(node, context, blocks, sections, join)?;
                },
                "AlternateContent" => {
                    if let Some(choice) = node.child("Choice").or_else(|| node.child("Fallback")) {
                        self.body_blocks(choice, context, blocks, sections, join)?;
                    }
                },
                "permStart" => self.ids.unread.element(Aspect::ContentControls, node),
                _ => {},
            }
        }
        Ok(())
    }

    fn content_control(&mut self, context: Context<'_>) -> Result<()> {
        let location = Place::Paragraph {
            story: context.story,
            index: self.paragraphs.get(&context.story).copied().unwrap_or(0),
        };
        self.recorder
            .degraded(Aspect::ContentControls, location, Cause::Flattened)
    }

    /// Count immediate paragraph and table blocks.
    fn direct_blocks(parent: Node<'_>) -> usize {
        // Paragraphs and tables contribute one block each. Wrappers
        // may add more, but do not reserve for unknown elements.
        parent
            .elements()
            .filter(|child| matches!(child.name(), "p" | "tbl"))
            .count()
    }

    fn blocks(&mut self, parent: Node<'_>, context: Context<'_>) -> Result<Vec<Block>> {
        // A note often contains a citation paragraph followed by several
        // list items. Size each note once, retaining the empty-story fallback.
        let capacity = match context.story {
            StoryKind::Footnote | StoryKind::Endnote => Self::direct_blocks(parent).max(1),
            _ => 1,
        };
        let mut blocks = Vec::with_capacity(capacity);
        let mut sections = Vec::new();
        self.body_blocks(parent, context, &mut blocks, &mut sections, &mut false)?;
        if blocks.is_empty() {
            blocks.push(Block::Paragraph(Paragraph::default()));
        }
        Ok(blocks)
    }

    fn section(&mut self, node: Node<'_>, part: &str, end: usize, index: usize) -> Result<Section> {
        let mut headers = HeaderFooterSet::default();
        let mut footers = HeaderFooterSet::default();
        for reference in node.elements() {
            let (header, story) = match reference.name() {
                "headerReference" => (true, StoryKind::Header),
                "footerReference" => (false, StoryKind::Footer),
                _ => continue,
            };
            let Some((target, false)) = reference
                .attr("r:id")
                .and_then(|id| self.relationship(part, id))
            else {
                continue;
            };
            let Some(tree) = self.part_tree(&target) else {
                continue;
            };
            let root = tree.root();
            let context = Context {
                story,
                part: &target,
                revision: None,
            };
            let blocks = self.blocks(root, context)?;
            let set = if header { &mut headers } else { &mut footers };
            match reference.attr("type").unwrap_or("default") {
                "first" => set.first = Some(blocks),
                "even" => set.even = Some(blocks),
                _ => set.default = Some(blocks),
            }
        }
        Ok(Section {
            end,
            props: props::section(node, index, &self.ids, self.recorder)?,
            headers,
            footers,
        })
    }

    fn table(&mut self, node: Node<'_>, context: Context<'_>) -> Result<Table> {
        let properties = node.child("tblPr");
        let props = self.table_defaults(properties);
        let grid = node
            .child("tblGrid")
            .map(|grid| {
                grid.children_named("gridCol")
                    .map(|column| column.attr("w").and_then(|w| w.parse().ok()).unwrap_or(0))
                    .collect()
            })
            .unwrap_or_default();
        let mut row_nodes = row_nodes(node);
        row_nodes.retain(|row| !self.removed(*row));
        let mut rows = Vec::with_capacity(row_nodes.len());
        let mut layout = None;
        for &row in &row_nodes {
            self.check_row_layout(row, &props, &mut layout);
            let cell_nodes = cell_nodes(row);
            let mut cells = Vec::with_capacity(cell_nodes.len());
            for cell in cell_nodes {
                if self.removed(cell) {
                    continue;
                }
                cells.push(Cell {
                    props: props::cell(cell.child("tcPr"), &self.ids),
                    blocks: self.blocks(cell, context)?,
                });
            }
            rows.push(Row {
                props: props::row(row.child("trPr"), &self.ids),
                cells,
            });
        }
        self.apply_table_style(properties, &props, &row_nodes, &mut rows);
        Ok(Table { props, grid, rows })
    }

    fn paragraph(&mut self, node: Node<'_>, context: Context<'_>) -> Result<(Paragraph, bool)> {
        let location = self.location(context.story);
        let properties = node.child("pPr");
        let props = props::paragraph(properties, &self.ids);
        let rpr = properties.and_then(|ppr| ppr.child("rPr"));
        let mut mark = props::run(rpr, &self.ids);
        let (owner, join) = self.paragraph_mark(rpr);
        mark.revision = owner;
        // Count runs known to emit an inline. A host or the first note
        // paragraph often contains just text and a separate citation run.
        // Missing reference targets contribute nothing.
        let runs = node
            .children_named("r")
            .filter(|run| {
                run.elements().any(|child| match child.name() {
                    "t" => child.has_text(),
                    "footnoteRef" | "endnoteRef" => true,
                    "footnoteReference" | "endnoteReference" => {
                        self.note_reference(child).is_some()
                    },
                    _ => false,
                })
            })
            .count();
        let mut inlines = Vec::with_capacity(runs);
        self.inlines(node, context, location, &mut inlines)?;
        Ok((
            Paragraph {
                props,
                mark,
                inlines,
            },
            join,
        ))
    }

    fn note_reference(&self, child: Node<'_>) -> Option<(NoteKind, usize)> {
        let (kind, map) = match child.name() {
            "footnoteReference" => (NoteKind::Footnote, &self.footnotes),
            "endnoteReference" => (NoteKind::Endnote, &self.endnotes),
            _ => return None,
        };
        let id = child.attr("id")?.parse::<i64>().ok()?;
        Some((kind, *map.get(&id)?))
    }

    /// The inline content of a paragraph or inline container.
    fn inlines(
        &mut self,
        parent: Node<'_>,
        context: Context<'_>,
        location: Place,
        inlines: &mut Vec<Inline>,
    ) -> Result<()> {
        for node in parent.elements() {
            match node.name() {
                "r" => self.run(node, context, location, inlines)?,
                "hyperlink" => {
                    if node.attr("tooltip").is_some_and(|text| !text.is_empty()) {
                        self.ids
                            .unread
                            .note(Aspect::CharacterFormatting, "link tooltips");
                    }
                    let code = match (
                        node.attr("r:id")
                            .and_then(|id| self.relationship(context.part, id)),
                        node.attr("anchor"),
                    ) {
                        (Some((target, _)), _) => {
                            Some(format!("HYPERLINK \"{}\"", target.replace('"', "\\\"")))
                        },
                        (None, Some(anchor)) => Some(format!("HYPERLINK \\l \"{anchor}\"")),
                        (None, None) => None,
                    };
                    match code {
                        Some(code) => {
                            self.field(code, node, context, location, inlines)?;
                        },
                        None => self.inlines(node, context, location, inlines)?,
                    }
                },
                "fldSimple" => {
                    let code = node.attr("instr").unwrap_or_default().to_owned();
                    self.field(code, node, context, location, inlines)?;
                },
                "ins" | "moveTo" | "del" | "moveFrom" => {
                    let revision = revisions::revision(node);
                    if let (Some(outer), Some(inner)) = (context.revision, revision.as_ref())
                        && outer.kind != inner.kind
                    {
                        self.overlapping_edits();
                        continue;
                    }
                    if node.name().starts_with("move") {
                        self.loss_once(
                            Aspect::TrackedChanges,
                            location,
                            Cause::Approximated,
                            false,
                        )?;
                    }
                    let inner = Context {
                        revision: if context.deleted() {
                            context.revision
                        } else {
                            revision.as_ref()
                        },
                        ..context
                    };
                    self.inlines(node, inner, location, inlines)?;
                },
                "smartTag" | "customXml" | "dir" | "bdo" => {
                    self.inlines(node, context, location, inlines)?;
                },
                "sdt" => {
                    self.content_control(context)?;
                    if let Some(content) = node.child("sdtContent") {
                        self.inlines(content, context, location, inlines)?;
                    }
                },
                "AlternateContent" => {
                    if let Some(choice) = node.child("Choice").or_else(|| node.child("Fallback")) {
                        self.inlines(choice, context, location, inlines)?;
                    }
                },
                "permStart" => self.ids.unread.element(Aspect::ContentControls, node),
                "bookmarkStart" => {
                    if let (Some(id), Some(name)) = (
                        node.attr("id").and_then(|id| id.parse().ok()),
                        node.attr("name"),
                    ) {
                        inlines.push(Inline::BookmarkStart {
                            id,
                            name: name.to_owned(),
                        });
                    }
                },
                "bookmarkEnd" => {
                    if let Some(id) = node.attr("id").and_then(|id| id.parse().ok()) {
                        inlines.push(Inline::BookmarkEnd { id });
                    }
                },
                "commentRangeStart" | "commentRangeEnd" => {
                    if let Some(&index) = node
                        .attr("id")
                        .and_then(|id| id.parse::<i64>().ok())
                        .and_then(|id| self.comments.get(&id))
                    {
                        inlines.push(if node.name() == "commentRangeStart" {
                            Inline::CommentStart { index }
                        } else {
                            Inline::CommentEnd { index }
                        });
                    }
                },
                "oMath" | "oMathPara" => {
                    self.math(node, context, location, inlines)?;
                },
                _ => {},
            }
        }
        Ok(())
    }

    /// A field around the result content of `node`.
    fn field(
        &mut self,
        code: String,
        node: Node<'_>,
        context: Context<'_>,
        location: Place,
        inlines: &mut Vec<Inline>,
    ) -> Result<()> {
        let props = RunProps {
            revision: context.revision.cloned(),
            ..RunProps::default()
        };
        inlines.push(Inline::FieldBegin(props.clone()));
        inlines.push(Inline::FieldCode {
            code,
            props: props.clone(),
        });
        inlines.push(Inline::FieldSeparator(props.clone()));
        self.inlines(node, context, location, inlines)?;
        inlines.push(Inline::FieldEnd(props));
        Ok(())
    }

    /// Office Math is lowered to the neutral LaTeX equation representation.
    fn math(
        &mut self,
        node: Node<'_>,
        context: Context<'_>,
        location: Place,
        inlines: &mut Vec<Inline>,
    ) -> Result<()> {
        let props = RunProps {
            revision: context.revision.cloned(),
            ..Default::default()
        };
        #[cfg(feature = "equation")]
        {
            let source = node.find("oMath").unwrap_or(node).xml_fragment();
            if let Ok(latex) = litchi_equation::omml_to_latex(&source, &self.equation_limits) {
                inlines.push(Inline::Equation { latex, props });
                return Ok(());
            }
        }
        let mut text = String::new();
        collect_math_text(node, &mut text);
        self.recorder
            .degraded(Aspect::Equations, location, Cause::Flattened)?;
        if !text.is_empty() {
            inlines.push(Inline::Text { text, props });
        }
        Ok(())
    }

    fn run(
        &mut self,
        node: Node<'_>,
        context: Context<'_>,
        location: Place,
        inlines: &mut Vec<Inline>,
    ) -> Result<()> {
        let mut props = props::run(node.child("rPr"), &self.ids);
        props.revision = context.revision.cloned();
        self.run_content(node, props, context, location, inlines)
    }

    fn run_content(
        &mut self,
        node: Node<'_>,
        mut props: RunProps,
        context: Context<'_>,
        location: Place,
        inlines: &mut Vec<Inline>,
    ) -> Result<()> {
        // A usual run has one text child after its properties. Move the
        // resolved formatting into the last content item, cloning only for
        // earlier siblings that share the same formatting.
        let mut content = node
            .elements()
            .filter(|child| child.name() != "rPr")
            .peekable();
        while let Some(child) = content.next() {
            let props = if content.peek().is_some() {
                props.clone()
            } else {
                std::mem::take(&mut props)
            };
            match child.name() {
                "delText" | "delInstrText" if !context.deleted() => self.accepted_deletion(),
                "t" | "delText" => {
                    let text = child.text();
                    if !text.is_empty() {
                        inlines.push(Inline::Text { text, props });
                    }
                },
                "instrText" | "delInstrText" => inlines.push(Inline::FieldCode {
                    code: child.text(),
                    props,
                }),
                "fldChar" => match child.attr("fldCharType") {
                    Some("begin") => {
                        self.ids.unread.all(Aspect::ContentControls, child);
                        inlines.push(Inline::FieldBegin(props));
                    },
                    Some("separate") => inlines.push(Inline::FieldSeparator(props)),
                    Some("end") => inlines.push(Inline::FieldEnd(props)),
                    _ => {},
                },
                "tab" | "ptab" => inlines.push(Inline::Tab(props)),
                "br" => {
                    let kind = match child.attr("type") {
                        Some("page") => BreakKind::Page,
                        Some("column") => BreakKind::Column,
                        _ => BreakKind::Line,
                    };
                    inlines.push(Inline::Break { kind, props });
                },
                "cr" => inlines.push(Inline::Break {
                    kind: BreakKind::Line,
                    props,
                }),
                "noBreakHyphen" => inlines.push(Inline::NoBreakHyphen(props)),
                "softHyphen" => inlines.push(Inline::SoftHyphen(props)),
                "sym" => {
                    if let Some(character) = child
                        .attr("char")
                        .and_then(|code| u16::from_str_radix(code, 16).ok())
                    {
                        inlines.push(Inline::Symbol {
                            font: child.attr("font").unwrap_or("Symbol").to_owned(),
                            character,
                            props,
                        });
                    }
                },
                "footnoteReference" | "endnoteReference" => {
                    if let Some((kind, index)) = self.note_reference(child) {
                        if matches!(child.attr("customMarkFollows"), Some("1" | "true" | "on")) {
                            self.ids
                                .unread
                                .note(Aspect::CharacterFormatting, "custom note mark");
                        }
                        inlines.push(Inline::NoteReference { kind, index, props });
                    } else if matches!(context.story, StoryKind::Header | StoryKind::Footer) {
                        self.recorder.dropped(
                            Aspect::FootnotesEndnotes,
                            location,
                            Cause::Unreadable,
                        )?;
                    }
                },
                "footnoteRef" => inlines.push(Inline::NoteMark {
                    kind: NoteKind::Footnote,
                    props,
                }),
                "endnoteRef" => inlines.push(Inline::NoteMark {
                    kind: NoteKind::Endnote,
                    props,
                }),
                "commentReference" => {
                    if let Some(&index) = child
                        .attr("id")
                        .and_then(|id| id.parse::<i64>().ok())
                        .and_then(|id| self.comments.get(&id))
                    {
                        inlines.push(Inline::CommentReference { index, props });
                    }
                },
                "drawing" => self.drawing(child, &props, context, location, inlines)?,
                "pict" | "object" => {
                    self.legacy_picture(child, &props, context, location, inlines)?
                },
                "AlternateContent" => {
                    if let Some(choice) = child.child("Choice").or_else(|| child.child("Fallback"))
                    {
                        self.run_content(choice, props, context, location, inlines)?;
                    }
                },
                _ => {},
            }
        }
        Ok(())
    }

    /// The model image index of an image part.
    fn image(&mut self, part: &str, id: &str) -> Option<usize> {
        let (target, external) = self.relationship(part, id)?;
        if external {
            return None;
        }
        if let Some(index) = self.images.get(&target) {
            return *index;
        }
        let index = self.part_bytes(&target).map(|bytes| {
            let mut kind = sniff(bytes);
            if kind == ImageKind::Other && target.to_ascii_lowercase().ends_with(".pict") {
                kind = ImageKind::Pict;
            }
            let bytes = match self.image_mode {
                Images::Owned => bytes.to_vec(),
                #[cfg(feature = "equation")]
                Images::Inspect => Vec::new(),
            };
            self.model.images.push(ImageData { bytes, kind });
            self.model.images.len() - 1
        });
        self.images.insert(target, index);
        index
    }

    fn drawing(
        &mut self,
        node: Node<'_>,
        props: &RunProps,
        context: Context<'_>,
        location: Place,
        inlines: &mut Vec<Inline>,
    ) -> Result<()> {
        for frame in node.elements() {
            let anchored = frame.name() == "anchor";
            if !anchored && frame.name() != "inline" {
                continue;
            }
            let extent = frame.child("extent");
            let size = |name: &str| {
                extent
                    .and_then(|extent| extent.attr(name))
                    .and_then(|value| value.parse::<i64>().ok())
                    .unwrap_or(914_400)
            };
            let data = frame.find("graphicData");
            if let Some(textbox) = frame.find("txbxContent") {
                self.box_references(frame, location)?;
                inlines.push(Inline::TextBox {
                    text: textbox.text_except(&|node| self.removed(node)),
                    floating: anchored.then(|| anchor(frame)),
                    props: props.clone(),
                });
                continue;
            }
            let drawing = data.and_then(Node::picture_blip);
            let Some(embed) = drawing.and_then(|(blip, _)| blip.attr("r:embed")) else {
                let uri = data.and_then(|data| data.attr("uri")).unwrap_or_default();
                let category = if uri.ends_with("/chart") {
                    Aspect::Charts
                } else if uri.ends_with("/diagram") {
                    Aspect::Diagrams
                } else {
                    Aspect::Shapes
                };
                self.recorder
                    .dropped(category, location, Cause::NotSupported)?;
                continue;
            };
            let previous_images = self.model.images.len();
            let Some(image) = self.image(context.part, embed) else {
                self.recorder
                    .dropped(Aspect::Images, location, Cause::Unreadable)?;
                continue;
            };
            let title = frame
                .child("docPr")
                .and_then(|p| p.attr("title"))
                .filter(|s| !s.is_empty());
            if let Some(resources) = self.resources.as_deref_mut() {
                if image >= previous_images {
                    if let Some(title) = title {
                        resources.picture_titles.insert(image, title.to_owned());
                    }
                } else if title != resources.picture_titles.get(&image).map(String::as_str) {
                    self.recorder
                        .dropped(Aspect::Images, location, Cause::NotSupported)?;
                }
            } else if title.is_some() {
                self.recorder
                    .dropped(Aspect::Images, location, Cause::NotSupported)?;
            }
            let mut placement = image;
            let crop = match drawing.and_then(|(_, rect)| rect).map(Node::crop) {
                None => [0; 4],
                Some(Some(edges)) => edges,
                Some(None) => {
                    self.recorder
                        .degraded(Aspect::Images, location, Cause::Unreadable)?;
                    [0; 4]
                },
            };
            if let Some(resources) = self.resources.as_deref_mut() {
                placement = resources.picture_crops.place(
                    &mut self.model.images,
                    image,
                    previous_images,
                    crop,
                );
            } else if crop != [0; 4] {
                self.recorder
                    .degraded(Aspect::Images, location, Cause::NotSupported)?;
            }
            let floating = anchored.then(|| anchor(frame));
            inlines.push(Inline::Picture(Picture {
                image: placement,
                width: size("cx"),
                height: size("cy"),
                floating,
                description: frame
                    .child("docPr")
                    .and_then(|properties| properties.attr("descr"))
                    .filter(|text| !text.is_empty())
                    .map(str::to_owned),
                props: props.clone(),
            }));
        }
        Ok(())
    }

    /// A VML picture (`w:pict`, `w:object`): its image data, or a finding.
    fn legacy_picture(
        &mut self,
        node: Node<'_>,
        props: &RunProps,
        context: Context<'_>,
        location: Place,
        inlines: &mut Vec<Inline>,
    ) -> Result<()> {
        if node.find("txbxContent").is_some() {
            self.box_references(node, location)?;
        }
        if node.name() == "object" {
            self.recorder
                .degraded(Aspect::EmbeddedObjects, location, Cause::ReplacedByPicture)?;
        }
        let data = node.find("imagedata");
        let Some(id) = data.and_then(|data| data.attr("r:id")) else {
            self.recorder
                .dropped(Aspect::Shapes, location, Cause::NotSupported)?;
            return Ok(());
        };
        let previous = self.model.images.len();
        let Some(mut image) = self.image(context.part, id) else {
            self.recorder
                .dropped(Aspect::Images, location, Cause::Unreadable)?;
            return Ok(());
        };
        let crop = data.and_then(Node::vml_crop);
        if let Some(resources) = self.resources.as_deref_mut() {
            image = resources.picture_crops.place(
                &mut self.model.images,
                image,
                previous,
                crop.unwrap_or_default(),
            );
        }
        if crop.is_none() {
            self.recorder
                .degraded(Aspect::Images, location, Cause::Unreadable)?;
        } else if self.resources.is_none() && crop != Some([0; 4]) {
            self.recorder
                .degraded(Aspect::Images, location, Cause::NotSupported)?;
        }
        let (width, height) = node
            .find("shape")
            .and_then(|shape| shape.attr("style"))
            .map_or((914_400, 914_400), vml_size);
        inlines.push(Inline::Picture(Picture {
            image,
            width,
            height,
            floating: None,
            description: None,
            props: props.clone(),
        }));
        Ok(())
    }
}

/// Width and height in EMUs from a VML `style` (`width:72pt;height:36pt`).
fn vml_size(style: &str) -> (i64, i64) {
    let mut width = 914_400;
    let mut height = 914_400;
    for declaration in style.split(';') {
        let Some((key, value)) = declaration.split_once(':') else {
            continue;
        };
        let value = value.trim();
        let emu = if let Some(points) = value.strip_suffix("pt") {
            points
                .trim()
                .parse::<f64>()
                .ok()
                .map(|points| points * 12_700.0)
        } else if let Some(inches) = value.strip_suffix("in") {
            inches
                .trim()
                .parse::<f64>()
                .ok()
                .map(|inches| inches * 914_400.0)
        } else {
            None
        };
        if let Some(emu) = emu.filter(|emu| emu.is_finite() && *emu > 0.0 && *emu < 1e12) {
            #[allow(clippy::cast_possible_truncation, reason = "bounded above")]
            let emu = emu.round() as i64;
            match key.trim() {
                "width" => width = emu,
                "height" => height = emu,
                _ => {},
            }
        }
    }
    (width, height)
}

fn anchor(frame: Node<'_>) -> Floating {
    let offset = |name: &str| {
        frame
            .child(name)
            .and_then(|position| position.child("posOffset"))
            .and_then(|offset| offset.text().trim().parse::<i64>().ok())
            .unwrap_or(0)
    };
    let relative = |name: &str| {
        frame
            .child(name)
            .and_then(|position| position.attr("relativeFrom"))
            .unwrap_or_default()
            .to_owned()
    };
    let wrap = if frame.child("wrapNone").is_some() {
        Wrap::None
    } else if frame.child("wrapTopAndBottom").is_some() {
        Wrap::TopAndBottom
    } else if frame.child("wrapTight").is_some() {
        Wrap::Tight
    } else if frame.child("wrapThrough").is_some() {
        Wrap::Through
    } else {
        Wrap::Square
    };
    Floating {
        x: offset("positionH"),
        y: offset("positionV"),
        horizontal_from: match relative("positionH").as_str() {
            "page" => HorizontalFrom::Page,
            "margin" | "leftMargin" | "rightMargin" | "insideMargin" | "outsideMargin" => {
                HorizontalFrom::Margin
            },
            "character" => HorizontalFrom::Character,
            _ => HorizontalFrom::Column,
        },
        vertical_from: match relative("positionV").as_str() {
            "page" => VerticalFrom::Page,
            "margin" | "topMargin" | "bottomMargin" | "insideMargin" | "outsideMargin" => {
                VerticalFrom::Margin
            },
            "line" => VerticalFrom::Line,
            _ => VerticalFrom::Paragraph,
        },
        wrap,
        behind_text: matches!(frame.attr("behindDoc"), Some("1" | "true" | "on")),
    }
}

fn collect_math_text(node: Node<'_>, out: &mut String) {
    for child in node.elements() {
        if child.name() == "t" {
            out.push_str(&child.text());
        } else {
            collect_math_text(child, out);
        }
    }
}

/// The rows of a table, looking through row-level wrappers.
fn row_nodes(table: Node<'_>) -> Vec<Node<'_>> {
    let mut rows = Vec::new();
    for node in table.elements() {
        match node.name() {
            "tr" => rows.push(node),
            "sdt" => {
                if let Some(content) = node.child("sdtContent") {
                    rows.extend(row_nodes(content));
                }
            },
            "customXml" => rows.extend(row_nodes(node)),
            _ => {},
        }
    }
    rows
}

/// The cells of a row, looking through cell-level wrappers.
fn cell_nodes(row: Node<'_>) -> Vec<Node<'_>> {
    let mut cells = Vec::new();
    for node in row.elements() {
        match node.name() {
            "tc" => cells.push(node),
            "sdt" => {
                if let Some(content) = node.child("sdtContent") {
                    cells.extend(cell_nodes(content));
                }
            },
            "customXml" => cells.extend(cell_nodes(node)),
            _ => {},
        }
    }
    cells
}

fn level_text(text: &str) -> Vec<LevelText> {
    let mut parts = Vec::new();
    let mut literal = String::new();
    let mut characters = text.chars().peekable();
    while let Some(character) = characters.next() {
        if character == '%'
            && let Some(digit) = characters.peek().and_then(|next| next.to_digit(10))
            && (1..=9).contains(&digit)
        {
            characters.next();
            if !literal.is_empty() {
                parts.push(LevelText::Literal(std::mem::take(&mut literal)));
            }
            parts.push(LevelText::Level(u8::try_from(digit - 1).unwrap_or(0)));
            continue;
        }
        literal.push(character);
    }
    if !literal.is_empty() {
        parts.push(LevelText::Literal(literal));
    }
    parts
}

/// A minute-precision date from an `xsd:dateTime`.
fn parse_date(value: &str) -> Option<CommentDate> {
    let small = |range: std::ops::Range<usize>| value.get(range)?.parse::<u8>().ok();
    Some(CommentDate {
        year: value.get(0..4)?.parse().ok()?,
        month: small(5..7)?,
        day: small(8..10)?,
        hour: small(11..13).unwrap_or(0),
        minute: small(14..16).unwrap_or(0),
    })
}

/// Word's built-in style identity from a style name.
fn builtin_style(name: &str) -> Option<BuiltinStyle> {
    let lower = name.to_ascii_lowercase();
    match lower.as_str() {
        "normal" => Some(BuiltinStyle::Normal),
        "default paragraph font" => Some(BuiltinStyle::DefaultParagraphFont),
        "normal table" | "table normal" => Some(BuiltinStyle::TableNormal),
        "no list" => Some(BuiltinStyle::NoList),
        _ => lower
            .strip_prefix("heading ")
            .and_then(|level| level.parse::<u8>().ok())
            .filter(|level| (1..=9).contains(level))
            .map(BuiltinStyle::Heading),
    }
}

fn default_section(end: usize) -> Section {
    Section {
        end,
        props: Default::default(),
        headers: HeaderFooterSet::default(),
        footers: HeaderFooterSet::default(),
    }
}

/// The encoding of picture bytes, from their signature.
fn sniff(bytes: &[u8]) -> ImageKind {
    if bytes.starts_with(b"\x89PNG\r\n\x1a\n") {
        ImageKind::Png
    } else if bytes.starts_with(&[0xFF, 0xD8, 0xFF]) {
        ImageKind::Jpeg
    } else if bytes.starts_with(b"GIF87a") || bytes.starts_with(b"GIF89a") {
        ImageKind::Gif
    } else if bytes.starts_with(b"BM") {
        ImageKind::Bmp
    } else if bytes.starts_with(b"II*\0") || bytes.starts_with(b"MM\0*") {
        ImageKind::Tiff
    } else if bytes.starts_with(&[1, 0, 0, 0]) && bytes.get(40..44) == Some(b" EMF") {
        ImageKind::Emf
    } else if bytes.starts_with(&[0xD7, 0xCD, 0xC6, 0x9A])
        || matches!(bytes.get(..4), Some([1 | 2, 0, 9, 0]))
    {
        ImageKind::Wmf
    } else if String::from_utf8_lossy(&bytes[..bytes.len().min(1024)]).contains("<svg") {
        ImageKind::Svg
    } else {
        ImageKind::Other
    }
}
