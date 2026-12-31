//! Scene changes and their checked byte-splice plans.

mod attribute;
mod click;
mod connector;
mod labels;
pub use connector::Connector;
mod formatting;
pub(super) mod frame;
mod group;
mod request;
mod stack;
pub use request::Change;
mod fragment;
pub(crate) use fragment::{Fragment, Plan};
pub use frame::PictureSource;
pub(super) mod links;
mod merge;
mod page;
mod placeholders;
pub use page::{PageSettings, SlideContent};
mod table;
use formatting::{Formats, fresh_style_name};

use std::{collections::BTreeMap, ops::Range};

use litchi_core::{Error, Result};
use litchi_odf_common::drawing::{GraphicAttribute, style::properties_tag};

use super::markup::{Encoded, StartTag, encode, escape_attribute, open_tag, template};
use super::styles::TextPropertyUpdate;
use super::{Object, ObjectKind, Page, Paragraph, RunKind, Scene, Story};

/// Which object list of a page an [`ObjectRef`] indexes.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Scope {
    /// The slide's drawing objects.
    Page,
    /// The objects of the slide's notes page.
    Notes,
}

/// An object addressed by its page, list and position path (a top-level
/// position, then positions inside nested groups).
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct ObjectRef {
    /// Zero-based page position.
    pub page: usize,
    /// The page's object list.
    pub scope: Scope,
    /// Zero-based positions: the top-level object, then group members.
    pub path: Vec<usize>,
}

impl ObjectRef {
    /// A top-level object of a slide.
    #[must_use]
    pub fn new(page: usize, object: usize) -> Self {
        Self {
            page,
            scope: Scope::Page,
            path: vec![object],
        }
    }
}

/// The field elements [`Change::SetFieldText`] rewrites.
const TEXT_FIELDS: [&str; 16] = [
    "page-number",
    "page-count",
    "date",
    "time",
    "title",
    "subject",
    "description",
    "keywords",
    "initial-creator",
    "creator",
    "author-name",
    "creation-date",
    "creation-time",
    "modification-date",
    "modification-time",
    "file-name",
];

/// A story: an object's text, or one table cell's text.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct StoryRef {
    /// The object holding the story or the table.
    pub object: ObjectRef,
    /// A table cell as zero-based `(row, cell)` positions.
    pub cell: Option<(usize, usize)>,
}

impl StoryRef {
    /// An object's own story.
    #[must_use]
    pub fn object(object: ObjectRef) -> Self {
        Self { object, cell: None }
    }
}

/// An object attribute [`Change::SetAttribute`] writes.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Attribute {
    /// `draw:name`.
    Name,
    /// `presentation:class` of a text frame.
    Placeholder,
    /// `draw:z-index`, a nonnegative integer.
    ZIndex,
    /// `svg:x`, an ODF length.
    X,
    /// `svg:y`, an ODF length.
    Y,
    /// `svg:width`, an ODF length.
    Width,
    /// `svg:height`, an ODF length.
    Height,
    /// `draw:transform` that also states the position. It replaces `svg:x`
    /// and `svg:y`, which can follow the removal of a transform.
    Transform,
    /// `draw:mirror-horizontal` of a custom shape.
    MirrorHorizontal,
    /// `draw:mirror-vertical` of a custom shape.
    MirrorVertical,
}

/// A new text box for [`Change::InsertTextBox`].
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NewTextBox {
    /// `draw:name`.
    pub name: Option<String>,
    /// `svg:x`, `svg:y`, `svg:width` and `svg:height` as ODF lengths.
    pub geometry: [String; 4],
    /// The text; `\n` separates paragraphs.
    pub text: String,
}

/// A new blank page for [`Change::InsertPage`].
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct NewPage {
    /// `draw:name`; a unique `page<N>` name when absent.
    pub name: Option<String>,
    /// The page whose drawing-page style, master page and layout the new
    /// page copies; the preceding page (or the first) when absent.
    pub like: Option<usize>,
    /// The master page for a presentation without pages to copy from.
    pub master: Option<String>,
}

/// What clicking a shape does ([`Change::SetShapeClick`]).
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum ShapeAction {
    /// Open a URL (`presentation:action="show"`).
    Url(String),
    /// Go to the page with this `draw:name` (`show` with `#name`).
    Page(String),
    /// Go to the first page.
    FirstPage,
    /// Go to the last page.
    LastPage,
    /// Go to the next page.
    NextPage,
    /// Go to the previous page.
    PreviousPage,
    /// End the show.
    Stop,
}

fn invalid(message: impl Into<String>) -> Error {
    Error::InvalidFormat(message.into())
}

/// The refusal of a text set that would replace `element`, content that
/// is not text.
fn dropped(_element: &str) -> Error {
    unsupported(
        "an ODP text set would replace content that is not text: set the text of the runs \
         around it, or remove it first",
    )
}

fn unsupported(reason: &'static str) -> Error {
    Error::Refused(litchi_core::edit::Refusal::new(
        litchi_core::edit::RefusalKind::UnsupportedOperation,
        "odp.scene",
        reason,
    ))
}

fn missing(what: &str) -> Error {
    Error::InvalidFormat(format!("the ODP scene has no such {what}"))
}

struct Planner<'a> {
    source: Option<&'a crate::core::OwnedPackage>,
    comments: crate::annotation::Comments<'a>,
    roles: Option<Box<placeholders::Roles>>,
    xml: &'a str,
    scene: &'a Scene,
    edits: Vec<(Range<usize>, Fragment)>,
    /// Attribute changes per start tag: range, self-closing, changes.
    tags: BTreeMap<usize, (Range<usize>, Vec<(String, Option<String>)>)>,
    style_tags: litchi_odf_common::drawing::style::StyleTags,
    connector_ids: Option<std::collections::HashSet<String>>,
    /// New page names chosen in this plan.
    names: Vec<String>,
    /// Character formatting staged per formatted node.
    formats: Formats,
    links: std::collections::HashMap<usize, links::Edit<'a>>,
    drawings: Vec<&'a Change>,
    tables: Vec<&'a Change>,
}

/// Plan `changes` against `scene`, the index of `xml`.
#[cfg(test)]
pub(crate) fn plan(xml: &str, scene: &Scene, changes: &[Change]) -> Result<Plan> {
    plan_in(
        xml,
        scene,
        changes,
        None,
        &mut Vec::new(),
        &litchi_odf_common::XmlStreamLimits::owner_default_value(),
    )
}
pub(super) fn plan_in(
    xml: &str,
    scene: &Scene,
    changes: &[Change],
    source: Option<&crate::core::OwnedPackage>,
    unchanged: &mut Vec<usize>,
    annotation_limits: &litchi_odf_common::XmlStreamLimits,
) -> Result<Plan> {
    if scene.len != xml.len() {
        return Err(invalid("the ODP scene does not index this content"));
    }
    let mut planner = Planner {
        source,
        comments: crate::annotation::Comments::new(xml, annotation_limits),
        roles: None,
        xml,
        scene,
        edits: Vec::new(),
        tags: BTreeMap::new(),
        style_tags: Default::default(),
        connector_ids: None,
        names: Vec::new(),
        formats: Formats::default(),
        links: Default::default(),
        drawings: Vec::new(),
        tables: Vec::new(),
    };
    for change in changes {
        planner.change(change)?;
    }
    planner.finish_formats(changes, unchanged)?;
    planner.finish_links()?;
    let mut edits = planner.edits;
    let mut cursor = crate::attributes::Cursor::new(xml);
    for (_, (range, attributes)) in planner.tags {
        let raw = planner
            .style_tags
            .get(range.start)
            .unwrap_or(&xml[range.clone()]);
        let rewritten = if let [(key, Some(name))] = attributes.as_slice()
            && let Some(prefix) = key.strip_suffix(":style-name")
            && scene.prefixes.text.as_deref() == Some(prefix)
        {
            // The original paragraph or span can spell its text style
            // with a locally bound alias, just like a formatted link.
            let mut scope = cursor.before(range.start)?;
            scope.enter(raw);
            let mut tag = raw.to_owned();
            scope.set(
                &mut tag,
                litchi_odf_common::namespace::TEXTNS,
                prefix,
                "style-name",
                Some(name),
            );
            tag
        } else {
            StartTag::parse(raw)?.write(&attributes, raw.ends_with("/>"), false)
        };
        if rewritten != raw {
            // Self-closing shapes and presentation settings are complete elements.
            let fragment = if raw.ends_with("/>") {
                Fragment::Markup(rewritten)
            } else {
                Fragment::StartTag(rewritten)
            };
            edits.push((range, fragment));
        }
    }
    // Insertions at one position keep their call order; a stable sort on
    // the start keeps it.
    edits.sort_by_key(|(range, _)| (range.start, range.end));
    let mut merged: Vec<(Range<usize>, Fragment)> = Vec::with_capacity(edits.len());
    for (range, fragment) in edits {
        if let Some((last, last_fragment)) = merged.last_mut() {
            let both_insertions =
                last.start == last.end && range.start == range.end && last.start == range.start;
            if both_insertions {
                if matches!(last_fragment, Fragment::Relocated(_))
                    || matches!(fragment, Fragment::Relocated(_))
                {
                    return Err(invalid("two ODP scene changes insert at the same position"));
                }
                if let Fragment::Markup(markup) = last_fragment {
                    markup.push_str(fragment.bytes(xml));
                    continue;
                }
                let joined = format!("{}{}", last_fragment.bytes(xml), fragment.bytes(xml));
                *last_fragment = Fragment::Markup(joined);
                continue;
            }
            if range.start < last.end {
                return Err(invalid("two ODP scene changes touch the same markup"));
            }
        }
        merged.push((range, fragment));
    }
    Ok(Plan { edits: merged })
}

impl<'a> Planner<'a> {
    fn prefix(&self, prefix: Option<&'a String>, _namespace: &str) -> Result<&'a str> {
        prefix
            .map(String::as_str)
            .ok_or_else(|| unsupported("the ODP content root does not bind the namespace"))
    }

    fn text_prefix(&self) -> Result<&'a str> {
        self.prefix(self.scene.prefixes.text.as_ref(), "text")
    }

    // A paragraph or span is already known to be a text element.
    // Its own prefix stays valid even when the root prefix is masked.
    fn inline_prefix(&self, tag: &Range<usize>) -> Result<&'a str> {
        let root = self.text_prefix()?;
        Ok(self.xml[tag.clone()]
            .get(1..)
            .and_then(|raw| raw.split_ascii_whitespace().next())
            .and_then(|name| name.split_once(':'))
            .map_or(root, |(prefix, _)| prefix))
    }

    fn page(&self, page: usize) -> Result<&'a Page> {
        self.scene.pages.get(page).ok_or_else(|| missing("page"))
    }

    fn object(&self, object: &ObjectRef) -> Result<&'a Object> {
        self.scene.object(object).ok_or_else(|| missing("object"))
    }

    fn story(&self, story: &StoryRef) -> Result<&'a Story> {
        self.scene.story(story).ok_or_else(|| missing("text story"))
    }

    fn paragraph(&self, story: &StoryRef, paragraph: usize) -> Result<&'a Paragraph> {
        self.story(story)?
            .paragraphs
            .get(paragraph)
            .ok_or_else(|| missing("paragraph"))
    }

    fn push(&mut self, range: Range<usize>, fragment: Fragment) {
        self.edits.push((range, fragment));
    }

    fn root_tag(&self) -> Result<StartTag<'_>> {
        let start = self
            .xml
            .find('<')
            .ok_or_else(|| invalid("ODP content has no root element"))?;
        let mut cursor = start;
        // Skip the declaration and comments to the root start tag.
        while self.xml[cursor..].starts_with("<?") || self.xml[cursor..].starts_with("<!") {
            let end = self.xml[cursor..]
                .find('>')
                .ok_or_else(|| invalid("ODP content prologue is malformed"))?;
            cursor += end + 1;
            cursor += self.xml[cursor..]
                .find('<')
                .ok_or_else(|| invalid("ODP content has no root element"))?;
        }
        let end = self.xml[cursor..]
            .find('>')
            .ok_or_else(|| invalid("ODP content root is malformed"))?;
        StartTag::parse(&self.xml[cursor..=cursor + end])
    }

    fn insert_line_break(&mut self, story: &StoryRef, paragraph: usize) -> Result<()> {
        let prefix = self.text_prefix()?;
        let paragraph = self.paragraph(story, paragraph)?;
        let markup = format!("<{prefix}:line-break/>");
        match super::parts::line_break_insertion(paragraph) {
            Some(offset) => self.push(offset..offset, Fragment::Markup(markup)),
            None => {
                let raw = &self.xml[paragraph.start_tag.clone()];
                let open = open_tag(raw)?;
                let qname = paragraph_qname(raw)?;
                self.push(
                    paragraph.range.clone(),
                    Fragment::Markup(format!("{open}{markup}</{qname}>")),
                );
            },
        }
        Ok(())
    }

    /// The paragraphs of `text` (one per line) in the style of `story`'s
    /// first paragraph, its list wrappers included.
    fn story_markup(
        &self,
        story: &Story,
        text: &str,
        paragraph_style: Option<&str>,
        run_style: Option<&str>,
    ) -> Result<String> {
        let prefix = self.text_prefix()?;
        let (wrappers, start, end) = match story.paragraphs.first() {
            Some(first) => (
                first.wrappers.as_slice(),
                template(&self.xml[first.start_tag.clone()])?,
                paragraph_qname(&self.xml[first.start_tag.clone()])?,
            ),
            None => {
                let style = paragraph_style.map_or_else(String::new, |name| {
                    format!(r#" {prefix}:style-name="{name}""#)
                });
                (
                    &[][..],
                    format!("<{prefix}:p{style}>"),
                    format!("{prefix}:p"),
                )
            },
        };
        let span = run_style.map(|name| {
            let name = escape_attribute(name);
            format!(r#"<{prefix}:span {prefix}:style-name="{name}">"#)
        });
        let mut out = String::with_capacity(text.len() + 64);
        let (outer, inner) = match wrappers.split_first() {
            Some((outer, inner)) => (Some(outer), inner),
            None => (None, &[][..]),
        };
        if let Some(outer) = outer {
            out.push_str(&template(&self.xml[outer.start_tag.clone()])?);
        }
        for line in text.split('\n') {
            for wrapper in inner {
                out.push_str(&template(&self.xml[wrapper.start_tag.clone()])?);
            }
            out.push_str(&start);
            if let Some(span) = &span {
                out.push_str(span);
            }
            super::markup::append_text(&mut out, prefix, line)?;
            if span.is_some() {
                out.push_str("</");
                out.push_str(prefix);
                out.push_str(":span>");
            }
            out.push_str("</");
            out.push_str(&end);
            out.push('>');
            for wrapper in inner.iter().rev() {
                out.push_str("</");
                out.push_str(&wrapper.qname);
                out.push('>');
            }
        }
        if let Some(outer) = outer {
            out.push_str("</");
            out.push_str(&outer.qname);
            out.push('>');
        }
        Ok(out)
    }

    fn set_story_text(&mut self, reference: &StoryRef, text: &str) -> Result<()> {
        let story = self.story(reference)?;
        if story.text() == text {
            return Ok(());
        }
        if !text.is_empty() && reference.cell.is_none() {
            self.activate_placeholder(reference)?;
        }
        if let Some(paragraph) = story.paragraphs.iter().find(|p| !p.objects.is_empty()) {
            return Err(dropped(&paragraph.objects[0].1));
        }
        // PowerPoint often puts the character formatting solely on a span.
        // Carry its style, without copying the span's identity or a link.
        let run_style = if reference.cell.is_none() && reference.object.scope == Scope::Page {
            story.first_run_style()
        } else {
            None
        };
        let markup = self.story_markup(story, text, None, run_style)?;
        if let Some(empty) = &story.empty {
            return self.expand(empty.clone(), &markup);
        }
        if !story.replaceable {
            return Err(unsupported(
                "this ODP text story holds content other than paragraphs and lists",
            ));
        }
        self.push(story.range.clone(), Fragment::Markup(markup));
        Ok(())
    }

    fn set_paragraph_text(&mut self, story: &StoryRef, index: usize, text: &str) -> Result<()> {
        let paragraph = self.paragraph(story, index)?;
        if paragraph.text == text {
            return Ok(());
        }
        if let Some((_, name)) = paragraph.objects.first() {
            return Err(dropped(name));
        }
        let prefix = self.inline_prefix(&paragraph.start_tag)?;
        let encoded = encode(prefix, text)?;
        self.replace_content(
            paragraph.range.clone(),
            paragraph.start_tag.clone(),
            paragraph.content.clone(),
            paragraph.empty,
            &encoded,
        )
    }

    /// Replace the content of an element (a paragraph or a span) with
    /// encoded text: a character-data splice when possible, else the whole
    /// element.
    fn replace_content(
        &mut self,
        range: Range<usize>,
        start_tag: Range<usize>,
        content: Range<usize>,
        empty: bool,
        encoded: &Encoded,
    ) -> Result<()> {
        if !empty && encoded.plain {
            let fragment = if encoded.markup.is_empty() {
                Fragment::Delete
            } else if encoded.markup.trim().is_empty() {
                return self.replace_element(range, start_tag, encoded);
            } else {
                Fragment::Text(encoded.markup.clone())
            };
            if content.is_empty() && fragment == Fragment::Delete {
                return Ok(());
            }
            self.push(content, fragment);
            return Ok(());
        }
        self.replace_element(range, start_tag, encoded)
    }

    fn replace_element(
        &mut self,
        range: Range<usize>,
        start_tag: Range<usize>,
        encoded: &Encoded,
    ) -> Result<()> {
        let raw = &self.xml[start_tag];
        let name = StartTag::parse(raw)?.name.to_owned();
        let mut markup = open_tag(raw)?;
        markup.push_str(&encoded.markup);
        markup.push_str("</");
        markup.push_str(&name);
        markup.push('>');
        self.push(range, Fragment::Markup(markup));
        Ok(())
    }

    fn set_run_text(
        &mut self,
        story: &StoryRef,
        index: usize,
        run: usize,
        text: &'a str,
    ) -> Result<()> {
        let paragraph = self.paragraph(story, index)?;
        let selected = paragraph.runs.get(run).ok_or_else(|| missing("run"))?;
        if selected.text == text {
            return Ok(());
        }
        if selected.kind == RunKind::Link {
            self.link_edit(selected)?.replacement = Some(text);
            return Ok(());
        }
        let content = &selected.content;
        if let Some((_, name)) = paragraph
            .objects
            .iter()
            .find(|(start, _)| content.contains(start))
        {
            return Err(dropped(name));
        }
        let tag = if selected.kind == RunKind::Text {
            &paragraph.start_tag
        } else {
            &selected.start_tag
        };
        let prefix = self.inline_prefix(tag)?;
        let encoded = encode(prefix, text)?;
        match selected.kind {
            RunKind::Link => unreachable!(),
            RunKind::Span => {
                let tag_end = if selected.content.start > selected.range.start {
                    selected.content.start
                } else {
                    selected.range.end
                };
                let empty = selected.content.start == selected.range.end;
                self.replace_content(
                    selected.range.clone(),
                    selected.range.start..tag_end,
                    selected.content.clone(),
                    empty,
                    &encoded,
                )
            },
            RunKind::Text => {
                if encoded.plain && !encoded.markup.trim().is_empty() {
                    self.push(selected.range.clone(), Fragment::Text(encoded.markup));
                    return Ok(());
                }
                if encoded.markup.is_empty() {
                    self.push(selected.range.clone(), Fragment::Delete);
                    return Ok(());
                }
                // Rebuild the paragraph around the run.
                let raw = &self.xml[paragraph.start_tag.clone()];
                let name = StartTag::parse(raw)?.name.to_owned();
                let mut markup = open_tag(raw)?;
                markup.push_str(&self.xml[paragraph.content.start..selected.range.start]);
                markup.push_str(&encoded.markup);
                markup.push_str(&self.xml[selected.range.end..paragraph.content.end]);
                markup.push_str("</");
                markup.push_str(&name);
                markup.push('>');
                self.push(paragraph.range.clone(), Fragment::Markup(markup));
                Ok(())
            },
            RunKind::Field => Err(unsupported("ODP field runs are computed and cannot be set")),
        }
    }

    fn set_field_text(
        &mut self,
        story: &StoryRef,
        index: usize,
        run: usize,
        text: &str,
    ) -> Result<()> {
        let paragraph = self.paragraph(story, index)?;
        let selected = paragraph.runs.get(run).ok_or_else(|| missing("run"))?;
        if selected.kind != RunKind::Field {
            return Err(invalid("the ODP run is not a field"));
        }
        // A formatted field is the field element inside its span.
        let (element, content) = match &selected.wrapped {
            Some(super::WrappedInline::Field { range, content }) => {
                (range.clone(), content.clone())
            },
            _ => (selected.range.clone(), selected.content.clone()),
        };
        let tag_end = if content.start > element.start {
            content.start
        } else {
            element.end
        };
        let name = StartTag::parse(&self.xml[element.start..tag_end])?.name;
        let local = name.rsplit(':').next().unwrap_or(name);
        if !TEXT_FIELDS.contains(&local) {
            return Err(unsupported(
                "this ODP field run holds no displayed text to refresh",
            ));
        }
        if selected.text == text {
            return Ok(());
        }
        let range = element;
        let empty = content.start == range.end;
        let prefix = self.text_prefix()?;
        let encoded = encode(prefix, text)?;
        self.replace_content(
            range.clone(),
            range.start..tag_end,
            content,
            empty,
            &encoded,
        )
    }

    fn insert_paragraph(&mut self, reference: &StoryRef, index: usize, text: &str) -> Result<()> {
        let story = self.story(reference)?;
        let prefix = self.text_prefix()?;
        let content = encode(prefix, text)?.markup;
        if index > story.paragraphs.len() {
            return Err(invalid("the ODP paragraph position is outside the story"));
        }
        let Some(neighbour) = story
            .paragraphs
            .get(index.saturating_sub(1))
            .or_else(|| story.paragraphs.first())
        else {
            let markup = format!("<{prefix}:p>{content}</{prefix}:p>");
            if let Some(empty) = &story.empty {
                return self.expand(empty.clone(), &markup);
            }
            if story.insertion == usize::MAX {
                return Err(unsupported("this ODP text story has no insertion point"));
            }
            self.push(story.insertion..story.insertion, Fragment::Markup(markup));
            return Ok(());
        };
        let after = index > 0;
        let p_start = template(&self.xml[neighbour.start_tag.clone()])?;
        let p_name = paragraph_qname(&self.xml[neighbour.start_tag.clone()])?;
        let mut markup = String::new();
        let item = neighbour
            .wrappers
            .iter()
            .rev()
            .find(|wrapper| wrapper.item)
            .zip(neighbour.item.clone());
        let at = match item {
            Some((wrapper, range)) => {
                markup.push_str(&template(&self.xml[wrapper.start_tag.clone()])?);
                markup.push_str(&p_start);
                markup.push_str(&content);
                markup.push_str(&format!("</{p_name}></{}>", wrapper.qname));
                if after { range.end } else { range.start }
            },
            None => {
                markup.push_str(&p_start);
                markup.push_str(&content);
                markup.push_str(&format!("</{p_name}>"));
                if after {
                    neighbour.range.end
                } else {
                    neighbour.range.start
                }
            },
        };
        self.push(at..at, Fragment::Markup(markup));
        Ok(())
    }

    /// Replace a self-closing element with its open form holding `content`.
    fn expand(&mut self, element: Range<usize>, content: &str) -> Result<()> {
        let raw = &self.xml[element.clone()];
        let name = StartTag::parse(raw)?.name.to_owned();
        let mut markup = open_tag(raw)?;
        markup.push_str(content);
        markup.push_str("</");
        markup.push_str(&name);
        markup.push('>');
        self.push(element, Fragment::Markup(markup));
        Ok(())
    }

    fn tag(&mut self, range: &Range<usize>, key: String, value: Option<String>) {
        let entry = self
            .tags
            .entry(range.start)
            .or_insert_with(|| (range.clone(), Vec::new()));
        if let Some(existing) = entry.1.iter_mut().find(|(name, _)| *name == key) {
            existing.1 = value;
        } else {
            entry.1.push((key, value));
        }
    }

    fn set_page_name(&mut self, index: usize, name: &str) -> Result<()> {
        let page = self.page(index)?;
        if page.name.as_deref() == Some(name) {
            return Ok(());
        }
        if name.is_empty() {
            return Err(invalid("an ODP page name cannot be empty"));
        }
        if self
            .scene
            .pages
            .iter()
            .enumerate()
            .any(|(other, page)| other != index && page.name.as_deref() == Some(name))
            || self.names.iter().any(|taken| taken == name)
        {
            return Err(invalid("another ODP page already has this name"));
        }
        if let Some(old) = &page.name
            && referenced(self.xml, old, &page.start_tag)
        {
            return Err(unsupported(
                "the ODP page name is referenced by links or custom shows",
            ));
        }
        let prefix = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
        let range = page.start_tag.clone();
        self.names.push(name.to_owned());
        self.tag(&range, format!("{prefix}:name"), Some(name.to_owned()));
        Ok(())
    }

    fn unique_page_name(&self) -> String {
        let mut number = self.scene.pages.len() + 1;
        loop {
            let name = format!("page{number}");
            if !self
                .scene
                .pages
                .iter()
                .any(|page| page.name.as_deref() == Some(name.as_str()))
                && !self.names.contains(&name)
            {
                return name;
            }
            number += 1;
        }
    }

    fn insert_page(
        &mut self,
        index: usize,
        page: &NewPage,
        content: Option<&SlideContent>,
    ) -> Result<()> {
        let count = self.scene.pages.len();
        if index > count {
            return Err(invalid("the ODP page position is outside the presentation"));
        }
        let like = page
            .like
            .unwrap_or_else(|| index.saturating_sub(1).min(count.saturating_sub(1)));
        let model = self.scene.pages.get(like);
        let master = match (page.master.as_deref(), model) {
            (Some(master), _) => master,
            (None, Some(model)) => model
                .master_page
                .as_deref()
                .ok_or_else(|| unsupported("the model ODP page names no master page"))?,
            (None, None) => {
                return Err(unsupported(
                    "a new ODP page needs a master page or an existing page to copy from",
                ));
            },
        };
        let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
        let name = match &page.name {
            Some(name) => {
                if self
                    .scene
                    .pages
                    .iter()
                    .any(|page| page.name.as_deref() == Some(name))
                    || self.names.iter().any(|taken| taken == name)
                {
                    return Err(invalid("another ODP page already has this name"));
                }
                name.clone()
            },
            None => self.unique_page_name(),
        };
        let mut markup = format!("<{draw}:page {draw}:name=\"{}\"", escape_attribute(&name));
        if let Some(style) = model.and_then(|model| model.style_name.as_ref()) {
            markup.push_str(&format!(
                " {draw}:style-name=\"{}\"",
                escape_attribute(style)
            ));
        }
        markup.push_str(&format!(
            " {draw}:master-page-name=\"{}\"",
            escape_attribute(master)
        ));
        let layout = content
            .and_then(|c| c.layout.as_deref())
            .or_else(|| model.and_then(Page::layout))
            .filter(|s| !s.is_empty());
        if content.is_some() || layout.is_some() {
            let presentation = self.bind_presentation(&mut markup);
            if let Some(layout) = layout {
                markup.push_str(&format!(
                    r#" {presentation}:presentation-page-layout-name="{}""#,
                    escape_attribute(layout)
                ));
            }
        }
        if let Some(content) = content {
            self.prepare_roles(
                master,
                layout,
                [
                    content.title.is_some(),
                    content.text.is_some(),
                    content.notes.is_some(),
                ],
            )?;
            self.slide_body(&mut markup, content, draw)?;
        } else {
            markup.push_str("/>");
        }
        self.names.push(name);
        let at = match self.scene.pages.get(index) {
            Some(next) => next.range.start,
            None => match self.scene.pages.last() {
                Some(last) => last.range.end,
                None => self
                    .scene
                    .body_end
                    .ok_or_else(|| unsupported("the ODP content has no presentation body"))?,
            },
        };
        self.push(at..at, Fragment::Markup(markup));
        Ok(())
    }

    fn check_page_removable(&self, page: &Page) -> Result<()> {
        if let Some(name) = &page.name
            && referenced(self.xml, name, &page.start_tag)
        {
            return Err(unsupported(
                "the ODP page is referenced by links or custom shows",
            ));
        }
        Ok(())
    }

    fn remove_page(&mut self, index: usize) -> Result<()> {
        let page = self.page(index)?;
        if self.scene.pages.len() == 1 {
            return Err(invalid("the last ODP page cannot be removed"));
        }
        self.check_page_removable(page)?;
        self.push(page.range.clone(), Fragment::Delete);
        Ok(())
    }

    fn move_page(&mut self, index: usize, to: usize) -> Result<()> {
        let page = self.page(index)?;
        let count = self.scene.pages.len();
        if to >= count {
            return Err(invalid("the ODP page position is outside the presentation"));
        }
        if to == index {
            return Ok(());
        }
        let at = if to > index {
            self.scene.pages[to].range.end
        } else {
            self.scene.pages[to].range.start
        };
        self.push(page.range.clone(), Fragment::Delete);
        self.push(at..at, Fragment::Relocated(page.range.clone()));
        Ok(())
    }

    fn swap_pages(&mut self, first: usize, second: usize) -> Result<()> {
        let left = self.page(first)?.range.clone();
        let right = self.page(second)?.range.clone();
        if first == second {
            return Ok(());
        }
        self.push(left.clone(), Fragment::Relocated(right.clone()));
        self.push(right, Fragment::Relocated(left));
        Ok(())
    }
}

fn paragraph_qname(raw: &str) -> Result<String> {
    Ok(StartTag::parse(raw)?.name.to_owned())
}

/// Whether `token` occurs in `xml` as a whole token (bounded by quotes,
/// `#`, commas or spaces) outside `own`, the start tag that defines it.
fn referenced(xml: &str, token: &str, own: &Range<usize>) -> bool {
    if token.is_empty() {
        return false;
    }
    let escaped = escape_attribute(token);
    let boundary =
        |byte: Option<u8>| matches!(byte, None | Some(b'"' | b'\'' | b'#' | b',' | b' '));
    let bytes = xml.as_bytes();
    let mut from = 0;
    while let Some(found) = xml[from..].find(escaped.as_str()) {
        let start = from + found;
        let end = start + escaped.len();
        from = start + 1;
        if own.contains(&start) {
            continue;
        }
        let before = start.checked_sub(1).map(|index| bytes[index]);
        let after = bytes.get(end).copied();
        if boundary(before) && boundary(after) && matches!(before, Some(b'"' | b'#' | b',' | b' '))
        {
            return true;
        }
    }
    false
}

impl Scene {
    /// Whether an explicit slide-show value is valid in this presentation.
    #[must_use]
    pub fn valid_show_value(&self, key: super::ShowAttribute, value: &str) -> bool {
        use super::ShowAttribute::*;
        match key {
            Animations | TransitionOnClick => {
                matches!(value, "enabled" | "disabled")
            },
            Endless | ForceManual => matches!(value, "true" | "false"),
            StartPage => self.pages().iter().any(|page| page.name() == Some(value)),
            Pause => crate::Settings {
                pause: Some(value.to_owned()),
                ..Default::default()
            }
            .validate()
            .is_ok(),
        }
    }
}
