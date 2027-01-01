//! Apply formatting through derived automatic styles.

use super::{Change, Fragment, Planner, StoryRef, invalid, missing, properties_tag, unsupported};
use crate::scene::{
    NestedStyle, Object, RunKind,
    markup::{StartTag, escape_attribute},
    styles::{StyleChanges, StylesInsertion, TextPropertyUpdate},
};
use litchi_core::Result;
use litchi_odf_common::drawing::GraphicAttribute;
use std::collections::HashMap;
use std::ops::Range;

/// Only owners requesting identical overrides can share an in-place edit.
#[derive(Default)]
pub(super) struct GraphicEdit<'a> {
    family: &'static str,
    properties: &'a [(GraphicAttribute, String)],
    targets: usize,
    pub(super) references: usize,
    applied: bool,
}

/// How a formatted node points at its new automatic style.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Pointer {
    /// Rewrite `text:style-name` on this start tag.
    StartTag,
    /// Wrap this plain-text range in a new `text:span`.
    Wrap,
    /// The link writer combines formatting, replacement text and target changes.
    Link,
}

/// Keep first-use order for style names and locate repeated edits without
/// rescanning the preceding paragraphs.
#[derive(Default)]
pub(super) struct Formats<'a> {
    /// Text replacement removes the old run's descendant spans.
    pub(super) replaced: std::collections::HashSet<usize>,
    by_range: HashMap<Range<usize>, usize>,
    ordered: Vec<Format<'a>>,
}

/// The character formatting one node receives in a plan.
struct Format<'a> {
    nested: &'a [NestedStyle],
    /// The start tag (or the wrapped range) of the node.
    range: Range<usize>,
    pointer: Pointer,
    family: &'static str,
    /// The node's current style.
    base: Option<String>,
    properties: TextPropertyUpdate,
}

impl crate::scene::Story {
    /// Character style inherited by replacement text on a slide shape.
    #[must_use]
    pub fn first_run_style(&self) -> Option<&str> {
        self.paragraphs
            .iter()
            .find_map(|p| p.runs.first())?
            .style_name()
    }
}

impl<'a> Planner<'a> {
    /// An explicit span preserves the run boundary even without a style.
    pub(super) fn insert_run(
        &mut self,
        story: &StoryRef,
        paragraph: usize,
        index: usize,
        text: &str,
    ) -> Result<()> {
        if let Some((row, col)) = story.cell {
            self.table_cell(&story.object, row, col)?;
        }
        let p = self.paragraph(story, paragraph)?;
        if index > p.runs.len() {
            return Err(missing("run"));
        }
        let prefix = self.text_prefix()?;
        let body = super::encode(prefix, text)?.markup;
        let markup = format!("<{prefix}:span>{body}</{prefix}:span>");
        if p.empty {
            return self.expand(p.range.clone(), &markup);
        }
        let at = p.runs.get(index).map_or(p.content.end, |r| r.range.start);
        self.push(at..at, Fragment::Markup(markup));
        Ok(())
    }

    pub(super) fn set_text_properties(
        &mut self,
        story: &StoryRef,
        index: usize,
        run: Option<usize>,
        properties: &TextPropertyUpdate,
    ) -> Result<()> {
        properties.validate()?;
        if run.is_some() && properties.align.is_some() {
            return Err(unsupported("alignment requires a paragraph"));
        }
        if (properties.strike.is_some() || properties.align.is_some())
            && let Some((row, col)) = story.cell
        {
            self.table_cell(&story.object, row, col)?;
        }
        let paragraph = self.paragraph(story, index)?;
        if run.is_some() && properties.attributes.iter().any(|(key, _)| key.paragraph()) {
            return Err(invalid("a run cannot hold ODP paragraph properties"));
        }
        let mut nested = &[][..];
        let (range, pointer, family, base) = match run {
            None => (
                paragraph.start_tag.clone(),
                Pointer::StartTag,
                "paragraph",
                paragraph.style_name.clone(),
            ),
            Some(run) => {
                let selected = paragraph.runs.get(run).ok_or_else(|| missing("run"))?;
                nested = &selected.nested_styles;
                match selected.kind {
                    RunKind::Link => {
                        self.link_edit(selected)?;
                        (
                            selected.range.clone(),
                            Pointer::Link,
                            "text",
                            selected
                                .link_text_style_name()
                                .or(selected.style_name())
                                .map(str::to_owned),
                        )
                    },
                    _ if selected.kind == RunKind::Span || selected.wrapped.is_some() => (
                        selected.start_tag.clone(),
                        Pointer::StartTag,
                        "text",
                        selected.style_name.clone(),
                    ),
                    _ => (selected.range.clone(), Pointer::Wrap, "text", None),
                }
            },
        };
        if properties.is_empty() {
            return Ok(());
        }
        let formats = &mut self.formats;
        if let Some(&index) = formats.by_range.get(&range) {
            formats.ordered[index].properties.merge(properties);
            return Ok(());
        }
        formats
            .by_range
            .insert(range.clone(), formats.ordered.len());
        formats.ordered.push(Format {
            nested,
            range,
            pointer,
            family,
            base,
            properties: properties.clone(),
        });
        Ok(())
    }

    /// Derive one automatic style per formatted node, point the node at
    /// it, and insert the new styles into `office:automatic-styles`.
    pub(super) fn finish_formats(
        &mut self,
        changes: &[Change],
        unchanged: &mut Vec<usize>,
    ) -> Result<()> {
        let Formats {
            ordered: formats,
            replaced,
            ..
        } = std::mem::take(&mut self.formats);
        let mut definitions = self
            .roles
            .take()
            .map(|roles| roles.pending)
            .unwrap_or_default();
        if formats.is_empty() && self.drawings.is_empty() && self.tables.is_empty() {
            return self.insert_styles(definitions);
        }
        let mut styles = self.scene.automatic_styles(self.xml)?;
        self.style_tags = std::mem::take(&mut styles.tags);
        let mut taken: Vec<String> = Vec::new();
        if !self.tables.is_empty() {
            self.table_properties(&styles, &mut definitions, &mut taken, changes)?;
        }
        // Edit a style in place only if every reference receives the same
        // overrides. A reference through a parent or hidden drawing also counts.
        let mut targets = HashMap::new();
        for change in &self.drawings {
            if let Change::SetGraphicProperties { object, properties } = change {
                let shape = self.object(object)?;
                let family = self.scene.graphic_family(self.xml, shape).ok_or_else(|| {
                    unsupported("the ODP shape specifies both drawing and presentation styles")
                })?;
                if let Some(name) = shape.style_name()
                    && styles.get(family, name).is_some()
                {
                    let edit = targets.entry(name).or_insert(GraphicEdit {
                        family,
                        properties,
                        targets: 0,
                        references: 0,
                        applied: false,
                    });
                    if edit.family == family && edit.properties == properties.as_slice() {
                        edit.targets += 1;
                    }
                }
            }
        }
        // Pages and objects share the same XML style-name references.
        let pages = super::page::Pages::plan(self, &styles, &mut targets, unchanged)?;
        // Do not shadow common styles referenced from the content. Count
        // graphic references and reserve generated names in the same pass.
        let mut used: Vec<usize> = taken
            .iter()
            .filter_map(|name| name[1..].parse().ok())
            .collect();
        crate::scene::parts::style_references(self.xml, |name| {
            if let Some(edit) = targets.get_mut(name) {
                edit.references += 1;
            }
            if let Some(suffix) = name.strip_prefix(['P', 'T', 'G'])
                && let Ok(number) = suffix.parse::<usize>()
                && number > styles.as_slice().len()
            {
                used.push(number);
            }
        })?;
        let mut derived = DerivedStyles {
            styles: &styles,
            xml: self.xml,
            used,
            pending: Vec::new(),
        };
        for format in formats {
            let deleted = format.pointer == Pointer::Wrap
                && self.edits.iter().any(|(range, fragment)| {
                    *range == format.range && *fragment == Fragment::Delete
                });
            if deleted {
                continue;
            }
            let base = format
                .base
                .as_deref()
                .and_then(|name| styles.get(format.family, name));
            let unchanged = format.pointer == Pointer::StartTag
                && base.is_some_and(|style| {
                    style.text.satisfies(&format.properties)
                        && format
                            .properties
                            .align
                            .is_none_or(|align| style.paragraph_align == Some(align))
                });
            if unchanged && format.nested.is_empty() {
                continue;
            }
            let style = self.prefix(self.scene.prefixes.style.as_ref(), "style")?;
            let fo = self.prefix(self.scene.prefixes.fo.as_ref(), "XSL-FO")?;
            let text = self.text_prefix()?;
            let changes = format.properties.changes(style, fo);
            let outer = if unchanged {
                None
            } else {
                let definition = self.derive_format(
                    base,
                    format.family,
                    format.base.as_deref(),
                    &changes,
                    style,
                )?;
                Some(derived.intern(style, format.family, definition, &targets)?)
            };
            // A descendant can override even an already matching outer style.
            let mut inner = Vec::new();
            if !format.nested.is_empty() && !replaced.contains(&format.range.start) {
                for nested in format.nested {
                    let old = styles.get("text", &nested.name);
                    let definition =
                        self.derive_format(old, "text", Some(&nested.name), &changes, style)?;
                    let name = derived.intern(style, "text", definition, &targets)?;
                    if format.pointer == Pointer::Link {
                        inner.push(NestedStyle {
                            name,
                            tag: nested.tag.clone(),
                        });
                    } else {
                        self.tag(&nested.tag, format!("{text}:style-name"), Some(name));
                    }
                }
            }
            let Some(name) = outer else { continue };
            match format.pointer {
                Pointer::StartTag => {
                    self.tag(
                        &format.range,
                        format!("{text}:style-name"),
                        Some(name.clone()),
                    );
                },
                Pointer::Link => {
                    let edit = self
                        .links
                        .get_mut(&format.range.start)
                        .expect("staged link");
                    edit.style = Some(name);
                    edit.inner_styles = inner;
                },
                Pointer::Wrap => {
                    // A text set of the same run in this plan is folded
                    // into the wrapper; a deleted run needs none.
                    let staged = self
                        .edits
                        .iter()
                        .position(|(range, _)| *range == format.range);
                    let replacement = staged.map(|position| self.edits.remove(position).1);
                    let inner = replacement
                        .as_ref()
                        .map_or(&self.xml[format.range.clone()], |f| f.bytes(self.xml));
                    let markup = format!(
                        r#"<{text}:span {text}:style-name="{}">{inner}</{text}:span>"#,
                        escape_attribute(&name)
                    );

                    self.push(format.range, Fragment::Markup(markup));
                },
            }
        }
        // A multi-target set often applies the same overrides to siblings
        // sharing a style. Keep their style shared after the edit.
        let mut previous = None;
        for drawing in std::mem::take(&mut self.drawings) {
            let (object, properties) = match drawing {
                Change::SetGraphicProperties { object, properties } => {
                    (Some(self.object(object)?), properties)
                },
                Change::SetPageSettings { .. } => continue,
                Change::InsertStyledTextBox { properties, .. }
                | Change::InsertConnector { properties, .. } => (None, properties),
                _ => unreachable!("only styled drawings are deferred"),
            };
            let style = self.prefix(self.scene.prefixes.style.as_ref(), "style")?;
            let family = object
                .map_or(Some("graphic"), |o| self.scene.graphic_family(self.xml, o))
                .ok_or_else(|| {
                    unsupported("the ODP shape specifies both drawing and presentation styles")
                })?;
            if let Some(shape) = object {
                self.sync_paint(shape, properties, style, &mut derived, &targets)?;
            }
            let parent = object.and_then(Object::style_name);
            let mut graphic = None;
            let signature = (family, parent, properties.as_slice());
            if let Some((_, name)) = previous.as_ref().filter(|(key, _)| *key == signature) {
                graphic = Some(String::clone(name));
            } else if !properties.is_empty() {
                if let Some(current) =
                    object.and_then(|o| self.scene.graphic_properties(self.xml, &styles, o))
                    && properties.iter().all(|(k, v)| current.matches(*k, v))
                {
                    continue;
                }
                let mut changes = Vec::with_capacity(properties.len());
                let mut paragraph = Vec::new();
                for (key, value) in properties {
                    // Impress takes the orientation from the drawing style's
                    // paragraph properties, independently of paragraph direction.
                    if *key == GraphicAttribute::WritingMode {
                        if !paragraph.is_empty() || !matches!(value.as_str(), "tb-rl" | "lr-tb") {
                            return Err(invalid("invalid or duplicate text orientation"));
                        }
                        paragraph.push((format!("{style}:writing-mode"), Some(value.clone())));
                        continue;
                    }
                    let (prefix, local) = self
                        .scene
                        .prefixes
                        .graphic_name(*key)
                        .ok_or_else(|| unsupported("missing ODP graphic property namespace"))?;
                    let name = format!("{prefix}:{local}");
                    if changes.iter().any(|(key, _)| key == &name) {
                        return Err(invalid("duplicate graphic attribute"));
                    }
                    changes.push((name, Some(value.clone())));
                    if *key == GraphicAttribute::Fill {
                        self.clear_fill_names(properties, &mut changes)?;
                    }
                    if *key == GraphicAttribute::Opacity {
                        changes.push((format!("{prefix}:opacity-name"), None));
                    }
                }
                let base = parent.and_then(|name| styles.get(family, name));
                if let Some(base) = base
                    && paragraph.is_empty()
                    && let Some(edit) = targets.get_mut(base.name())
                    && edit.targets == edit.references
                {
                    if !edit.applied {
                        self.edit_properties(base, style, "graphic-properties", changes)?;
                        edit.applied = true;
                    }
                    continue;
                }
                let definition = self.derive_format(
                    base,
                    family,
                    parent,
                    &StyleChanges {
                        paragraph,
                        properties: changes,
                    },
                    style,
                )?;
                let name = derived.intern(style, family, definition, &targets)?;
                previous = Some((signature, name.clone()));
                graphic = Some(name);
            }
            if let Some(object) = object {
                let prefixes = &self.scene.prefixes;
                let prefix = if family == "presentation" {
                    &prefixes.presentation
                } else {
                    &prefixes.draw
                };
                if graphic.is_some() {
                    self.tag(
                        &object.start_tag,
                        format!("{}:style-name", self.prefix(prefix.as_ref(), family)?),
                        graphic,
                    );
                }
            } else if let Change::InsertConnector {
                page, connector, ..
            } = drawing
            {
                self.connector(*page, None, connector, graphic.as_deref(), [None; 2])?;
            } else if let Change::InsertStyledTextBox {
                page,
                text_box,
                format,
                z_index,
                transform,
                ..
            } = drawing
            {
                let mut paragraph = None;
                if !format.is_empty() {
                    format.validate()?;
                    let fo = self.prefix(self.scene.prefixes.fo.as_ref(), "XSL-FO")?;
                    let definition = self.derive_format(
                        None,
                        "paragraph",
                        None,
                        &format.changes(style, fo),
                        style,
                    )?;
                    paragraph = Some(derived.intern(style, "paragraph", definition, &targets)?);
                }
                self.insert_text_box(
                    *page,
                    text_box,
                    graphic.as_deref(),
                    paragraph.as_deref(),
                    *z_index,
                    transform.as_deref(),
                )?;
            }
        }
        for (mut definition, at, name) in derived.pending {
            definition.insert_str(at, &name);
            definitions.push_str(&definition);
        }
        pages.apply(self, &styles, &mut definitions, derived.used, &mut targets)?;
        self.insert_styles(definitions)
    }

    fn insert_styles(&mut self, definitions: String) -> Result<()> {
        if definitions.is_empty() {
            return Ok(());
        }
        match &self.scene.styles_insertion {
            StylesInsertion::Before(at) => {
                self.push(*at..*at, Fragment::Markup(definitions));
            },
            StylesInsertion::Expand(range) => {
                self.expand(range.clone(), &definitions)?;
            },
            StylesInsertion::Create(at) => {
                let office = self.prefix(self.scene.prefixes.office.as_ref(), "office")?;
                self.push(
                    *at..*at,
                    Fragment::Markup(format!(
                        "<{office}:automatic-styles>{definitions}</{office}:automatic-styles>"
                    )),
                );
            },
            StylesInsertion::None => {
                return Err(unsupported(
                    "this ODP content has no place for automatic styles",
                ));
            },
        }
        Ok(())
    }

    // When the area paint changes, a stale reference can keep a resource
    // alive and override the new name on an Impress paragraph style.
    fn clear_fill_names(
        &self,
        properties: &[(GraphicAttribute, String)],
        changes: &mut Vec<(String, Option<String>)>,
    ) -> Result<()> {
        let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
        for key in litchi_odf_common::drawing::resources::area::REFERENCES {
            if !properties.iter().any(|(k, _)| *k == key) {
                changes.push((
                    format!(
                        "{draw}:{}",
                        key.as_str()
                            .split_once(':')
                            .expect("qualified drawing name")
                            .1
                    ),
                    None,
                ));
            }
        }
        Ok(())
    }

    // Copy only the paragraph style attached to the shape. Its text:p
    // children, notes and neighbouring drawings may still need the original.
    fn sync_paint(
        &mut self,
        shape: &Object,
        properties: &[(GraphicAttribute, String)],
        style: &str,
        derived: &mut DerivedStyles<'_>,
        targets: &HashMap<&str, GraphicEdit<'_>>,
    ) -> Result<()> {
        use crate::scene::parts::paint;
        let Some(base) = shape
            .text_style_name()
            .and_then(|name| derived.styles.get("paragraph", name))
        else {
            return Ok(());
        };
        let Some(source) = self.scene.paint_tag(self.xml, base, &self.style_tags) else {
            return Ok(());
        };
        let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
        let mut changes = Vec::new();
        for (key, value) in properties {
            if *key == GraphicAttribute::Opacity
                && crate::scene::parts::property_value(source, draw, "opacity-name").is_some()
            {
                changes.push((format!("{draw}:opacity-name"), None));
            }
            if paint::area(*key)
                && let Some((prefix, local)) = self.scene.prefixes.graphic_name(*key)
                && let Some(old) = crate::scene::parts::property_value(source, prefix, local)
                && !paint::equal(*key, &old, value)
            {
                changes.push((format!("{prefix}:{local}"), Some(value.clone())));
            }
        }
        if properties.iter().any(|(k, _)| *k == GraphicAttribute::Fill) && source.contains("fill-")
        {
            let before = changes.len();
            self.clear_fill_names(properties, &mut changes)?;
            if before == 0 && !changes.iter().any(|(key, _)| source.contains(key)) {
                changes.clear();
            }
        }
        if !changes.is_empty() {
            let mut definition =
                self.derive_style(Some(base), "paragraph", None, "", &[], style)?;
            let tag = self
                .scene
                .paragraph_paint(&definition)
                .ok_or_else(|| missing("paragraph graphic properties"))?;
            let updated = StartTag::parse(source)?.write(&changes, source.ends_with("/>"), false);
            definition.replace_range(tag, &updated);
            let name = derived.intern(style, "paragraph", definition, targets)?;
            self.tag(
                &shape.start_tag,
                format!("{draw}:text-style-name"),
                Some(name),
            );
        }
        Ok(())
    }

    pub(super) fn edit_properties(
        &mut self,
        base: &crate::scene::AutomaticStyle,
        style: &str,
        kind: &str,
        changes: Vec<(String, Option<String>)>,
    ) -> Result<()> {
        self.style_tags.check(base.range.start, base.range.end)?;
        if let Some(tag) =
            self.scene
                .properties_tag(self.xml, base.start_tag.end..base.range.end, kind)
        {
            for (key, value) in changes {
                self.tag(&tag, key, value);
            }
        } else {
            let markup = properties_tag(style, kind, &changes);
            if base.empty {
                self.expand(base.range(), &markup)?;
            } else {
                let at = base.start_tag.end;
                self.push(at..at, Fragment::Markup(markup));
            }
        }
        Ok(())
    }

    /// Update a properties child of a freshly derived style. Only insert a
    /// missing child when its namespace prefix is supplied.
    pub(super) fn update_properties(
        &self,
        derived: &mut String,
        kind: &str,
        changes: &[(String, Option<String>)],
        insert: Option<&str>,
    ) -> Result<()> {
        if changes.is_empty() {
            return Ok(());
        }
        let body = crate::scene::parts::start_tag(derived, 0..derived.len())
            .ok_or_else(|| missing("derived style"))?
            .end;
        if let Some(tag) = self
            .scene
            .properties_tag(derived, body..derived.len(), kind)
        {
            let raw = &derived[tag.clone()];
            let replacement = StartTag::parse(raw)?.write(changes, raw.ends_with("/>"), false);
            derived.replace_range(tag, &replacement);
        } else if let Some(style) = insert {
            derived.insert_str(body, &properties_tag(style, kind, changes));
        }
        Ok(())
    }

    /// Copy an automatic style or point a new one at a common parent.
    /// Graphic properties precede paragraph and text properties.
    fn derive_format(
        &self,
        base: Option<&crate::scene::AutomaticStyle>,
        family: &str,
        parent: Option<&str>,
        changes: &StyleChanges,
        style: &str,
    ) -> Result<String> {
        self.copy_style(
            base,
            family,
            parent,
            "",
            (&changes.properties, &changes.paragraph),
            style,
        )
    }

    pub(super) fn derive_style(
        &self,
        base: Option<&crate::scene::AutomaticStyle>,
        family: &str,
        parent: Option<&str>,
        name: &str,
        changes: &[Property],
        style: &str,
    ) -> Result<String> {
        self.copy_style(base, family, parent, name, (changes, &[]), style)
    }

    fn copy_style(
        &self,
        base: Option<&crate::scene::AutomaticStyle>,
        family: &str,
        parent: Option<&str>,
        name: &str,
        (properties, paragraph): (&[Property], &[Property]),
        style: &str,
    ) -> Result<String> {
        use litchi_odf_common::drawing::style::{StyleSource, copy_with_tags};
        let base = base.map(|base| {
            let kind = match family {
                "graphic" | "presentation" => Some("graphic-properties"),
                "drawing-page" => Some("drawing-page-properties"),
                "table-cell" => Some("table-cell-properties"),
                "table-row" => Some("table-row-properties"),
                "table-column" => Some("table-column-properties"),
                _ => None,
            };
            StyleSource {
                xml: self.xml,
                start_tag: base.start_tag.clone(),
                end: base.range.end,
                empty: base.empty,
                paragraph_tag: base.paragraph_tag.clone(),
                property_tag: match kind {
                    Some(kind) if !base.empty => self.scene.properties_tag(
                        self.xml,
                        base.start_tag.end..base.range.end,
                        kind,
                    ),
                    _ => base.text_tag.clone(),
                },
                text_insertion: base.text_insertion,
            }
        });
        copy_with_tags(
            &self.style_tags,
            base,
            family,
            parent,
            name,
            (properties, paragraph),
            style,
        )
    }
}

type Property = (String, Option<String>);

pub(super) fn fresh_style_name(
    styles: &crate::scene::AutomaticStyles,
    family: &str,
    taken: &[String],
) -> String {
    let letter = match family {
        "paragraph" => 'P',
        "text" => 'T',
        _ => 'G',
    };
    let mut number = styles.as_slice().len() + taken.len() + 1;
    loop {
        let candidate = format!("{letter}{number}");
        if !taken.contains(&candidate) && !styles.has_name(&candidate) {
            return candidate;
        }
        number += 1;
    }
}

struct DerivedStyles<'a> {
    styles: &'a crate::scene::AutomaticStyles,
    xml: &'a str,
    used: Vec<usize>,
    // Markup without the generated name, its insertion point and the name.
    pending: Vec<(String, usize, String)>,
}

impl DerivedStyles<'_> {
    // Only the generated name may differ. Compare the entire style, including
    // its parent, extension markup and any children such as tab stops.
    fn intern(
        &mut self,
        prefix: &str,
        family: &str,
        definition: String,
        targets: &HashMap<&str, GraphicEdit<'_>>,
    ) -> Result<String> {
        if let Some((_, _, name)) = self
            .pending
            .iter()
            .find(|(candidate, _, _)| *candidate == definition)
        {
            return Ok(name.clone());
        }
        let marker = format!(" {prefix}:name=\"\"");
        let at = definition
            .find(&marker)
            .ok_or_else(|| invalid("missing derived ODP style name"))?
            + marker.len()
            - 1;
        let (before, after) = definition.split_at(at);
        for style in self.styles.as_slice() {
            if self.xml[style.range()]
                .strip_prefix(before)
                .and_then(|tail| tail.strip_suffix(after))
                == Some(style.name())
            {
                // The source bytes do not include planned in-place edits.
                // Check all targets, even those later in the same batch.
                if targets
                    .get(style.name())
                    .is_some_and(|edit| edit.family == family && edit.targets == edit.references)
                {
                    continue;
                }
                return Ok(style.name().to_owned());
            }
        }
        let letter = match family {
            "paragraph" => 'P',
            "text" => 'T',
            _ => 'G',
        };
        let mut number = self.styles.as_slice().len() + self.pending.len() + 1;
        loop {
            let name = format!("{letter}{number}");
            if !self.styles.has_name(&name) && !self.used.contains(&number) {
                self.used.push(number);
                self.pending.push((definition, at, name.clone()));
                return Ok(name);
            }
            number += 1;
        }
    }
}
