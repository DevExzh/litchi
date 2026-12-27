//! Direct formatting of spreadsheet drawings and their text.

pub(crate) mod anchor;
pub(super) mod fields;
mod references;

/// Width of an unstyled column and height of an unstyled row when
/// Excel imports an ODS drawing. Both lengths are in centimetres.
pub const EXCEL_GRID_CM: [f64; 2] = [48. * 2.54 / 72., 15. * 2.54 / 72.];

/// Additional placement information for a worksheet drawing.
#[derive(Debug, Default)]
pub struct Placement {
    /// Zero-based row and column of the start cell. Omit for a page anchor.
    pub cell: Option<(u32, u32)>,
}

use references::References;

use super::{
    DRAW, DrawingKind, FO, Features, OFFICE, STYLE, Span, Splice, TABLE, TEXT,
    append_automatic_styles, attribute, bind, children, content, drawing_spans, invalid,
    invalid_error, is_element, read_spans, scan, splice_sheet, tag_parts,
};
use litchi_core::Result;
use litchi_odf_common::drawing::style::{
    StartTag, StyleSource, StyleTags, copy_with_tags, set_script_property,
};
use std::collections::{BTreeMap, BTreeSet, HashMap, hash_map::Entry};

litchi_odf_common::odf_keyword_enum! {
    /// Attributes used by the drawing editor, in ODF spelling.
    pub enum Attr("drawing attribute") {
        Vertical => "draw:textarea-vertical-align",
        Padding => "fo:padding",
        Left => "fo:padding-left",
        Top => "fo:padding-top",
        Right => "fo:padding-right",
        Bottom => "fo:padding-bottom",
        Shadow => "draw:shadow",
        ShadowColor => "draw:shadow-color",
        Opacity => "draw:image-opacity",
        Link => "xlink:href",
        Transform => "draw:transform",
        EndX => "table:end-x",
        EndY => "table:end-y",
        Brightness => "draw:luminance",
        Contrast => "draw:contrast",
        Clip => "fo:clip",
        Align => "fo:text-align",
        Bold => "fo:font-weight",
        Italic => "fo:font-style",
        Underline => "style:text-underline-style",
        UnderlineType => "style:text-underline-type",
        Font => "fo:font-family",
        FontName => "style:font-name",
        Color => "fo:color",
        Size => "fo:font-size",
    }
}

// Reporting one value for a whole drawing requires agreement across
// all three scripts. A missing variant can inherit a different value.
static SCRIPT_PROPERTIES: &[(Attr, &str, &str)] = &[
    (
        Attr::Bold,
        "style:font-weight-asian",
        "style:font-weight-complex",
    ),
    (
        Attr::Italic,
        "style:font-style-asian",
        "style:font-style-complex",
    ),
    (
        Attr::Size,
        "style:font-size-asian",
        "style:font-size-complex",
    ),
];

impl Attr {
    fn group(self) -> usize {
        use Attr::*;
        match self {
            Bold | Italic | Underline | UnderlineType | Font | FontName | Color | Size => 2,
            Align => 1,
            _ => 0,
        }
    }
}

/// A drawing's explicit formatting in ODF spelling.
pub type Format = Vec<(Attr, String)>;

const GROUPS: [&str; 3] = [
    "graphic-properties",
    "paragraph-properties",
    "text-properties",
];

pub(super) fn descendants(spans: &[Span], i: usize) -> impl Iterator<Item = (usize, &Span)> {
    let end = spans[i].end;
    spans[i + 1..]
        .iter()
        .take_while(move |s| s.start < end)
        .enumerate()
        .map(move |(j, s)| (i + 1 + j, s))
}

pub(super) fn direct(spans: &[Span], i: usize, ns: &str, local: &str) -> Vec<usize> {
    descendants(spans, i)
        .filter_map(|(j, s)| (s.parent == Some(i) && is_element(s, ns, local)).then_some(j))
        .collect()
}

pub(in crate::advanced) fn grid_object(s: &Span) -> bool {
    s.namespace.as_deref() == Some(DRAW)
        && matches!(
            s.local.as_str(),
            "image" | "custom-shape" | "rect" | "ellipse"
        )
}

/// A frame belongs to its primary content, never to an object's preview.
/// Image alternatives and auxiliary markup belong to the same picture.
#[inline(never)]
pub(super) fn picture_frame(spans: &[Span], index: usize) -> bool {
    let mut image = false;
    for (_, child) in descendants(spans, index).filter(|(_, s)| s.parent == Some(index)) {
        match (child.namespace.as_deref(), child.local.as_str()) {
            (Some(DRAW), "image") => image = true,
            (Some(DRAW), "contour-polygon" | "contour-path" | "glue-point" | "image-map")
            | (Some(super::SVG), "title" | "desc")
            | (Some(OFFICE), "event-listeners") => {},
            _ => return false,
        }
    }
    image
}

/// Keep navigation and splice targets in the same document order. A group
/// or hyperlink inherits its enclosing anchor. Object preview images are
/// not additional worksheet pictures.
pub(super) fn locations<'a>(
    spans: &'a [Span],
    table: usize,
    positions: &'a BTreeMap<usize, (u32, u32)>,
) -> impl Iterator<Item = (usize, DrawingKind, Option<(u32, u32)>)> + 'a {
    descendants(spans, table).filter_map(move |(index, span)| {
        if span.namespace.as_deref() != Some(DRAW) {
            return None;
        }
        let kind = match span.local.as_str() {
            "frame" if picture_frame(spans, index) => DrawingKind::Picture,
            "custom-shape" | "rect" | "ellipse" => DrawingKind::Shape,
            _ => return None,
        };
        let mut parent = span.parent?;
        loop {
            let owner = &spans[parent];
            if is_element(owner, TABLE, "shapes") && owner.parent == Some(table) {
                return Some((index, kind, None));
            }
            if is_element(owner, TABLE, "table-cell") {
                return Some((index, kind, Some(*positions.get(&parent)?)));
            }
            if kind != DrawingKind::Picture
                || owner.namespace.as_deref() != Some(DRAW)
                || !matches!(
                    owner.local.as_str(),
                    "g" | "a" | "custom-shape" | "rect" | "ellipse"
                )
            {
                return None;
            }
            parent = owner.parent?;
        }
    })
}

struct Styles<'a> {
    xml: &'a str,
    spans: &'a [Span],
    by_name: BTreeMap<String, usize>,
    tags: StyleTags,
}

impl<'a> Styles<'a> {
    fn new(xml: &'a str, spans: &'a [Span]) -> Self {
        let mut by_name = BTreeMap::new();
        let tags = StyleTags::read(xml, ["style", "draw", "fo", "presentation"]);
        let style_attribute = |i: usize, key: &str| {
            let s = &spans[i];
            if let Some(tag) = tags.get(s.start) {
                tag_parts(tag)
                    .ok()?
                    .1
                    .into_iter()
                    .find(|(k, _)| k == key)
                    .map(|(_, v)| v)
            } else {
                fields::read(xml, spans, i, key).ok().flatten()
            }
        };
        for (i, s) in spans.iter().enumerate() {
            if is_element(s, STYLE, "style")
                && s.parent
                    .is_some_and(|p| is_element(&spans[p], OFFICE, "automatic-styles"))
                && let Some(family) = style_attribute(i, "style:family")
                && let Some(name) = style_attribute(i, "style:name")
            {
                by_name.insert(format!("{family}:{name}"), i);
            } else if is_element(s, STYLE, "font-face")
                && s.parent
                    .is_some_and(|p| is_element(&spans[p], OFFICE, "font-face-decls"))
                && let Some(name) = style_attribute(i, "style:name")
            {
                by_name.insert(format!("face:{name}"), i);
            }
        }
        Self {
            xml,
            spans,
            by_name,
            tags,
        }
    }

    fn source(&self, i: usize, graphic: bool) -> StyleSource<'a> {
        let base = &self.spans[i];
        let mut source = StyleSource {
            xml: self.xml,
            start_tag: base.start..base.tag_end,
            end: base.end,
            empty: self.xml[..base.tag_end].ends_with("/>"),
            paragraph_tag: None,
            property_tag: None,
            text_insertion: base.tag_end,
        };
        for (_, s) in descendants(self.spans, i).filter(|(_, s)| s.parent == Some(i)) {
            if is_element(s, STYLE, GROUPS[1]) {
                source.paragraph_tag = Some(s.start..s.tag_end);
                source.text_insertion = s.end;
            } else if is_element(s, STYLE, GROUPS[if graphic { 0 } else { 2 }]) {
                source.property_tag = Some(s.start..s.tag_end);
            }
        }
        source
    }

    fn overlay(&self, i: usize, key: &str, family: &str, result: &mut Format) -> Result<()> {
        let Some(name) = fields::read(self.xml, self.spans, i, key)? else {
            return Ok(());
        };
        let Some(&at) = self.by_name.get(&format!("{family}:{name}")) else {
            return Ok(());
        };
        for (_, s) in descendants(self.spans, at).filter(|(_, s)| s.parent == Some(at)) {
            if s.namespace.as_deref() != Some(STYLE) || !GROUPS.contains(&s.local.as_str()) {
                continue;
            }
            let attrs = tag_parts(
                self.tags
                    .get(s.start)
                    .unwrap_or(&self.xml[s.start..s.tag_end]),
            )?
            .1;
            for (key, value) in &attrs {
                if let Some(a) = Attr::parse(key)
                    && GROUPS[a.group()] == s.local
                    && a != Attr::FontName
                {
                    result.retain(|(k, _)| *k != a);
                    result.push((a, value.clone()));
                }
            }
            if s.local == "text-properties" {
                let get = |name: &str| {
                    attrs
                        .iter()
                        .find(|(k, _)| k == name)
                        .map(|(_, v)| v.as_str())
                };
                if matches!(get("style:use-window-font-color"), Some("true" | "1")) {
                    result.retain(|(k, _)| *k != Attr::Color);
                }
                // References take precedence over fo:font-family regardless of attribute order.
                if let Some(name) = get("style:font-name") {
                    result.retain(|(k, _)| *k != Attr::Font);
                    if let Some(&face) = self.by_name.get(&format!("face:{name}"))
                        && let Some(family) =
                            fields::read(self.xml, self.spans, face, "svg:font-family")?
                    {
                        result.push((Attr::Font, family));
                    }
                }
                for &(attr, asian, complex) in SCRIPT_PROPERTIES {
                    let western = get(attr.as_str());
                    if western != get(asian) || western != get(complex) {
                        result.retain(|(k, _)| *k != attr);
                    }
                }
            }
        }
        Ok(())
    }

    fn read(&self, i: usize) -> Result<Format> {
        let mut base = Vec::new();
        self.overlay(i, "draw:style-name", "graphic", &mut base)?;
        self.overlay(i, "draw:text-style-name", "paragraph", &mut base)?;
        let mut common: Option<Format> = None;
        for (p, _) in descendants(self.spans, i).filter(|(_, s)| is_element(s, TEXT, "p")) {
            let mut style = base.clone();
            self.overlay(p, "text:style-name", "paragraph", &mut style)?;
            // A paragraph containing only styled spans has no characters
            // that take their formatting directly from the paragraph.
            let mut cursor = self.spans[p].tag_end;
            let mut only_spans = true;
            for (j, s) in descendants(self.spans, p) {
                if is_element(s, TEXT, "span") || is_element(s, TEXT, "a") {
                    if s.parent == Some(p) {
                        only_spans &= self.xml[cursor..s.start].trim().is_empty();
                        cursor = s.end;
                    }
                    let mut run = style.clone();
                    self.overlay(j, "text:style-name", "text", &mut run)?;
                    intersect(&mut common, run);
                }
            }
            if cursor == self.spans[p].tag_end
                || !only_spans
                || !self.xml[cursor..self.spans[p].close_start]
                    .trim()
                    .is_empty()
            {
                intersect(&mut common, style);
            }
        }
        Ok(common.unwrap_or(base))
    }
}

// Underline style and type describe one value. Keeping just a common
// "solid" style on mixed single and double text would report a false no-op.
fn intersect(common: &mut Option<Format>, run: Format) {
    if let Some(held) = common {
        let underline =
            |pair: &&(Attr, String)| matches!(pair.0, Attr::Underline | Attr::UnderlineType);
        let mixed = held
            .iter()
            .filter(underline)
            .ne(run.iter().filter(underline));
        held.retain(|pair| (!mixed || !underline(&pair)) && run.contains(pair));
    } else {
        *common = Some(run);
    }
}

/// Read features plus one format per drawing in the same order.
///
/// # Errors
/// Returns an error for malformed content or a missing sheet.
pub fn read(xml: &str, sheet: &str) -> Result<(Features, Vec<Format>)> {
    read_with_maps(
        xml,
        sheet,
        xml.contains(":map") && super::map_namespaces(xml, None),
    )
}

/// Read a sheet with the package-wide decision about standalone style maps.
///
/// # Errors
/// Returns an error for malformed content or a missing sheet.
pub fn read_with_maps(
    xml: &str,
    sheet: &str,
    import_maps: bool,
) -> Result<(Features, Vec<Format>)> {
    let spans = scan(xml)?;
    let mut positions = Vec::new();
    let features = read_spans(xml, &spans, sheet, &mut positions, import_maps)?;
    let mut formats = Vec::with_capacity(positions.len());
    if !positions.is_empty() {
        let styles = Styles::new(xml, &spans);
        for i in positions {
            let tag = &xml[spans[i].start..spans[i].tag_end];
            let mut format = if spans[i].local == "frame"
                && !tag.contains("style-name")
                && !descendants(&spans, i).any(|(_, child)| is_element(child, TEXT, "p"))
            {
                Vec::new()
            } else {
                styles.read(i).unwrap_or_default()
            };
            let mut parent = spans[i].parent;
            while let Some(p) = parent.filter(|&p| spans[p].namespace.as_deref() == Some(DRAW)) {
                if is_element(&spans[p], DRAW, "a")
                    && let Some(link) = fields::read(xml, &spans, p, "xlink:href")?
                {
                    format.push((Attr::Link, link));
                    break;
                }
                parent = spans[p].parent;
            }
            if tag.contains(":transform")
                && let Some(value) = fields::read(xml, &spans, i, "draw:transform")?
            {
                format.push((Attr::Transform, value));
            }
            if tag.contains(":end-") {
                for key in [Attr::EndX, Attr::EndY] {
                    if let Some(v) = fields::read(xml, &spans, i, key.as_str())? {
                        format.push((key, v));
                    }
                }
            }
            formats.push(format);
        }
    }
    Ok((features, formats))
}

struct Editor<'a> {
    styles: Styles<'a>,
    used: BTreeSet<String>,
    references: References,
    serial: usize,
    markup: String,
    edits: Vec<Splice>,
    limit: usize,
}

type Property = (String, Option<String>);

// Calc measures a rotated two-cell frame from the translated corner
// to the end marker. Move both by the same delta, keeping any inset.
#[inline(never)]
fn turn_offsets(
    xml: &str,
    spans: &[Span],
    i: usize,
    value: &str,
    changes: &mut Vec<Property>,
) -> Result<()> {
    use litchi_odf_common::drawing::transform::Motion;
    let offset = |s: &str| Motion::parse(s, super::length_cm).map(|m| m.offset);
    let length = |k: &str| {
        fields::read(xml, spans, i, k)
            .ok()
            .flatten()
            .as_deref()
            .and_then(super::length_cm)
            .unwrap_or_default()
    };
    let initial = [length("svg:x"), length("svg:y")];
    let old = fields::read(xml, spans, i, "draw:transform")?
        .as_deref()
        .and_then(offset)
        .unwrap_or(initial);
    let new = if value.is_empty() {
        initial
    } else {
        offset(value).ok_or_else(|| invalid_error("invalid drawing transform"))?
    };
    for (axis, key) in ["table:end-x", "table:end-y"].into_iter().enumerate() {
        let end = length(key);
        changes.push((key.into(), Some(super::cm(end + new[axis] - old[axis]))));
    }
    Ok(())
}

impl Editor<'_> {
    fn derive(
        &mut self,
        base: Option<&str>,
        family: &str,
        attrs: &[Property],
        paragraph: &[Property],
    ) -> Result<String> {
        let source_index = base
            .and_then(|n| self.styles.by_name.get(&format!("{family}:{n}")))
            .copied();
        let source = source_index.map(|i| self.styles.source(i, family == "graphic"));
        let parent = if source.is_some() { None } else { base };
        let name = loop {
            self.serial += 1;
            let candidate = format!("Litchi_Drawing_{}", self.serial);
            if !self.used.contains(&candidate) && !self.references.contains(&candidate) {
                break candidate;
            }
        };
        let mut xml = if let (Some(i), Some(source)) = (source_index, source.as_ref())
            && self
                .styles
                .tags
                .check(source.start_tag.start, source.end)
                .is_err()
        {
            let Styles { xml, spans, .. } = self.styles;
            let qualified = fields::name(xml, spans, i, "style:name")?
                .ok_or_else(|| invalid_error("missing drawing style name"))?;
            let prefix = qualified
                .split_once(':')
                .ok_or_else(|| invalid_error("missing drawing style namespace"))?
                .0;
            let properties =
                fields::properties(xml, spans, i, source.property_tag.as_ref(), attrs)?;
            let paragraph =
                fields::properties(xml, spans, i, source.paragraph_tag.as_ref(), paragraph)?;
            litchi_odf_common::drawing::style::copy_style(
                Some(self.styles.source(i, family == "graphic")),
                family,
                parent,
                &name,
                (&properties, &paragraph),
                prefix,
            )?
        } else {
            copy_with_tags(
                &self.styles.tags,
                source,
                family,
                parent,
                &name,
                (attrs, paragraph),
                "style",
            )?
        };
        for (prefix, uri) in [("draw", DRAW), ("style", STYLE), ("fo", FO)] {
            if !xml
                .split_once('>')
                .is_some_and(|(tag, _)| tag.contains(&format!("xmlns:{prefix}=")))
            {
                xml = if source_index.is_none() {
                    super::bind_local(xml, prefix, uri)
                } else {
                    bind(xml, self.styles.xml, prefix, uri)
                };
            }
        }
        if self.markup.len().saturating_add(xml.len()) > self.limit {
            return invalid("ODS drawing styles exceed the package limit");
        }
        self.markup.push_str(&xml);
        Ok(name)
    }

    fn change(&mut self, i: usize, changes: &[Property]) -> Result<()> {
        if changes.is_empty() {
            return Ok(());
        }
        let span = &self.styles.spans[i];
        let mut tag = self.styles.xml[span.start..span.tag_end].to_owned();
        for (key, value) in changes {
            self.references
                .release(self.styles.xml, self.styles.spans, i, key);
            fields::change(
                self.styles.xml,
                self.styles.spans,
                i,
                &mut tag,
                key,
                value.as_deref(),
            )?;
        }
        self.edits
            .push((span.start..span.tag_end, tag.into_bytes()));
        Ok(())
    }

    fn apply(&mut self, i: usize, format: &Format) -> Result<()> {
        let Styles { xml, spans, .. } = self.styles;
        let mut changes = Vec::new();
        let mut groups: [Vec<Property>; 3] = Default::default();
        for (key, value) in format {
            if *key == Attr::Transform {
                if fields::read(xml, spans, i, "table:end-cell-address")?.is_some() {
                    turn_offsets(xml, spans, i, value, &mut changes)?;
                    if spans[i].local == "custom-shape" {
                        groups[0].push(("draw:auto-grow-height".into(), Some("false".into())));
                        groups[0].push(("draw:auto-grow-width".into(), Some("false".into())));
                    }
                }
                if !value.is_empty() {
                    changes.push(("svg:x".into(), None));
                    changes.push(("svg:y".into(), None));
                }
                changes.push((
                    key.as_str().into(),
                    (!value.is_empty()).then(|| value.clone()),
                ));
                continue;
            }
            if SCRIPT_PROPERTIES.iter().any(|(attr, ..)| attr == key) {
                set_script_property(&mut groups[2], "style", "fo", &key.as_str()[3..], value);
                continue;
            }
            groups[key.group()].push((key.as_str().into(), Some(value.clone())));
            if *key == Attr::Font {
                groups[2].push(("style:font-name".into(), None));
            }
            if *key == Attr::Color {
                groups[2].push(("style:use-window-font-color".into(), Some("false".into())));
            }
        }
        let [graphic, paragraph, text] = groups;
        if !graphic.is_empty() {
            let base = fields::read(xml, spans, i, "draw:style-name")?;
            let name = self.derive(base.as_deref(), "graphic", &graphic, &[])?;
            changes.push(("draw:style-name".into(), Some(name)));
        }
        if !text.is_empty() || !paragraph.is_empty() {
            let base = fields::read(xml, spans, i, "draw:text-style-name")?;
            let mut derived = HashMap::new();
            let name = self.derive(base.as_deref(), "paragraph", &text, &paragraph)?;
            changes.push(("draw:text-style-name".into(), Some(name.clone())));
            derived.insert(("paragraph", base.clone()), name);
            for (j, s) in descendants(spans, i) {
                let family = if is_element(s, TEXT, "p") {
                    "paragraph"
                } else if !text.is_empty()
                    && (is_element(s, TEXT, "span") || is_element(s, TEXT, "a"))
                {
                    "text"
                } else {
                    continue;
                };
                let old = fields::read(xml, spans, j, "text:style-name")?;
                if family == "text" && old.is_none() {
                    continue;
                }
                let key = (family, old.or_else(|| base.clone()));
                let name = match derived.entry(key) {
                    Entry::Occupied(e) => e.into_mut(),
                    Entry::Vacant(e) => {
                        let name = self.derive(
                            e.key().1.as_deref(),
                            family,
                            &text,
                            if family == "paragraph" {
                                &paragraph
                            } else {
                                &[]
                            },
                        )?;
                        e.insert(name)
                    },
                };
                self.change(j, &[("text:style-name".into(), Some(name.clone()))])?;
            }
        }
        self.change(i, &changes)
    }
}

/// A formatting assignment to a zero-based position among one kind of drawing.
#[derive(Debug, Clone)]
pub struct Assignment {
    /// Shape or picture.
    pub kind: DrawingKind,
    /// Position among drawings of this kind.
    pub index: usize,
    /// Explicit attributes to change.
    pub format: Format,
}

pub(crate) fn apply(
    source: &[u8],
    sheet: &str,
    assignments: &[Assignment],
    limit: usize,
) -> Result<Vec<u8>> {
    let (xml, spans) = content(source)?;
    let used: BTreeSet<_> = super::automatic_styles(&xml, &spans)
        .1
        .into_iter()
        .collect();
    let mut editor = Editor {
        styles: Styles::new(&xml, &spans),
        used,
        references: References::count(&xml, &spans),
        serial: 0,
        markup: String::new(),
        edits: Vec::new(),
        limit,
    };
    for kind in [DrawingKind::Shape, DrawingKind::Picture] {
        let positions = drawing_spans(&xml, &spans, sheet, kind)?;
        for a in assignments.iter().filter(|a| a.kind == kind) {
            let &i = positions
                .get(a.index)
                .ok_or_else(|| invalid_error("ODS drawing is missing"))?;
            editor.apply(i, &a.format)?;
        }
    }
    editor
        .references
        .prune(&xml, &spans, &mut editor.edits, false);
    if !editor.markup.is_empty() {
        editor
            .edits
            .push(append_automatic_styles(&xml, &spans, editor.markup)?);
    }
    splice_sheet(source, editor.edits, limit)
}

pub(super) fn insert_drawing(
    xml: &str,
    spans: &[Span],
    table: usize,
    element: String,
) -> Result<Splice> {
    let shapes = children(spans, table, TABLE, "shapes");
    if shapes.len() > 1 {
        return invalid("ODS sheet has more than one shapes container");
    }
    match shapes.first() {
        Some(shapes) => {
            let parent = &spans[*shapes];
            insert(xml, parent, parent.close_start, element)
        },
        None => {
            // `table:shapes` precedes the columns and rows (ODF 1.3 9.1.2).
            let at = spans
                .iter()
                .filter(|span| span.parent == Some(table))
                .find(|span| {
                    span.namespace.as_deref() == Some(TABLE)
                        && matches!(
                            span.local.as_str(),
                            "table-column"
                                | "table-columns"
                                | "table-column-group"
                                | "table-header-columns"
                                | "table-row"
                                | "table-row-group"
                                | "table-header-rows"
                                | "table-rows"
                        )
                })
                .map_or(spans[table].close_start, |span| span.start);
            let markup = bind(
                format!("<table:shapes>{element}</table:shapes>"),
                xml,
                "table",
                TABLE,
            );
            insert(xml, &spans[table], at, markup)
        },
    }
}

/// In an empty sheet or shapes container the closing offset lies after
/// the element. Expand its tag so the inserted drawing remains a child.
pub(super) fn insert(xml: &str, parent: &Span, at: usize, body: String) -> Result<Splice> {
    let raw = &xml[parent.start..parent.tag_end];
    if let Some(open) = raw.strip_suffix("/>") {
        let name = StartTag::parse(raw)?.name;
        Ok((
            parent.start..parent.end,
            format!("{open}>{body}</{name}>").into_bytes(),
        ))
    } else {
        Ok((at..at, body.into_bytes()))
    }
}

pub(super) fn release_styles(xml: &str, spans: &[Span], i: usize, edits: &mut Vec<Splice>) {
    let mut references = References::count(xml, spans);
    for key in ["draw:style-name", "draw:text-style-name"] {
        references.release(xml, spans, i, key);
    }
    for (index, _) in descendants(spans, i) {
        references.release(xml, spans, index, "text:style-name");
    }
    references.prune(xml, spans, edits, true);
}

/// Changes to a picture in addition to its drawing properties.
#[derive(Default)]
pub struct Update {
    /// The new title. An explicit empty option removes it.
    pub title: Option<Option<String>>,
    /// The embedded replacement, if any.
    pub resource: Option<crate::document::Resource>,
}

pub(super) fn replace(
    source: &[u8],
    xml: &str,
    spans: &[Span],
    at: usize,
    path: &str,
    mut edits: Vec<Splice>,
    limit: usize,
) -> Result<Vec<u8>> {
    let images = direct(spans, at, DRAW, "image");
    let [i] = images.as_slice() else {
        return Err(litchi_core::Error::Unsupported(
            "the picture has several image representations".into(),
        ));
    };
    let span = &spans[*i];
    let href = crate::advanced::attribute_field(xml, spans, *i, super::XLINK, "href", true)?
        .ok_or_else(|| litchi_core::Error::Unsupported("the picture has no package link".into()))?;
    let old = attribute(xml, span, href.as_bytes())?;
    if old.as_deref() == Some(path) {
        return splice_sheet(source, edits, limit);
    }
    let new = crate::advanced::replace_attribute_value(
        &xml[span.start..span.tag_end],
        &href,
        &litchi_core::xml::escape_xml(path),
    )?;
    edits.push((span.start..span.tag_end, new.into_bytes()));
    let bytes = splice_sheet(source, edits, limit)?;
    litchi_odf_common::package::edit::prune_pictures(bytes, old.as_slice())
}

/// A split can change the position of the new drawing relative to earlier
/// objects in the run. Resolve its unique name after the splice.
pub(super) fn inserted(bytes: &[u8], sheet: &str, kind: DrawingKind, name: &str) -> Result<usize> {
    let (xml, spans) = content(bytes)?;
    for (i, at) in drawing_spans(&xml, &spans, sheet, kind)?
        .into_iter()
        .enumerate()
    {
        if fields::read(&xml, &spans, at, "draw:name")?.as_deref() == Some(name) {
            return Ok(i);
        }
    }
    invalid("the inserted drawing is missing")
}
