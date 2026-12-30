//! Direct formatting of spreadsheet drawings and their text.

pub(crate) mod anchor;
pub(super) mod fields;
pub(crate) mod pictures;
pub use fields::standard_prefixes;

/// Reason for declining edits that require conventional drawing prefixes.
pub const UNUSUAL_PREFIXES: &str = "cannot edit ODS drawing anchors or picture properties because the file uses unusual namespace prefixes";

pub(crate) fn unsupported_prefixes() -> litchi_core::Error {
    litchi_core::Error::Unsupported(UNUSUAL_PREFIXES.into())
}
mod references;
mod removal;
pub use removal::visit_line_drawings;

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

/// How a drawing participates in the worksheet's positional paths.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Role {
    /// A standalone picture or shape.
    Direct,
    /// An image in a frame owned by a chart, control or other object.
    Preview,
    /// A picture inside a group, link or shape.
    Nested,
}

/// Reason for declining picture-only operations on a preview.
pub const PREVIEW: &str = "the picture is an object preview";

pub(super) struct Location {
    pub span: usize,
    pub kind: DrawingKind,
    pub cell: Option<(u32, u32)>,
    pub role: Role,
}

// Multiple draw:image children are representations of one frame. Other
// primary content reserves the original position for the object's preview.
#[inline(never)]
fn frame_role(spans: &[Span], index: usize) -> Option<Role> {
    let mut image = false;
    let mut role = Role::Direct;
    for (_, child) in descendants(spans, index).filter(|(_, s)| s.parent == Some(index)) {
        match (child.namespace.as_deref(), child.local.as_str()) {
            (Some(DRAW), "image") => image = true,
            (Some(DRAW), "contour-polygon" | "contour-path" | "glue-point" | "image-map")
            | (Some(super::SVG), "title" | "desc")
            | (Some(OFFICE), "event-listeners") => {},
            _ => role = Role::Preview,
        }
    }
    image.then_some(role)
}

pub(super) fn picture_frame(spans: &[Span], index: usize) -> bool {
    frame_role(spans, index) == Some(Role::Direct)
}

/// All direct frames with an image keep their original positions. Nested
/// pictures follow them, in document order, for both reads and edits.
pub(super) fn locations<'a>(
    xml: &'a str,
    spans: &'a [Span],
    table: usize,
    positions: &'a BTreeMap<usize, (u32, u32)>,
) -> impl Iterator<Item = Location> + 'a {
    let mut standard = None;
    let mut frames = descendants(spans, table).filter_map(move |(index, span)| {
        if span.namespace.as_deref() != Some(DRAW) {
            return None;
        }
        let (kind, mut role) = match span.local.as_str() {
            "frame" => (DrawingKind::Picture, frame_role(spans, index)?),
            "custom-shape" | "rect" | "ellipse" => (DrawingKind::Shape, Role::Direct),
            _ => return None,
        };
        let mut parent = span.parent?;
        let cell = loop {
            let owner = &spans[parent];
            if is_element(owner, TABLE, "shapes") && owner.parent == Some(table) {
                break None;
            }
            if is_element(owner, TABLE, "table-cell") {
                break Some(*positions.get(&parent)?);
            }
            if kind != DrawingKind::Picture
                || role == Role::Preview
                || owner.namespace.as_deref() != Some(DRAW)
                || !matches!(
                    owner.local.as_str(),
                    "g" | "a" | "custom-shape" | "rect" | "ellipse"
                )
                || !*standard.get_or_insert_with(|| standard_prefixes(xml))
            {
                return None;
            }
            role = Role::Nested;
            parent = owner.parent?;
        };
        Some(Location {
            span: index,
            kind,
            cell,
            role,
        })
    });
    let mut deferred = std::collections::VecDeque::new();
    std::iter::from_fn(move || {
        for frame in frames.by_ref() {
            if frame.role != Role::Nested {
                return Some(frame);
            }
            deferred.push_back(frame);
        }
        deferred.pop_front()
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
        let style_attribute = |s: &Span, key: &str| {
            if let Some(tag) = tags.get(s.start) {
                tag_parts(tag)
                    .ok()?
                    .1
                    .into_iter()
                    .find(|(k, _)| k == key)
                    .map(|(_, v)| v)
            } else {
                attribute(xml, s, key.as_bytes()).ok().flatten()
            }
        };
        for (i, s) in spans.iter().enumerate() {
            if is_element(s, STYLE, "style")
                && s.parent
                    .is_some_and(|p| is_element(&spans[p], OFFICE, "automatic-styles"))
                && let Some(family) = style_attribute(s, "style:family")
                && let Some(name) = style_attribute(s, "style:name")
            {
                by_name.insert(format!("{family}:{name}"), i);
            } else if is_element(s, STYLE, "font-face")
                && s.parent
                    .is_some_and(|p| is_element(&spans[p], OFFICE, "font-face-decls"))
                && let Some(name) = style_attribute(s, "style:name")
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

    fn overlay(&self, i: usize, key: &[u8], family: &str, result: &mut Format) -> Result<()> {
        let Some(name) = attribute(self.xml, &self.spans[i], key)? else {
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
                            attribute(self.xml, &self.spans[face], b"svg:font-family")?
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
        self.overlay(i, b"draw:style-name", "graphic", &mut base)?;
        self.overlay(i, b"draw:text-style-name", "paragraph", &mut base)?;
        let mut common: Option<Format> = None;
        for (p, _) in descendants(self.spans, i).filter(|(_, s)| is_element(s, TEXT, "p")) {
            let mut style = base.clone();
            self.overlay(p, b"text:style-name", "paragraph", &mut style)?;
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
                    self.overlay(j, b"text:style-name", "text", &mut run)?;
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
    let (features, formats) = read_with_roles(xml, sheet)?;
    Ok((features, formats.into_iter().map(|(_, f)| f).collect()))
}

/// Read the drawing roles and formatting in the same order as the sheet features.
///
/// # Errors
/// Returns an error for malformed content or a missing sheet.
pub fn read_with_roles(xml: &str, sheet: &str) -> Result<(Features, Vec<(Role, Format)>)> {
    read_with_roles_and_maps(
        xml,
        sheet,
        xml.contains(":map") && super::map_namespaces(xml, None),
    )
}

/// Read drawing roles and formatting with the package-wide decision about standalone style maps.
///
/// # Errors
/// Returns an error for malformed content or a missing sheet.
pub fn read_with_roles_and_maps(
    xml: &str,
    sheet: &str,
    import_maps: bool,
) -> Result<(Features, Vec<(Role, Format)>)> {
    let (features, frames) = read_frames(xml, sheet, import_maps)?;
    Ok((
        features,
        frames.into_iter().map(|f| (f.role, f.format)).collect(),
    ))
}

/// A drawing's formatting and the source of its first image representation.
#[derive(Debug)]
pub struct Frame {
    /// Whether the drawing is direct, nested or a replacement image.
    pub role: Role,
    /// Explicit formatting of the frame.
    pub format: Format,
    /// Encoded contents of the image's office:binary-data in the input XML.
    pub inline: Option<std::ops::Range<usize>>,
}

/// Read styles and retain inline image locations without decoding pictures.
///
/// # Errors
/// Returns an error for malformed content or a missing sheet.
pub fn read_frames(xml: &str, sheet: &str, import_maps: bool) -> Result<(Features, Vec<Frame>)> {
    let spans = scan(xml)?;
    let mut positions = Vec::new();
    let features = read_spans(xml, &spans, sheet, &mut positions, import_maps)?;
    let mut formats = Vec::with_capacity(positions.len());
    if !positions.is_empty() {
        let styles = Styles::new(xml, &spans);
        for (i, role) in positions {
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
                    && let Some(link) = attribute(xml, &spans[p], b"xlink:href")?
                {
                    format.push((Attr::Link, link));
                    break;
                }
                parent = spans[p].parent;
            }
            if tag.contains(":transform")
                && let Some(value) = attribute(xml, &spans[i], b"draw:transform")?
            {
                format.push((Attr::Transform, value));
            }
            if tag.contains(":end-") {
                for key in [Attr::EndX, Attr::EndY] {
                    if let Some(v) = attribute(xml, &spans[i], key.as_str().as_bytes())? {
                        format.push((key, v));
                    }
                }
            }
            let inline = descendants(&spans, i)
                .find(|(_, s)| s.parent == Some(i) && is_element(s, DRAW, "image"))
                .and_then(|(image, _)| {
                    descendants(&spans, image).find(|(_, s)| {
                        s.parent == Some(image) && is_element(s, OFFICE, "binary-data")
                    })
                })
                .map(|(_, s)| s.tag_end..s.close_start);
            formats.push(Frame {
                role,
                format,
                inline,
            });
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
    standard: bool,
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
        attribute(xml, &spans[i], k.as_bytes())
            .ok()
            .flatten()
            .as_deref()
            .and_then(super::length_cm)
            .unwrap_or_default()
    };
    let initial = [length("svg:x"), length("svg:y")];
    let old = attribute(xml, &spans[i], b"draw:transform")?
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
        let mut xml = copy_with_tags(
            &self.styles.tags,
            source,
            family,
            parent,
            &name,
            (attrs, paragraph),
            "style",
        )?;
        for (prefix, uri) in [("draw", DRAW), ("style", STYLE), ("fo", FO)] {
            if !xml
                .split_once('>')
                .is_some_and(|(tag, _)| tag.contains(&format!("xmlns:{prefix}=")))
            {
                xml = if self.standard && source_index.is_none() {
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
        for (key, _) in changes {
            if !self.standard
                && attribute(self.styles.xml, span, key.as_bytes())?.is_none()
                && fields::has_alias(self.styles.xml, self.styles.spans, i, key)?
            {
                return Err(unsupported_prefixes());
            }
            self.references.release(self.styles.xml, span, key);
        }
        let raw = &self.styles.xml[span.start..span.tag_end];
        let tag = StartTag::parse(raw)?.write(changes, raw.ends_with("/>"), false);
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
                if attribute(xml, &spans[i], b"table:end-cell-address")?.is_some() {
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
            let base = attribute(xml, &spans[i], b"draw:style-name")?;
            let name = self.derive(base.as_deref(), "graphic", &graphic, &[])?;
            changes.push(("draw:style-name".into(), Some(name)));
        }
        if !text.is_empty() || !paragraph.is_empty() {
            let base = attribute(xml, &spans[i], b"draw:text-style-name")?;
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
                let old = attribute(xml, s, b"text:style-name")?;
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
    standard: bool,
    limit: usize,
) -> Result<Vec<u8>> {
    let (xml, spans) = content(source)?;
    let used: BTreeSet<_> = super::automatic_styles(&xml, &spans)
        .1
        .into_iter()
        .collect();
    let mut editor = Editor {
        standard,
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
            let at = positions
                .get(a.index)
                .ok_or_else(|| invalid_error("ODS drawing is missing"))?;
            editor.standard = standard && at.role != Role::Preview;
            if at.role == Role::Preview
                && a.format.iter().any(|(attr, _)| {
                    matches!(
                        attr,
                        Attr::Transform | Attr::Brightness | Attr::Contrast | Attr::Clip
                    )
                })
            {
                return Err(litchi_core::Error::Unsupported(PREVIEW.into()));
            }
            editor.apply(at.span, &a.format)?;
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
            let markup = shapes_markup(xml, &element);
            insert(xml, &spans[table], at, markup)
        },
    }
}

fn shapes_markup(xml: &str, element: &str) -> String {
    bind(
        format!("<table:shapes>{element}</table:shapes>"),
        xml,
        "table",
        TABLE,
    )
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
        references.release(xml, &spans[i], key);
    }
    for (_, s) in descendants(spans, i) {
        references.release(xml, s, "text:style-name");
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
    let href = "xlink:href";
    let old = attribute(xml, span, href.as_bytes())?;
    if old.is_none() {
        return Err(litchi_core::Error::Unsupported(
            "the picture has no package link".into(),
        ));
    }
    if old.as_deref() == Some(path) {
        return splice_sheet(source, edits, limit);
    }
    let new = crate::advanced::replace_attribute_value(
        &xml[span.start..span.tag_end],
        href,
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
        if attribute(&xml, &spans[at.span], b"draw:name")?.as_deref() == Some(name) {
            return Ok(i);
        }
    }
    invalid("the inserted drawing is missing")
}
