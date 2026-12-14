//! Partial edits to the preset shapes shared by the two Excel packages.

pub mod plot;

use litchi_core::xml::escape_xml;
use std::ops::Range;

/// Uniform text and appearance assignments to one worksheet drawing object.
/// An absent field preserves the original local property and its inheritance.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct Appearance {
    /// The non-visual title of a picture.
    pub title: Option<String>,
    /// Picture anchoring where marker offsets alone prove the frame geometry.
    /// A change across grid cells needs an explicit placement instead.
    pub anchor_mode: Option<String>,
    /// Preset shape geometry.
    pub geometry: Option<String>,
    /// Single-paragraph shape text.
    pub text: Option<String>,
    /// Solid fill, or explicit no fill.
    pub fill: Option<Option<[u8; 3]>>,
    /// Solid outline and optional width in EMUs, or no outline.
    pub line: Option<Option<Outline>>,
    /// Text typeface.
    pub font: Option<String>,
    /// Text size in hundredths of a point.
    pub size: Option<u32>,
    /// Bold text.
    pub bold: Option<bool>,
    /// Italic text.
    pub italic: Option<bool>,
    /// Underline token: none, single or double.
    pub underline: Option<String>,
    /// Text color.
    pub color: Option<[u8; 3]>,
    /// Horizontal paragraph alignment.
    pub align: Option<String>,
    /// Vertical alignment.
    pub valign: Option<String>,
    /// Left, top, right and bottom insets in EMUs.
    pub margin: Option<[i64; 4]>,
}

/// An explicit solid shape outline.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Outline {
    /// Stroke color.
    pub rgb: [u8; 3],
    /// Line width in EMUs. An absent value preserves the existing width.
    pub width: Option<i64>,
}

/// The drawing cannot be modified without an ambiguous or lossy rewrite.
#[derive(Clone, Copy, Debug, thiserror::Error)]
#[error("unsupported or ambiguous worksheet drawing markup")]
pub struct Unsupported;

type Result<T> = std::result::Result<T, Unsupported>;

/// A bounded, edit-only index of a spreadsheet drawing. Hosts supply the
/// original element offsets from their own checked XML reader.
#[derive(Default)]
pub struct Layout {
    stack: Vec<Node>,
    root: Option<Node>,
    count: usize,
    cursor: usize,
    main: bool,
    drawing: bool,
    chart: bool,
}

#[derive(Default)]
struct Node {
    name: String,
    attrs: Vec<(String, String)>,
    start: usize,
    content: usize,
    close: usize,
    end: usize,
    children: Vec<Node>,
    changed: bool,
    removed: bool,
    replacement: Option<String>,
    text: Option<String>,
}

impl Layout {
    /// Index a start or empty tag with decoded, duplicate-checked attributes.
    pub fn open(
        &mut self,
        span: Range<usize>,
        name: String,
        attrs: Vec<(String, String)>,
        empty: bool,
    ) -> Result<()> {
        if span.start < self.cursor
            || span.end <= span.start
            || self.stack.len() >= 64
            || self.count >= 100_000
        {
            return Err(Unsupported);
        }
        self.count += 1;
        self.cursor = span.end;
        for (key, value) in &attrs {
            let namespace = match key.as_str() {
                "xmlns:c" => Some((
                    "http://schemas.openxmlformats.org/drawingml/2006/chart",
                    &mut self.chart,
                )),
                "xmlns:xdr" => Some((
                    "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
                    &mut self.drawing,
                )),
                "xmlns:a" => Some((
                    "http://schemas.openxmlformats.org/drawingml/2006/main",
                    &mut self.main,
                )),
                _ => None,
            };
            if let Some((expected, seen)) = namespace {
                if value != expected {
                    return Err(Unsupported);
                }
                if self.stack.is_empty() {
                    *seen = true;
                }
            }
        }
        let node = Node {
            name,
            attrs,
            start: span.start,
            content: span.end,
            close: span.end,
            end: span.end,
            ..Node::default()
        };
        if empty {
            self.append(node)
        } else {
            self.stack.push(node);
            Ok(())
        }
    }

    /// Supply one decoded text or character-reference event. Only text runs
    /// need a separate semantic value for comparisons before replacement.
    pub fn characters(&mut self, text: &str) {
        if let Some(tag) = self.stack.last_mut()
            && tag.name.rsplit(':').next() == Some("t")
        {
            tag.text.get_or_insert_with(String::new).push_str(text);
        }
    }

    /// Validate the namespace scope of a drawing or chart before modification.
    /// Existing projections keep their original lexical names and parser.
    pub fn check_edit(&mut self) -> Result<()> {
        if !self.stack.is_empty() {
            return Err(Unsupported);
        }
        let root = self.root.as_mut().ok_or(Unsupported)?;
        root.resolve(&mut Vec::new(), None, false)
    }

    /// Index the end tag paired by the host reader.
    pub fn close(&mut self, span: Range<usize>) -> Result<()> {
        if span.start < self.cursor || span.end <= span.start {
            return Err(Unsupported);
        }
        self.cursor = span.end;
        let mut node = self.stack.pop().ok_or(Unsupported)?;
        node.close = span.start;
        node.end = span.end;
        self.append(node)
    }

    fn append(&mut self, node: Node) -> Result<()> {
        if let Some(parent) = self.stack.last_mut() {
            parent.children.push(node);
        } else if self.root.replace(node).is_some() {
            return Err(Unsupported);
        }
        Ok(())
    }

    /// Apply assignments at a unique top-level non-visual ID. Group members,
    /// linked text, rich paragraphs and unrecognized geometry are not flattened.
    pub fn apply(
        self,
        bytes: &[u8],
        id: u32,
        change: &Appearance,
        maximum: usize,
    ) -> Result<Option<Vec<u8>>> {
        if !self.stack.is_empty() || bytes.len() > maximum || self.cursor > bytes.len() || id == 0 {
            return Err(Unsupported);
        }
        let mut layout = self;
        layout.check_edit()?;
        let mut root = layout.root.ok_or(Unsupported)?;
        if root.name != "xdr:wsDr" || !layout.drawing || root.matches_id(id) != 1 {
            return Err(Unsupported);
        }
        for anchor in &mut root.children {
            if !matches!(
                anchor.name.as_str(),
                "xdr:twoCellAnchor" | "xdr:oneCellAnchor" | "xdr:absoluteAnchor"
            ) || anchor.matches_id(id) == 0
            {
                continue;
            }
            if !layout.main && !anchor.attrs.iter().any(|(key, _)| key == "xmlns:a") {
                return Err(Unsupported);
            }
            let picture = change.title.is_some() || change.anchor_mode.is_some();
            let (name, nv) = if picture {
                ("xdr:pic", "xdr:nvPicPr")
            } else {
                ("xdr:sp", "xdr:nvSpPr")
            };
            if anchor.children.iter().any(|c| {
                !matches!(
                    c.name.as_str(),
                    "xdr:from" | "xdr:to" | "xdr:ext" | "xdr:pos" | "xdr:clientData"
                ) && c.name != name
            }) {
                return Err(Unsupported);
            }
            let object = anchor.required(name)?;
            let identity = object.required(nv)?.required("xdr:cNvPr")?;
            if identity.attr("id") != Some(id.to_string().as_str()) {
                return Err(Unsupported);
            }
            if picture {
                if change
                    != &(Appearance {
                        title: change.title.clone(),
                        anchor_mode: change.anchor_mode.clone(),
                        ..Appearance::default()
                    })
                {
                    return Err(Unsupported);
                }
                if let Some(title) = &change.title {
                    if !valid_text(title) {
                        return Err(Unsupported);
                    }
                    identity.set("title", title.clone());
                }
                if let Some(mode) = &change.anchor_mode {
                    anchor.picture_mode(mode, bytes)?;
                }
            } else {
                change.apply(object, bytes)?;
            }
            let mut result = Vec::with_capacity(bytes.len());
            result.extend_from_slice(&bytes[..anchor.start]);
            anchor.emit(bytes, &mut result)?;
            result.extend_from_slice(&bytes[anchor.end..]);
            if result.len() > maximum {
                return Err(Unsupported);
            }
            return Ok((result != bytes).then_some(result));
        }
        Err(Unsupported)
    }
}

impl Node {
    // Resolve names against the decoded declarations at each start tag.
    // The splice writer inserts conventional qualified names. Reject aliases
    // on chart/drawing vocabulary where a separate lexical reader or editor
    // would disagree, instead of treating that element as missing.
    fn resolve<'a>(
        &'a mut self,
        bindings: &mut Vec<(&'a str, &'a str)>,
        parent: Option<&str>,
        in_extension: bool,
    ) -> Result<()> {
        let outer = bindings.len();
        for (key, value) in &self.attrs {
            if key == "xmlns" {
                bindings.push(("", value));
            } else if let Some(prefix) = key.strip_prefix("xmlns:") {
                bindings.push((prefix, value));
            }
        }
        let (prefix, local) = self.name.split_once(':').unwrap_or(("", &self.name));
        let uri = bindings
            .iter()
            .rev()
            .find(|(p, _)| *p == prefix)
            .map(|(_, v)| *v);
        let canonical = match uri {
            Some("http://schemas.openxmlformats.org/drawingml/2006/main") => Some("a"),
            Some("http://schemas.openxmlformats.org/drawingml/2006/chart") => Some("c"),
            Some("http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing") => {
                Some("xdr")
            },
            Some("http://schemas.openxmlformats.org/markup-compatibility/2006")
                if local == "AlternateContent" =>
            {
                // Excel emits an unrelated chart style choice at the root.
                // Any other choice can hide a frame, series or style child.
                if parent != Some("c:chartSpace")
                    || self.children.iter().any(|branch| {
                        !matches!(branch.name.rsplit(':').next(), Some("Choice" | "Fallback"))
                            || branch.children.iter().any(|child| {
                                child.name.rsplit(':').next() != Some("style")
                                    || !child.children.is_empty()
                            })
                    })
                {
                    return Err(Unsupported);
                }
                None
            },
            Some("http://schemas.openxmlformats.org/markup-compatibility/2006")
                if matches!(local, "Choice" | "Fallback")
                    && parent.is_some_and(|p| p.rsplit(':').next() == Some("AlternateContent")) =>
            {
                None
            },
            Some("http://schemas.microsoft.com/office/drawing/2007/8/2/chart")
                if local == "style" =>
            {
                None
            },
            // Unknown extension payloads are copied intact. Outside an
            // extension, a foreign name may shadow a projected local name.
            Some(_) if in_extension => None,
            _ => return Err(Unsupported),
        };
        if let Some(key) = canonical {
            if prefix != key {
                // Shape text is replaced in the original start/end pair.
                // Canonicalizing its lookup key cannot alter either tag.
                if key == "a" && local == "t" && parent == Some("a:r") {
                    self.name = "a:t".into();
                } else {
                    return Err(Unsupported);
                }
            }
        } else if matches!(prefix, "a" | "c" | "xdr") {
            return Err(Unsupported);
        }
        let extension = in_extension || matches!(self.name.as_str(), "a:ext" | "c:ext" | "xdr:ext");
        for child in &mut self.children {
            child.resolve(bindings, Some(&self.name), extension)?;
        }
        bindings.truncate(outer);
        Ok(())
    }

    fn coordinate(&self, key: &str, positive: bool) -> Result<i64> {
        let value = self.attr(key).ok_or(Unsupported)?;
        if !value.bytes().all(|b| b.is_ascii_digit()) {
            return Err(Unsupported);
        }
        let number = value.parse::<i64>().map_err(|_| Unsupported)?;
        if number > 27_273_042_316_900 || (positive && number == 0) {
            return Err(Unsupported);
        }
        Ok(number)
    }

    // A1 is the only origin independent of row heights and rendered column
    // widths. Within that cell a marker is an exact distance in EMUs.
    fn origin_offset(&mut self, bytes: &[u8]) -> Result<(i64, i64)> {
        let mut component = |name| -> Result<i64> {
            let tag = self.required(name)?;
            let raw = bytes.get(tag.content..tag.close).ok_or(Unsupported)?;
            if !raw.iter().all(u8::is_ascii_digit) {
                return Err(Unsupported);
            }
            std::str::from_utf8(raw)
                .map_err(|_| Unsupported)?
                .parse::<u32>()
                .map(i64::from)
                .map_err(|_| Unsupported)
        };
        if component("xdr:col")? != 0 || component("xdr:row")? != 0 {
            return Err(Unsupported);
        }
        Ok((component("xdr:colOff")?, component("xdr:rowOff")?))
    }

    fn picture_mode(&mut self, mode: &str, bytes: &[u8]) -> Result<()> {
        let name = match mode {
            "twoCell" => "xdr:twoCellAnchor",
            "oneCell" => "xdr:oneCellAnchor",
            "absolute" => "xdr:absoluteAnchor",
            _ => return Err(Unsupported),
        };
        if name == self.name {
            return Ok(());
        }
        if mode == "twoCell" || self.name == "xdr:absoluteAnchor" {
            return Err(Unsupported);
        }
        let transform = self
            .required("xdr:pic")?
            .required("xdr:spPr")?
            .required("a:xfrm")?;
        let ext = transform.required("a:ext")?;
        let (cx, cy) = (ext.coordinate("cx", true)?, ext.coordinate("cy", true)?);
        let off = transform.required("a:off")?;
        let origin = (off.coordinate("x", false)?, off.coordinate("y", false)?);
        // A stored transform can be stale after resizing the grid. Never
        // substitute it for the coordinates the renderer obtains from markers.
        let (x, y) = self.required("xdr:from")?.origin_offset(bytes)?;
        if origin != (x, y) {
            return Err(Unsupported);
        }
        if self.name == "xdr:twoCellAnchor" {
            let to = self.required("xdr:to")?;
            let (right, bottom) = to.origin_offset(bytes)?;
            if (right - x, bottom - y) != (cx, cy) {
                return Err(Unsupported);
            }
            to.removed = true;
            if self.position("xdr:ext")?.is_some() {
                return Err(Unsupported);
            }
        } else {
            if self.position("xdr:to")?.is_some() {
                return Err(Unsupported);
            }
            let old = self.required("xdr:ext")?;
            if (cx, cy) != (old.coordinate("cx", true)?, old.coordinate("cy", true)?) {
                return Err(Unsupported);
            }
        }
        if self.position("xdr:pos")?.is_some() {
            return Err(Unsupported);
        }
        if mode == "absolute" {
            self.required("xdr:from")?.removed = true;
            let pos = self.ensure("xdr:pos", &["xdr:ext", "xdr:pic"])?;
            pos.set("x", x.to_string());
            pos.set("y", y.to_string());
        }
        let extent = self.ensure("xdr:ext", &["xdr:pic"])?;
        extent.set("cx", cx.to_string());
        extent.set("cy", cy.to_string());
        self.name = name.into();
        self.changed = true;
        self.attrs.retain(|(key, _)| key != "editAs");
        Ok(())
    }

    fn attr(&self, key: &str) -> Option<&str> {
        self.attrs
            .iter()
            .find(|(k, _)| k == key)
            .map(|(_, v)| v.as_str())
    }
    fn set(&mut self, key: &str, value: String) {
        if self.attr(key) == Some(value.as_str()) {
            return;
        }
        if let Some((_, v)) = self.attrs.iter_mut().find(|(k, _)| k == key) {
            *v = value;
        } else {
            self.attrs.push((key.into(), value));
        }
        self.changed = true;
    }
    fn matches_id(&self, id: u32) -> usize {
        let found =
            self.name == "xdr:cNvPr" && self.attr("id").is_some_and(|s| s.parse::<u32>() == Ok(id));
        usize::from(found)
            + self
                .children
                .iter()
                .map(|child| child.matches_id(id))
                .sum::<usize>()
    }
    fn position(&self, name: &str) -> Result<Option<usize>> {
        let mut found = self
            .children
            .iter()
            .enumerate()
            .filter(|(_, c)| c.name == name);
        let first = found.next().map(|(i, _)| i);
        if found.next().is_some() {
            return Err(Unsupported);
        }
        Ok(first)
    }
    fn required(&mut self, name: &str) -> Result<&mut Node> {
        let at = self.position(name)?.ok_or(Unsupported)?;
        Ok(&mut self.children[at])
    }
    fn ensure(&mut self, name: &str, before: &[&str]) -> Result<&mut Node> {
        let at = if let Some(i) = self.position(name)? {
            i
        } else {
            let i = self
                .children
                .iter()
                .position(|child| before.contains(&child.name.as_str()))
                .unwrap_or(self.children.len());
            self.children.insert(
                i,
                Node {
                    name: name.into(),
                    changed: true,
                    ..Node::default()
                },
            );
            i
        };
        Ok(&mut self.children[at])
    }
    fn emit(&self, xml: &[u8], out: &mut Vec<u8>) -> Result<()> {
        if self.removed {
            return Ok(());
        }
        let empty = self.content == self.end;
        let rebuild =
            self.changed || (empty && (!self.children.is_empty() || self.replacement.is_some()));
        if rebuild {
            out.push(b'<');
            out.extend_from_slice(self.name.as_bytes());
            for (key, value) in &self.attrs {
                out.extend_from_slice(format!(" {key}=\"{}\"", escape_xml(value)).as_bytes());
            }
            out.push(b'>');
        } else {
            out.extend_from_slice(xml.get(self.start..self.content).ok_or(Unsupported)?);
        }
        if let Some(text) = &self.replacement {
            out.extend_from_slice(escape_xml(text).as_bytes());
        } else {
            let mut pos = self.content;
            for child in &self.children {
                if child.end != 0 {
                    out.extend_from_slice(xml.get(pos..child.start).ok_or(Unsupported)?);
                    pos = child.end;
                }
                child.emit(xml, out)?;
            }
            out.extend_from_slice(xml.get(pos..self.close).ok_or(Unsupported)?);
        }
        if rebuild {
            out.extend_from_slice(format!("</{}>", self.name).as_bytes());
        } else {
            out.extend_from_slice(xml.get(self.close..self.end).ok_or(Unsupported)?);
        }
        Ok(())
    }

    fn paint(&mut self, color: Option<[u8; 3]>, before: &[&str]) -> Result<()> {
        let mut fills = self.children.iter_mut().filter(|c| {
            matches!(
                c.name.as_str(),
                "a:solidFill"
                    | "a:noFill"
                    | "a:gradFill"
                    | "a:blipFill"
                    | "a:pattFill"
                    | "a:grpFill"
            )
        });
        let tag = if color.is_some() {
            "a:solidFill"
        } else {
            "a:noFill"
        };
        if let Some(node) = fills.next() {
            if fills.next().is_some()
                || !matches!(node.name.as_str(), "a:solidFill" | "a:noFill")
                || node.children.len() > 1
                || node.children.iter().any(|c| {
                    !matches!(c.name.as_str(), "a:srgbClr" | "a:schemeClr")
                        || !c.children.is_empty()
                })
            {
                return Err(Unsupported);
            }
            if node.name != tag || node.children.first().is_some_and(|c| c.name != "a:srgbClr") {
                node.name = tag.into();
                node.changed = true;
                node.replacement = Some(String::new());
                if let Some([r, g, b]) = color {
                    node.replacement = None;
                    node.children.clear();
                    let mut new = Node {
                        name: "a:srgbClr".into(),
                        changed: true,
                        ..Node::default()
                    };
                    new.set("val", format!("{r:02X}{g:02X}{b:02X}"));
                    node.children.push(new);
                    node.content = node.close;
                }
                return Ok(());
            }
        }
        let fill = self.ensure(tag, before)?;
        if let Some([r, g, b]) = color {
            let rgb = fill.ensure("a:srgbClr", &[])?;
            let spelling = format!("{r:02X}{g:02X}{b:02X}");
            if !rgb
                .attr("val")
                .is_some_and(|v| v.eq_ignore_ascii_case(&spelling))
            {
                rgb.set("val", spelling);
            }
        }
        Ok(())
    }
}

fn valid_text(text: &str) -> bool {
    text.len() <= 32767
        && text
            .chars()
            .all(|c| c >= ' ' && c != '\u{fffe}' && c != '\u{ffff}')
}

impl Appearance {
    fn apply(&self, sp: &mut Node, bytes: &[u8]) -> Result<()> {
        if sp.attr("textlink").is_some_and(|v| !v.is_empty())
            || sp.children.iter().any(|n| {
                !matches!(
                    n.name.as_str(),
                    "xdr:nvSpPr" | "xdr:spPr" | "xdr:style" | "xdr:txBody" | "xdr:extLst"
                )
            })
        {
            return Err(Unsupported);
        }
        let props = sp.required("xdr:spPr")?;
        if let Some(geometry) = &self.geometry {
            if !matches!(
                geometry.as_str(),
                "rect"
                    | "roundRect"
                    | "ellipse"
                    | "diamond"
                    | "triangle"
                    | "hexagon"
                    | "octagon"
                    | "star5"
                    | "rightArrow"
                    | "leftArrow"
                    | "heart"
                    | "parallelogram"
                    | "trapezoid"
                    | "pentagon"
                    | "chevron"
            ) {
                return Err(Unsupported);
            }
            let preset = props.required("a:prstGeom")?;
            if preset
                .children
                .iter()
                .any(|child| child.name != "a:avLst" || !child.children.is_empty())
            {
                return Err(Unsupported);
            }
            preset.set("prst", geometry.clone());
        }
        let trailing = [
            "a:effectLst",
            "a:effectDag",
            "a:scene3d",
            "a:sp3d",
            "a:extLst",
        ];
        if let Some(fill) = self.fill {
            props.paint(
                fill,
                &[
                    "a:ln",
                    "a:effectLst",
                    "a:effectDag",
                    "a:scene3d",
                    "a:sp3d",
                    "a:extLst",
                ],
            )?;
        }
        if let Some(line) = self.line {
            let ln = props.ensure("a:ln", &trailing)?;
            if let Some(width) = line.and_then(|l| l.width) {
                if !(0..=20_116_800).contains(&width) {
                    return Err(Unsupported);
                }
                ln.set("w", width.to_string());
            }
            ln.paint(
                line.map(|l| l.rgb),
                &[
                    "a:prstDash",
                    "a:custDash",
                    "a:round",
                    "a:bevel",
                    "a:miter",
                    "a:headEnd",
                    "a:tailEnd",
                    "a:extLst",
                ],
            )?;
        }
        let font = self.size.is_some()
            || self.bold.is_some()
            || self.italic.is_some()
            || self.color.is_some()
            || self.underline.is_some()
            || self.font.is_some();
        if !font
            && self.text.is_none()
            && self.align.is_none()
            && self.valign.is_none()
            && self.margin.is_none()
        {
            return Ok(());
        }
        let body = sp.ensure("xdr:txBody", &["xdr:extLst"])?;
        let properties = body.ensure("a:bodyPr", &["a:lstStyle", "a:p"])?;
        if let Some(v) = &self.valign {
            properties.set(
                "anchor",
                match v.as_str() {
                    "top" => "t",
                    "middle" => "ctr",
                    "bottom" => "b",
                    _ => return Err(Unsupported),
                }
                .into(),
            );
        }
        if let Some(insets) = self.margin {
            for (name, value) in ["lIns", "tIns", "rIns", "bIns"].into_iter().zip(insets) {
                if !(0..=51_206_400).contains(&value) {
                    return Err(Unsupported);
                }
                properties.set(name, value.to_string());
            }
        }
        let p = body.ensure("a:p", &[])?;
        if p.children
            .iter()
            .any(|c| !matches!(c.name.as_str(), "a:pPr" | "a:r" | "a:endParaRPr"))
        {
            return Err(Unsupported);
        }
        if let Some(a) = &self.align {
            p.ensure("a:pPr", &["a:r", "a:endParaRPr"])?.set(
                "algn",
                match a.as_str() {
                    "left" => "l",
                    "right" => "r",
                    "center" => "ctr",
                    "justify" => "just",
                    _ => return Err(Unsupported),
                }
                .into(),
            );
        }
        if !font && self.text.is_none() {
            return Ok(());
        }
        let r = p.ensure("a:r", &["a:endParaRPr"])?;
        let t = r.ensure("a:t", &[])?;
        if !t.children.is_empty() {
            return Err(Unsupported);
        }
        if let Some(value) = &self.text {
            if !valid_text(value) {
                return Err(Unsupported);
            }
            let current = bytes.get(t.content..t.close).ok_or(Unsupported)?;
            if t.text.as_deref() != Some(value) && current != escape_xml(value).as_bytes() {
                t.replacement = Some(value.clone());
            }
        } else if t.content == t.close {
            return Err(Unsupported);
        }
        if !font {
            return Ok(());
        }
        let style = r.ensure("a:rPr", &["a:t"])?;
        if let Some(size) = self.size {
            if !(100..=400000).contains(&size) {
                return Err(Unsupported);
            }
            style.set("sz", size.to_string());
        }
        for (key, value) in [("b", self.bold), ("i", self.italic)] {
            if let Some(v) = value {
                let same = matches!(
                    (v, style.attr(key)),
                    (true, Some("1" | "true")) | (false, Some("0" | "false"))
                );
                if !same {
                    style.set(key, u8::from(v).to_string());
                }
            }
        }
        if let Some(u) = &self.underline {
            style.set(
                "u",
                match u.as_str() {
                    "single" => "sng",
                    "double" => "dbl",
                    "none" => "none",
                    _ => return Err(Unsupported),
                }
                .into(),
            );
        }
        if let Some(rgb) = self.color {
            style.paint(
                Some(rgb),
                &[
                    "a:effectLst",
                    "a:effectDag",
                    "a:highlight",
                    "a:uLnTx",
                    "a:uLn",
                    "a:uFillTx",
                    "a:uFill",
                    "a:latin",
                    "a:ea",
                    "a:cs",
                    "a:sym",
                    "a:hlinkClick",
                    "a:hlinkMouseOver",
                    "a:rtl",
                    "a:extLst",
                ],
            )?;
        }
        if let Some(name) = &self.font {
            if !valid_text(name) || name.trim().is_empty() || name.encode_utf16().count() > 255 {
                return Err(Unsupported);
            }
            style
                .ensure(
                    "a:latin",
                    &[
                        "a:ea",
                        "a:cs",
                        "a:sym",
                        "a:hlinkClick",
                        "a:hlinkMouseOver",
                        "a:rtl",
                        "a:extLst",
                    ],
                )?
                .set("typeface", name.clone());
        }
        Ok(())
    }
}
