//! Wordprocessing shapes share their anchor with pictures. Edit the selected
//! frame in the original paragraph so undo also restores unmodeled markup.

use super::{
    Arc, Conformance, Edit, ElementPath, ElementStep, Error, Event, Position, ReaderOrigin,
    Refusal, Result, picture, refusal, validate_authored_text,
};
use crate::drawing::ShapeChange;
use crate::part_scan::{Child, Tree, escape, rewrite_children, scan, scan_qualified};
use crate::picture_spans::with_attribute;
use litchi_drawingml::lexical::percentage;

const WP14: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";
const WPS: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const FILLS: &[&str] = &[
    "noFill",
    "solidFill",
    "gradFill",
    "blipFill",
    "pattFill",
    "grpFill",
];
#[rustfmt::skip]
const SHAPE: &[&str] = &[
    "xfrm", "prstGeom", "custGeom", "noFill", "solidFill", "gradFill", "blipFill", "pattFill",
    "grpFill", "ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst",
];
#[rustfmt::skip]
const LINE: &[&str] = &[
    "noFill", "solidFill", "gradFill", "pattFill", "prstDash", "custDash", "round", "bevel",
    "miter", "headEnd", "tailEnd", "extLst",
];
const COLORS: &[&str] = &[
    "srgbClr",
    "schemeClr",
    "sysClr",
    "prstClr",
    "scrgbClr",
    "hslClr",
];
const FIT: &[&str] = &["noAutofit", "normAutofit", "spAutoFit"];

fn invalid() -> Error {
    refusal(Refusal::InvalidPropertyValue)
}
fn location(reason: &'static str) -> Error {
    crate::Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedTarget,
        "edit drawing",
        reason,
    )
    .into()
}
fn unsupported() -> Error {
    refusal(Refusal::ComplexContent)
}

mod alternate;

type Edits = Vec<(std::ops::Range<usize>, Vec<u8>)>;

fn bound(tree: &Tree, mut i: usize, prefix: &[u8], ns: &str) -> bool {
    loop {
        let el = &tree.elements[i];
        if let Some((_, uri)) = el
            .declarations
            .iter()
            .find(|(key, _)| key.as_deref().unwrap_or_default() == prefix)
        {
            return uri == ns.as_bytes();
        }
        let Some(parent) = el.parent else {
            return false;
        };
        i = parent;
    }
}

fn check(tree: &Tree, i: usize, ns: &str) -> Result<()> {
    if !bound(tree, i, &tree.elements[i].prefix, ns) {
        return Err(unsupported());
    }
    Ok(())
}

fn only_child(tree: &Tree, parent: usize, local: &[u8], ns: &str) -> Result<usize> {
    let mut found = tree
        .children(parent)
        .filter(|&i| tree.elements[i].is(local));
    let child = found.next().ok_or_else(unsupported)?;
    if found.next().is_some() {
        return Err(unsupported());
    }
    check(tree, child, ns)?;
    Ok(child)
}

// Reuse the paragraph text splice independently on the two stories. Prefixes,
// run boundaries and formatting can differ even when the text is identical.
fn story(
    xml: &[u8],
    tree: &Tree,
    owner: usize,
    w: &str,
    text: &str,
    edits: &mut Edits,
) -> Result<bool> {
    let story = only_child(tree, owner, b"txbxContent", w)?;
    let el = &tree.elements;
    let e = &el[story];
    let mut lines = text.split('\n');
    let mut after = Vec::new();
    let mut cursor = e.tag_end;
    for i in tree.children(story) {
        let p = &el[i];
        if !p.is(b"p") {
            return Err(unsupported());
        }
        check(tree, i, w)?;
        for (j, descendant) in el
            .iter()
            .enumerate()
            .skip(i + 1)
            .take_while(|(_, d)| d.depth > p.depth)
        {
            if matches!(&*descendant.local, b"r" | b"t" | b"br" | b"cr" | b"tab") {
                check(tree, j, w)?;
            }
        }
        after.extend_from_slice(&xml[cursor..p.start]);
        cursor = p.end;
        let old = &xml[p.start..p.end];
        let Some(line) = lines.next() else {
            super::paragraph_dependencies(old, &tree.bindings(i))
                .refuse(super::Removal::Delete)
                .map_err(refusal)?;
            if !super::is_plain_text_block(old) {
                return Err(unsupported());
            }
            continue;
        };
        validate_authored_text(line).map_err(refusal)?;
        match super::scan_paragraph_text_owner(old) {
            Ok(owner) if owner.text == line => after.extend_from_slice(old),
            Ok(owner) => after.extend_from_slice(&super::rewrite_text_owner(old, &owner, line)?),
            Err(_)
                if super::is_plain_text_block(old)
                    && !crate::part_scan::holds_any(old, &[b"t", b"tab", b"br", b"cr"])
                        .map_err(Error::Document)? =>
            {
                if line.is_empty() && !p.empty {
                    after.extend_from_slice(old);
                } else {
                    let run = format!(
                        r#"<w:r xmlns:w="{w}"><w:t xml:space="preserve">{}</w:t></w:r>"#,
                        escape(line)
                    );
                    if p.empty {
                        let mut properties = Properties::new(old)?;
                        properties.set(&["r"], run.into_bytes())?;
                        after.extend_from_slice(&properties.finish(&["r"])?);
                    } else {
                        after.extend_from_slice(&xml[p.start..p.close]);
                        after.extend_from_slice(run.as_bytes());
                        after.extend_from_slice(&xml[p.close..p.end]);
                    }
                }
            },
            Err(reason) => return Err(refusal(reason)),
        }
    }
    if e.empty {
        return Err(unsupported());
    }
    for line in lines {
        validate_authored_text(line).map_err(refusal)?;
        after.extend_from_slice(
            format!(
                r#"<w:p xmlns:w="{w}"><w:r><w:t xml:space="preserve">{}</w:t></w:r></w:p>"#,
                escape(line)
            )
            .as_bytes(),
        );
    }
    after.extend_from_slice(&xml[cursor..e.close]);
    let changed = xml[e.tag_end..e.close] != after;
    edits.push((e.tag_end..e.close, after));
    Ok(changed)
}

impl Edit {
    // Resolve an inventory id in the raw XML. A projected MCE choice may
    // have a different ordinal, and duplicate identifiers are ambiguous.
    pub(crate) fn drawing_ids(xml: &[u8], target: Option<u32>) -> Result<(u32, Option<usize>)> {
        let mut reader = quick_xml::Reader::from_reader(xml);
        let origin = ReaderOrigin::of(xml);
        let mut maximum = 0;
        let mut found = None;
        loop {
            let at = reader.buffer_position();
            match reader.read_event().map_err(|_| unsupported())? {
                Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"docPr" => {
                    let Some(id) = crate::drawing::placement::attribute(&e, b"id")
                        .and_then(|s| s.trim().parse::<u32>().ok())
                    else {
                        continue;
                    };
                    maximum = maximum.max(id);
                    if Some(id) == target
                        && found
                            .replace(origin.offset(at).ok_or_else(unsupported)?)
                            .is_some()
                    {
                        return Err(location("the drawing identifier is not unique"));
                    }
                },
                Event::Eof => return Ok((maximum, found)),
                _ => {},
            }
        }
    }

    pub(crate) fn rewrite_shape(&mut self, id: u32, change: &ShapeChange) -> Result<()> {
        if change.shadow {
            return Err(unsupported());
        }
        let at = Self::drawing_ids(self.main_xml(), Some(id))?
            .1
            .ok_or_else(|| location("the drawing identifier was not found"))?;
        let index = (0..self.projected.paragraph_count())
            .find(|&i| {
                self.projected.paragraphs.get(i).is_some_and(|p| {
                    (p.start as usize..p.start as usize + p.length as usize).contains(&at)
                })
            })
            .ok_or_else(|| {
                location("the drawing is in a table or outside a direct body paragraph")
            })?;
        self.edit_shape_in_paragraph(index, at, change)
            .map_err(|error| match error {
                Error::Refused { reason, .. } => Error::Refused {
                    position: index,
                    reason,
                },
                other => other,
            })
    }

    fn edit_shape_in_paragraph(
        &mut self,
        index: usize,
        at: usize,
        change: &ShapeChange,
    ) -> Result<()> {
        let path = ElementPath::new([ElementStep::Paragraph(Position::new(index))]);
        let (located, inherited) = self.element_with_scope(&path, b"p")?;
        let offset = at - located.start;
        let before = self.element_bytes(located)?;
        let mut tree = scan_qualified(&before, usize::MAX, |_| true).map_err(Error::Document)?;
        tree.elements[0].declarations = inherited;
        let doc = tree
            .elements
            .iter()
            .position(|e| e.start == offset)
            .ok_or_else(unsupported)?;
        let frame = tree.elements[doc].parent.ok_or_else(unsupported)?;
        let drawing = tree.elements[frame].parent.ok_or_else(unsupported)?;
        let parent = tree.elements[drawing].parent.ok_or_else(unsupported)?;
        let run = if tree.elements[parent].is(b"Choice") {
            let wrapper = tree.elements[parent].parent.ok_or_else(unsupported)?;
            tree.elements[wrapper].parent.ok_or_else(unsupported)?
        } else {
            parent
        };
        let mut ancestor = Some(run);
        while let Some(i) = ancestor {
            let e = &tree.elements[i];
            ancestor = e.parent;
            return Err(refusal(match e.local.as_ref() {
                b"AlternateContent" => Refusal::DrawingAlternateContent,
                b"hyperlink" => Refusal::DrawingHyperlink,
                b"ins" | b"del" | b"moveTo" | b"moveFrom" => Refusal::DrawingRevision,
                b"txbxContent" => Refusal::DrawingInTextBox,
                _ => continue,
            }));
        }
        if tree.elements[run].parent != Some(0)
            || !tree.elements[run].is(b"r")
            || !tree.elements[drawing].is(b"drawing")
        {
            return Err(unsupported());
        }
        let after = change.rewrite(&before, &tree, frame, self.projected.conformance)?;
        if *before != after {
            self.replace_element(&path, &before, &Arc::new(after))?;
        }
        Ok(())
    }

    pub(crate) fn insert_shape(
        &mut self,
        paragraph: &ElementPath,
        id: u32,
        text: Option<&str>,
        change: &ShapeChange,
    ) -> Result<()> {
        if paragraph.body_paragraph().is_none() {
            return Err(unsupported());
        }
        let conformance = self.projected.conformance;
        let (wp, a, _) = picture::namespaces(conformance);
        let w = self.projected.word_namespace();
        // Word's shape extension carries a Word story in either host dialect.
        let mut pos = change.placement.clone().unwrap_or_default();
        let (name, cx, cy, story) = if let Some(text) = text {
            validate_authored_text(text).map_err(refusal)?;
            pos.wrap.get_or_insert("square");
            (
                "Text Box",
                2160000,
                864000,
                format!(
                    r#"<wps:txbx><w:txbxContent><w:p><w:r><w:t xml:space="preserve">{}</w:t></w:r></w:p></w:txbxContent></wps:txbx>"#,
                    escape(text)
                ),
            )
        } else {
            ("Shape", 914400, 914400, String::new())
        };
        let (start, wrap) = picture::anchor(&pos, id, wp);
        let tx = u8::from(text.is_some());
        let effects = if change.shadow {
            use litchi_drawingml::{chart::edit::formatting::Color, color::Rgb};
            // A black, 35% opaque shadow three points towards the lower right.
            let shadow = litchi_drawingml::fill::shadow_xml(
                b"a",
                (
                    Color::Rgb(Rgb::new(0, 0, 0)),
                    50_800,
                    38_100,
                    2_700_000,
                    35_000,
                ),
                false,
                matches!(conformance, Conformance::Strict),
            )
            .map_err(|_| invalid())?;
            format!("<a:effectLst>{shadow}</a:effectLst>")
        } else {
            String::new()
        };
        let outline = if text.is_none() && change.fill.is_none() && change.line.is_none() {
            r#"<a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>"#
        } else {
            ""
        };
        let xml = format!(
            r#"<wp:anchor xmlns:wp="{wp}" xmlns:a="{a}" xmlns:wps="{WPS}" xmlns:w="{w}"{start}<wp:extent cx="{cx}" cy="{cy}"/>{wrap}<wp:docPr id="{id}" name="{name}"/><a:graphic><a:graphicData uri="{WPS}"><wps:wsp><wps:cNvSpPr txBox="{tx}"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{outline}{effects}</wps:spPr>{story}<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor>"#
        );
        let tree = scan(xml.as_bytes(), 10).map_err(Error::Document)?;
        let frame = change.rewrite(xml.as_bytes(), &tree, 0, conformance)?;
        self.insert_run_markup_at(paragraph, None, |_| {
            let mut run = format!(r#"<w:r xmlns:w="{w}"><w:drawing>"#).into_bytes();
            run.extend_from_slice(&frame);
            run.extend_from_slice(b"</w:drawing></w:r>");
            Ok(run)
        })?;
        Ok(())
    }
}

fn attr(xml: &[u8], key: &str, value: &str) -> Result<Vec<u8>> {
    if let Ok(Event::Start(tag) | Event::Empty(tag)) =
        quick_xml::Reader::from_reader(xml).read_event()
        && let Some(old) = crate::drawing::placement::attribute(&tag, key.as_bytes())
        && (old == value
            || (key != "descr"
                && old
                    .trim()
                    .parse::<i64>()
                    .is_ok_and(|n| Some(n) == value.parse().ok())))
    {
        return Ok(xml.to_vec());
    }
    let (end, _) = super::super::root_tag(xml)?;
    let mut tag = with_attribute(&xml[..end], key, value).ok_or_else(invalid)?;
    tag.extend_from_slice(&xml[end..]);
    Ok(tag)
}

// These DrawingML properties store their values in attributes. Compare the
// ordered elements, ignoring prefix choices, namespace declarations and quotes.
fn same_property(old: &[u8], new: &[u8]) -> Result<bool> {
    let old = scan_qualified(old, 6, |_| true).map_err(Error::Document)?;
    let new = scan_qualified(new, 6, |_| true).map_err(Error::Document)?;
    // A color-only assignment does not request an opacity change.
    let mut current = old.elements.as_slice();
    if new.elements.len() == 2
        && new.elements[0].is(b"solidFill")
        && let [fill, color, alpha] = current
        && alpha.is(b"alpha")
        && alpha.parent == Some(1)
        && fill.is(b"solidFill")
        && color.parent == Some(0)
    {
        current = &current[..2];
    }
    if current.len() != new.elements.len() {
        return Ok(false);
    }
    for (a, b) in current.iter().zip(&new.elements) {
        if a.local != b.local || a.depth != b.depth {
            return Ok(false);
        }
        for (key, value) in &b.attributes {
            let Some(v) = a.attribute(key) else {
                return Ok(false);
            };
            if v != value
                && !(a.is(b"srgbClr") && v.eq_ignore_ascii_case(value))
                && !((a.is(b"alpha") || key.as_ref() == b"pos")
                    && percentage(v).is_ok_and(|n| Some(n) == percentage(value).ok()))
            {
                return Ok(false);
            }
        }
    }
    Ok(true)
}

// Rewrite one property container, retaining unrelated children and resolving
// mutually exclusive alternatives (fill, dash or autofit) in their old slot.
struct Properties<'a> {
    xml: &'a [u8],
    tree: Tree,
    changes: Vec<Child>,
}
impl<'a> Properties<'a> {
    fn new(xml: &'a [u8]) -> Result<Self> {
        Ok(Self {
            xml,
            tree: scan(xml, 1).map_err(Error::Document)?,
            changes: Vec::new(),
        })
    }
    fn child(&self, name: &str) -> Option<&'a [u8]> {
        let e = &self.tree.elements[self.tree.child(0, name.as_bytes())?];
        Some(&self.xml[e.start..e.end])
    }
    fn set(&mut self, names: &[&'static str], bytes: Vec<u8>) -> Result<bool> {
        let mut existing = self.tree.children(0).filter_map(|i| {
            names
                .iter()
                .find(|name| self.tree.elements[i].is(name.as_bytes()))
        });
        let local = *existing.next().unwrap_or(&names[0]);
        if existing.next().is_some() {
            return Err(unsupported());
        }
        if let Some(old) = self.child(local)
            && (old == bytes
                || (matches!(names[0], "noFill" | "prstDash" | "noAutofit" | "alpha")
                    && same_property(old, &bytes)?))
        {
            return Ok(false);
        }
        self.changes.push(Child {
            local,
            bytes: Some(bytes),
        });
        Ok(true)
    }
    fn finish(self, order: &[&str]) -> Result<Vec<u8>> {
        let name = std::str::from_utf8(&self.tree.elements[0].local).map_err(|_| invalid())?;
        rewrite_children(self.xml, &self.tree, 0, name, &self.changes, order)
            .map_err(Error::Document)
    }
}

impl ShapeChange {
    fn resize(mut xml: Vec<u8>, extent: [Option<i64>; 2]) -> Result<Vec<u8>> {
        for (key, value) in ["cx", "cy"].into_iter().zip(extent) {
            if let Some(n) = value {
                if !(1..=20_116_800).contains(&n) {
                    return Err(invalid());
                }
                xml = attr(&xml, key, &n.to_string())?;
            }
        }
        Ok(xml)
    }
    fn properties<'a>(
        &'a self,
        xml: &[u8],
        conformance: Conformance,
        extent: [Option<i64>; 2],
        applied: &mut alternate::Changes<'a>,
    ) -> Result<Vec<u8>> {
        let a = picture::namespaces(conformance).1;
        let mut sp = Properties::new(xml)?;
        let rotation = self.rotation.filter(|&n| {
            let current = sp
                .tree
                .child(0, b"xfrm")
                .and_then(|i| sp.tree.elements[i].attribute(b"rot"));
            current.map_or(n != 0, |s| s.trim().parse::<i32>() != Ok(n))
        });
        if rotation.is_some() || (extent != [None; 2] && sp.child("xfrm").is_some()) {
            let blank = format!(r#"<a:xfrm xmlns:a="{a}"/>"#);
            let mut transform = Properties::new(sp.child("xfrm").unwrap_or(blank.as_bytes()))?;
            if let Some(ext) = transform.child("ext") {
                transform.set(&["ext"], Self::resize(ext.to_vec(), extent)?)?;
            }
            let mut bytes = transform.finish(&["off", "ext"])?;
            if let Some(n) = rotation {
                applied.unmapped = true;
                bytes = attr(&bytes, "rot", &n.to_string())?;
            }
            sp.set(&["xfrm"], bytes)?;
        }
        if let Some(geom) = self.geometry {
            if sp.child("custGeom").is_some() {
                return Err(unsupported());
            }
            let blank = format!(r#"<a:prstGeom xmlns:a="{a}"/>"#);
            let mut preset = Properties::new(sp.child("prstGeom").unwrap_or(blank.as_bytes()))?;
            if preset.tree.elements[0].attribute(b"prst").map(str::trim) != Some(geom.token()) {
                applied.unmapped = true;
                // Adjustment guides are specific to the previous preset.
                preset.set(
                    &["avLst"],
                    format!(r#"<a:avLst xmlns:a="{a}"/>"#).into_bytes(),
                )?;
                sp.set(
                    &["prstGeom"],
                    attr(&preset.finish(&["avLst"])?, "prst", geom.token())?,
                )?;
            }
        }
        if let Some(fill) = &self.fill {
            if sp.set(
                FILLS,
                fill.drawing_xml(a, self.opacity)
                    .map_err(|_| invalid())?
                    .into_bytes(),
            )? {
                applied.fill = Some(fill);
                applied.unmapped |= self.opacity.is_some();
            }
        } else if let Some(n) = self.opacity {
            if n > 100_000 {
                return Err(invalid());
            }
            let mut solid = Properties::new(sp.child("solidFill").ok_or_else(unsupported)?)?;
            let color = COLORS
                .iter()
                .copied()
                .find(|k| solid.child(k).is_some())
                .ok_or_else(unsupported)?;
            let mut base = Properties::new(solid.child(color).ok_or_else(unsupported)?)?;
            if base.child("alphaMod").is_some() || base.child("alphaOff").is_some() {
                return Err(unsupported());
            }
            let value = match conformance {
                Conformance::Strict => format!("{}%", f64::from(n) / 1000.0),
                Conformance::Transitional => n.to_string(),
            };
            let alpha = format!(r#"<a:alpha xmlns:a="{a}" val="{value}"/>"#);
            base.set(&["alpha"], alpha.into_bytes())?;
            solid.set(&[color], base.finish(&["alpha"])?)?;
            applied.unmapped |= sp.set(FILLS, solid.finish(&[color])?)?;
        }
        if self.line.is_some() || self.line_width.is_some() || self.dash.is_some() {
            let blank = format!(r#"<a:ln xmlns:a="{a}"/>"#);
            let mut line = Properties::new(sp.child("ln").unwrap_or(blank.as_bytes()))?;
            if let Some(color) = &self.line
                && line.set(
                    FILLS,
                    color
                        .drawing_xml(a, None)
                        .map_err(|_| invalid())?
                        .into_bytes(),
                )?
            {
                applied.line = Some(color);
            }
            if let Some(dash) = self.dash {
                applied.unmapped |= line.set(
                    &["prstDash", "custDash"],
                    format!(r#"<a:prstDash xmlns:a="{a}" val="{}"/>"#, dash.as_str()).into_bytes(),
                )?;
            }
            let mut bytes = line.finish(LINE)?;
            if let Some(width) = self.line_width {
                if width > 20_116_800 {
                    return Err(invalid());
                }
                let resized = attr(&bytes, "w", &width.to_string())?;
                if resized != bytes {
                    applied.line_width = Some(width);
                    bytes = resized;
                }
            }
            sp.set(&["ln"], bytes)?;
        }
        sp.finish(SHAPE)
    }
    fn body(&self, xml: &[u8], a: &str) -> Result<Vec<u8>> {
        let mut body = Properties::new(xml)?;
        if let Some(fit) = self.auto_fit {
            let tag = if fit { "spAutoFit" } else { "noAutofit" };
            body.set(FIT, format!(r#"<a:{tag} xmlns:a="{a}"/>"#).into_bytes())?;
        }
        let mut bytes = body.finish(&[
            "prstTxWarp",
            "noAutofit",
            "normAutofit",
            "spAutoFit",
            "scene3d",
            "sp3d",
            "flatTx",
            "extLst",
        ])?;
        for (key, value) in ["lIns", "tIns", "rIns", "bIns"]
            .into_iter()
            .zip(self.insets)
        {
            if let Some(n) = value {
                bytes = attr(&bytes, key, &n.to_string())?;
            }
        }
        if let Some(v) = self.direction {
            bytes = attr(&bytes, "vert", v.token())?;
        }
        if let Some(v) = self.anchor {
            bytes = attr(&bytes, "anchor", v.token())?;
        }
        Ok(bytes)
    }

    fn rewrite(
        &self,
        xml: &[u8],
        tree: &Tree,
        frame: usize,
        conformance: Conformance,
    ) -> Result<Vec<u8>> {
        let (wp, a, _) = picture::namespaces(conformance);
        let el = &tree.elements;
        let child = |i, local: &[u8], ns| only_child(tree, i, local, ns);
        let check = |i, ns| check(tree, i, ns);
        if !matches!(&*el[frame].local, b"inline" | b"anchor") {
            return Err(unsupported());
        }
        check(frame, wp)?;
        let data = child(child(frame, b"graphic", a)?, b"graphicData", a)?;
        if tree.child(data, b"wgp").is_some() {
            return Err(refusal(Refusal::DrawingGroup));
        }
        let shape = child(data, b"wsp", WPS)?;
        let sp = child(shape, b"spPr", WPS)?;
        let w = conformance.namespace();
        let mut fallback = None;
        if let Some(drawing) = el[frame].parent {
            check(drawing, w)?;
            let parent = el[drawing].parent.ok_or_else(unsupported)?;
            if el[parent].is(b"Choice") {
                fallback = alternate::fallback(tree, drawing, data, w)
                    .map_err(|_| refusal(Refusal::DrawingAlternateContent))?;
            } else {
                check(parent, w)?;
            }
        }
        let mut edits = Vec::new();
        let mut applied = alternate::Changes::default();
        // Never use an extension with the same local name as a drawing property.
        for (i, e) in el
            .iter()
            .enumerate()
            .skip(frame + 1)
            .take_while(|(_, e)| e.depth > el[frame].depth)
        {
            if e.is(b"AlternateContent") {
                return Err(refusal(Refusal::DrawingAlternateContent));
            }
            if (e.parent == Some(frame)
                && (e.local.starts_with(b"wrap")
                    || matches!(
                        &*e.local,
                        b"positionH" | b"positionV" | b"docPr" | b"extent"
                    )))
                || (e.depth == el[frame].depth + 2 && matches!(&*e.local, b"align" | b"posOffset"))
            {
                check(i, wp)?;
            } else if e.start > el[sp].start
                && e.end <= el[sp].end
                && (SHAPE
                    .iter()
                    .chain(LINE)
                    .chain(COLORS)
                    .any(|n| e.is(n.as_bytes()))
                    || matches!(&*e.local, b"ext" | b"alpha" | b"avLst"))
            {
                check(i, a)?;
            }
        }
        if el[frame].parent.is_some()
            && let Some(pos) = &self.placement
        {
            let placement =
                picture::placement(xml, tree, (0, frame), pos, conformance, &mut edits)?;
            if placement != crate::drawing::FloatingPosition::default() {
                applied.placement = Some(placement);
            }
        }
        if let Some(alt) = &self.alt {
            validate_authored_text(alt).map_err(refusal)?;
            let doc = &el[child(frame, b"docPr", wp)?];
            if doc.attribute(b"descr").unwrap_or_default() != alt {
                applied.alt = Some(alt);
                let r = doc.start..doc.end;
                edits.push((r.clone(), attr(&xml[r], "descr", alt)?));
            }
        }
        let mut extent = self.extent;
        if extent != [None; 2] {
            let size = &el[child(frame, b"extent", wp)?];
            for ((value, actual), (axis, relative, pct)) in
                extent.iter_mut().zip(&mut applied.extent).zip([
                    (b"cx", b"sizeRelH", b"pctWidth".as_slice()),
                    (b"cy", b"sizeRelV", b"pctHeight".as_slice()),
                ])
            {
                let Some(n) = *value else { continue };
                // An active percentage overrides the absolute frame extent.
                // Switch just the edited axis to absolute sizing even if the
                // cached extent already holds the requested number.
                if let Some(rel) = tree.child(frame, relative) {
                    check(rel, WP14)?;
                    let percent = &el[child(rel, pct, WP14)?];
                    let raw = std::str::from_utf8(&xml[percent.tag_end..percent.close])
                        .map_err(|_| invalid())?;
                    if percentage(raw).map_err(|_| unsupported())? != 0 {
                        if tree.children(rel).count() != 1 {
                            return Err(unsupported());
                        }
                        *actual = Some(n);
                        edits.push((el[rel].start..el[rel].end, Vec::new()));
                    }
                }
                if size.attribute(axis).and_then(|s| s.trim().parse().ok()) == Some(n) {
                    *value = None;
                } else {
                    *actual = Some(n);
                }
            }
            let r = size.start..size.end;
            edits.push((r.clone(), Self::resize(xml[r].to_vec(), extent)?));
        }
        let r = el[sp].start..el[sp].end;
        edits.push((
            r.clone(),
            self.properties(&xml[r], conformance, extent, &mut applied)?,
        ));
        if self.insets != [None; 4]
            || self.auto_fit.is_some()
            || self.anchor.is_some()
            || self.direction.is_some()
        {
            child(shape, b"txbx", WPS)?;
            let body = child(shape, b"bodyPr", WPS)?;
            for i in tree
                .children(body)
                .filter(|&i| FIT.iter().any(|n| el[i].is(n.as_bytes())))
            {
                check(i, a)?;
            }
            let r = el[body].start..el[body].end;
            let bytes = self.body(&xml[r.clone()], a)?;
            applied.unmapped |= xml[r.clone()] != bytes;
            edits.push((r, bytes));
        }
        if let Some(text) = &self.text
            && story(xml, tree, child(shape, b"txbx", WPS)?, w, text, &mut edits)?
        {
            applied.text = Some(text);
        }
        if let Some(vml) = fallback
            && edits
                .iter()
                .any(|(range, bytes)| xml[range.clone()] != *bytes)
        {
            alternate::sync(&applied, xml, tree, vml, sp, w, &mut edits)?;
        }
        edits.sort_by_key(|(range, _)| std::cmp::Reverse(range.start));
        let mut result = xml.to_vec();
        for (range, bytes) in edits {
            result.splice(range, bytes);
        }
        Ok(result)
    }
}
