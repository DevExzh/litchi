//! Wordprocessing shapes share their anchor with pictures. Edit the selected
//! frame in the original paragraph so undo also restores unmodeled markup.

use super::{
    Arc, Conformance, Edit, ElementPath, ElementStep, Error, Event, Position, ReaderOrigin,
    Refusal, Result, picture, refusal, validate_authored_text,
};
use crate::drawing::ShapeChange;
use crate::part_scan::{Child, Tree, escape, rewrite_children, scan};
use crate::picture_spans::with_attribute;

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
fn unsupported() -> Error {
    refusal(Refusal::ComplexContent)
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
                        return Err(unsupported());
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
            .ok_or_else(unsupported)?;
        let index = (0..self.projected.paragraph_count())
            .find(|&i| {
                self.projected.paragraphs.get(i).is_some_and(|p| {
                    (p.start as usize..p.start as usize + p.length as usize).contains(&at)
                })
            })
            .ok_or_else(unsupported)?;
        let path = ElementPath::new([ElementStep::Paragraph(Position::new(index))]);
        let (located, inherited) = self.element_with_scope(&path, b"p")?;
        let offset = at - located.start;
        let before = self.element_bytes(located)?;
        let mut tree = scan(&before, 16).map_err(Error::Document)?;
        tree.elements[0].declarations = inherited;
        let doc = tree
            .elements
            .iter()
            .position(|e| e.start == offset)
            .ok_or_else(unsupported)?;
        let frame = tree.elements[doc].parent.ok_or_else(unsupported)?;
        let drawing = tree.elements[frame].parent.ok_or_else(unsupported)?;
        let run = tree.elements[drawing].parent.ok_or_else(unsupported)?;
        if tree.elements[run].parent != Some(0)
            || !tree.elements[run].is(b"r")
            || !tree.elements[drawing].is(b"drawing")
        {
            return Err(refusal(Refusal::AlternateContentText));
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
        let (wps, story_prefix) = match conformance {
            Conformance::Strict => (wp, "wp"),
            Conformance::Transitional => (WPS, "w"),
        };
        let mut pos = change.placement.clone().unwrap_or_default();
        let (name, cx, cy, story) = if let Some(text) = text {
            validate_authored_text(text).map_err(refusal)?;
            pos.wrap.get_or_insert("square");
            (
                "Text Box",
                2160000,
                864000,
                format!(
                    r#"<wps:txbx><{story_prefix}:txbxContent><w:p><w:r><w:t xml:space="preserve">{}</w:t></w:r></w:p></{story_prefix}:txbxContent></wps:txbx>"#,
                    escape(text)
                ),
            )
        } else {
            ("Shape", 914400, 914400, String::new())
        };
        let (start, wrap) = picture::anchor(&pos, id, wp);
        let tx = u8::from(text.is_some());
        let effects = if change.shadow {
            let shadow = litchi_drawingml::effect::drop_shadow(a).map_err(|_| invalid())?;
            format!("<a:effectLst>{shadow}</a:effectLst>")
        } else {
            String::new()
        };
        let name = escape(change.alt.as_deref().unwrap_or(name));
        let xml = format!(
            r#"<wp:anchor xmlns:wp="{wp}" xmlns:a="{a}" xmlns:wps="{wps}" xmlns:w="{w}"{start}<wp:extent cx="{cx}" cy="{cy}"/>{wrap}<wp:docPr id="{id}" name="{name}"/><a:graphic><a:graphicData uri="{wps}"><wps:wsp><wps:cNvSpPr txBox="{tx}"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{effects}</wps:spPr>{story}<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor>"#
        );
        let tree = scan(xml.as_bytes(), 10).map_err(Error::Document)?;
        let frame = change.rewrite(xml.as_bytes(), &tree, 0, conformance)?;
        self.insert_run_markup_at(paragraph, None, |_| {
            let mut run = format!(r#"<w:r xmlns:w="{w}"><w:drawing>"#).into_bytes();
            run.extend(frame);
            run.extend_from_slice(b"</w:drawing></w:r>");
            Ok(run)
        })?;
        Ok(())
    }
}

fn attr(xml: &[u8], key: &str, value: &str) -> Result<Vec<u8>> {
    let (end, _) = super::super::root_tag(xml)?;
    let mut tag = with_attribute(&xml[..end], key, value).ok_or_else(invalid)?;
    tag.extend_from_slice(&xml[end..]);
    Ok(tag)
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
    fn set(&mut self, names: &[&'static str], bytes: Vec<u8>) -> Result<()> {
        let mut existing = self.tree.children(0).filter_map(|i| {
            names
                .iter()
                .find(|name| self.tree.elements[i].is(name.as_bytes()))
        });
        let local = *existing.next().unwrap_or(&names[0]);
        if existing.next().is_some() {
            return Err(unsupported());
        }
        self.changes.push(Child {
            local,
            bytes: Some(bytes),
        });
        Ok(())
    }
    fn finish(self, order: &[&str]) -> Result<Vec<u8>> {
        let name = std::str::from_utf8(&self.tree.elements[0].local).map_err(|_| invalid())?;
        rewrite_children(self.xml, &self.tree, 0, name, &self.changes, order)
            .map_err(Error::Document)
    }
}

impl ShapeChange {
    fn resize(&self, mut xml: Vec<u8>) -> Result<Vec<u8>> {
        for (key, value) in ["cx", "cy"].into_iter().zip(self.extent) {
            if let Some(n) = value {
                if !(1..=20_116_800).contains(&n) {
                    return Err(invalid());
                }
                xml = attr(&xml, key, &n.to_string())?;
            }
        }
        Ok(xml)
    }
    fn properties(&self, xml: &[u8], conformance: Conformance) -> Result<Vec<u8>> {
        let a = picture::namespaces(conformance).1;
        let mut sp = Properties::new(xml)?;
        if self.rotation.is_some() || self.extent != [None; 2] {
            let blank = format!(r#"<a:xfrm xmlns:a="{a}"/>"#);
            let mut transform = Properties::new(sp.child("xfrm").unwrap_or(blank.as_bytes()))?;
            if let Some(ext) = transform.child("ext") {
                transform.set(&["ext"], self.resize(ext.to_vec())?)?;
            }
            let mut bytes = transform.finish(&["off", "ext"])?;
            if let Some(n) = self.rotation {
                bytes = attr(&bytes, "rot", &n.to_string())?;
            }
            sp.set(&["xfrm"], bytes)?;
        }
        if let Some(geom) = self.geometry {
            if sp.child("custGeom").is_some() {
                return Err(unsupported());
            }
            let blank = format!(r#"<a:prstGeom xmlns:a="{a}"/>"#);
            sp.set(
                &["prstGeom"],
                attr(
                    sp.child("prstGeom").unwrap_or(blank.as_bytes()),
                    "prst",
                    geom.token(),
                )?,
            )?;
        }
        if let Some(fill) = &self.fill {
            sp.set(
                FILLS,
                fill.drawing_xml(a, self.opacity)
                    .map_err(|_| invalid())?
                    .into_bytes(),
            )?;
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
            sp.set(FILLS, solid.finish(&[color])?)?;
        }
        if self.line.is_some() || self.line_width.is_some() || self.dash.is_some() {
            let blank = format!(r#"<a:ln xmlns:a="{a}"/>"#);
            let mut line = Properties::new(sp.child("ln").unwrap_or(blank.as_bytes()))?;
            if let Some(color) = &self.line {
                line.set(
                    FILLS,
                    color
                        .drawing_xml(a, None)
                        .map_err(|_| invalid())?
                        .into_bytes(),
                )?;
            }
            if let Some(dash) = self.dash {
                line.set(
                    &["prstDash", "custDash"],
                    format!(r#"<a:prstDash xmlns:a="{a}" val="{}"/>"#, dash.as_str()).into_bytes(),
                )?;
            }
            let mut bytes = line.finish(LINE)?;
            if let Some(width) = self.line_width {
                if width > 20_116_800 {
                    return Err(invalid());
                }
                bytes = attr(&bytes, "w", &width.to_string())?;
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
        let check =
            |i: usize, ns: &str| {
                let prefix = el[i].prefix.as_ref();
                if tree.bindings(i).iter().any(|(key, v)| {
                    key.as_deref().unwrap_or_default() == prefix && v == ns.as_bytes()
                }) {
                    Ok(())
                } else {
                    Err(unsupported())
                }
            };
        let child = |i, local: &[u8], ns| -> Result<usize> {
            let j = tree.child(i, local).ok_or_else(unsupported)?;
            check(j, ns)?;
            Ok(j)
        };
        if !matches!(&*el[frame].local, b"inline" | b"anchor") {
            return Err(unsupported());
        }
        check(frame, wp)?;
        let data = child(child(frame, b"graphic", a)?, b"graphicData", a)?;
        let wps = if matches!(conformance, Conformance::Strict)
            && el[data].attribute(b"uri") == Some(wp)
        {
            wp
        } else {
            WPS
        };
        let shape = child(data, b"wsp", wps)?;
        let sp = child(shape, b"spPr", wps)?;
        if let Some(drawing) = el[frame].parent {
            check(drawing, conformance.namespace())?;
            check(
                el[drawing].parent.ok_or_else(unsupported)?,
                conformance.namespace(),
            )?;
        }
        let mut edits = Vec::new();
        // Never use an extension with the same local name as a drawing property.
        for (i, e) in el
            .iter()
            .enumerate()
            .skip(frame + 1)
            .take_while(|(_, e)| e.depth > el[frame].depth)
        {
            if e.is(b"AlternateContent") {
                return Err(refusal(Refusal::AlternateContentText));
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
                    || matches!(&*e.local, b"ext" | b"alpha"))
            {
                check(i, a)?;
            }
        }
        if el[frame].parent.is_some()
            && let Some(pos) = &self.placement
        {
            picture::placement(xml, tree, (0, frame), pos, conformance, &mut edits)?;
        }
        if let Some(alt) = &self.alt {
            validate_authored_text(alt).map_err(refusal)?;
            let doc = &el[child(frame, b"docPr", wp)?];
            let r = doc.start..doc.end;
            edits.push((r.clone(), attr(&xml[r], "descr", alt)?));
        }
        if self.extent != [None; 2] {
            let extent = &el[child(frame, b"extent", wp)?];
            let r = extent.start..extent.end;
            edits.push((r.clone(), self.resize(xml[r].to_vec())?));
        }
        let r = el[sp].start..el[sp].end;
        edits.push((r.clone(), self.properties(&xml[r], conformance)?));
        if self.insets != [None; 4]
            || self.auto_fit.is_some()
            || self.anchor.is_some()
            || self.direction.is_some()
        {
            child(shape, b"txbx", wps)?;
            let body = child(shape, b"bodyPr", wps)?;
            for i in tree
                .children(body)
                .filter(|&i| FIT.iter().any(|n| el[i].is(n.as_bytes())))
            {
                check(i, a)?;
            }
            let r = el[body].start..el[body].end;
            edits.push((r.clone(), self.body(&xml[r], a)?));
        }
        edits.sort_by_key(|(range, _)| std::cmp::Reverse(range.start));
        let mut result = xml.to_vec();
        for (range, bytes) in edits {
            result.splice(range, bytes);
        }
        Ok(result)
    }
}
