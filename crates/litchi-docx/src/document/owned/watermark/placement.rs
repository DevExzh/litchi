//! Insert an anchored run without increasing header height. On removal, prune
//! only its private wrappers, leaving unrelated paragraph content in place.
use super::shape::{self, Mark, PICTURE, TEXT, VML, namespace};
use super::{WatermarkShape, stories};
use crate::ImageWatermark;
use crate::document::Result;
use crate::part_scan::{self, Element, Tree, escape, qualified};
use crate::writer::watermark::shape_types;
use std::collections::BTreeSet;

pub(super) fn empty_header(strict: bool) -> String {
    let word = stories::word_namespace(strict);
    // Distinguish a header we supplied from an existing empty or linked story.
    format!(r#"<w:hdr xmlns:w="{word}" xmlns:watermark="{VML}"></w:hdr>"#)
}

impl WatermarkShape {
    pub(crate) fn compose_header(
        &self,
        xml: &[u8],
        number: usize,
        id: Option<&str>,
    ) -> Result<Vec<u8>> {
        let picture = if let Some(id) = id {
            Some((
                [
                    self.width.clone().ok_or_else(shape::invalid)?,
                    self.height.clone().ok_or_else(shape::invalid)?,
                ],
                id,
            ))
        } else {
            None
        };
        let washout = self.opacity.as_deref() != Some("1");
        place(xml, number, false, self, picture, washout)
    }
}

pub(super) fn insert(
    xml: &[u8],
    number: usize,
    strict: bool,
    p: &WatermarkShape,
    picture: Option<(&ImageWatermark, &str)>,
) -> Result<Vec<u8>> {
    let picture = picture.map(|(image, id)| {
        let (x, y) = image.dimensions_pt();
        let scale = (440.0 / x).min(1.0);
        ([x, y].map(|side| format!("{}pt", side * scale)), id)
    });
    place(xml, number, strict, p, picture, true)
}

#[inline(never)]
fn place(
    xml: &[u8],
    number: usize,
    strict: bool,
    p: &WatermarkShape,
    picture: Option<([String; 2], &str)>,
    washout: bool,
) -> Result<Vec<u8>> {
    let tree = &shape::scan(xml)?;
    let w = stories::word_namespace(strict);
    let r = stories::relationships_namespace(strict);
    let value = |given: &Option<String>, default: &str| escape(given.as_deref().unwrap_or(default));
    let (prefix, kind, definition, content, fill, size, angle) = if let Some((frame, id)) = picture
    {
        (
            PICTURE,
            "_x0000_t75",
            shape_types::PICTURE,
            format!(
                r#"<v:imagedata r:id="{id}" o:title=""{}/>"#,
                if washout {
                    r#" gain="19661f" blacklevel="22938f""#
                } else {
                    ""
                }
            ),
            String::new(),
            frame,
            0.,
        )
    } else {
        (
            TEXT,
            "_x0000_t136",
            shape_types::TEXT,
            format!(
                r#"<v:fill opacity="{}"/><v:textpath style="font-family:&quot;{}&quot;;font-size:{}" string="{}"/>"#,
                value(&p.opacity, ".5"),
                value(&p.font, "Cambria"),
                value(&p.size, "1pt"),
                value(&p.text, "DRAFT"),
            ),
            format!(r#"fillcolor="{}" "#, value(&p.color, "#C0C0C0")),
            ["439.9pt", "219.95pt"].map(str::to_owned),
            315.,
        )
    };
    let definition = if (0..tree.elements.len()).any(|i| defines(tree, i, kind)) {
        ""
    } else {
        definition
    };
    let width = value(&p.width, &size[0]);
    let height = value(&p.height, &size[1]);
    let angle = p.rotation.unwrap_or(angle);
    let spid = 2048 + number;
    let run = format!(
        concat!(
            r#"<w:r xmlns:w="{w}" xmlns:v="{VML}" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="{r}"><w:rPr><w:noProof/></w:rPr><w:pict>"#,
            r##"{definition}<v:shape id="{prefix}{number}" o:spid="_x0000_s{spid}" type="#{kind}" "##,
            r#"style="position:absolute;margin-left:0;margin-top:0;width:{width};height:{height};rotation:{angle};z-index:-251655168;"#,
            "mso-position-horizontal:center;mso-position-horizontal-relative:margin;",
            r#"mso-position-vertical:center;mso-position-vertical-relative:margin" o:allowincell="f" {fill}stroked="f">"#,
            "{content}</v:shape></w:pict></w:r>"
        ),
        w = w,
        VML = VML,
        r = r,
        definition = definition,
        prefix = prefix,
        number = number,
        spid = spid,
        kind = kind,
        width = width,
        height = height,
        angle = angle,
        fill = fill,
        content = content
    );
    // A paragraph of the header itself first, then one of a table or a content
    // control: a paragraph of its own would make the header higher.
    let para = (1..tree.elements.len())
        .filter(|&i| {
            let paragraph = &tree.elements[i];
            let mut outer = paragraph.parent;
            while let Some(at) = outer
                && matches!(
                    tree.elements[at].local.as_ref(),
                    b"hdr" | b"sdt" | b"sdtContent" | b"customXml" | b"tbl" | b"tr" | b"tc"
                )
            {
                outer = tree.elements[at].parent;
            }
            outer.is_none()
                && paragraph.is(b"p")
                && namespace(tree, i, &paragraph.prefix) == Some(w.as_bytes())
        })
        .min_by_key(|&i| tree.elements[i].parent != Some(0));
    let container = &tree.elements[para.unwrap_or(0)];
    let body = if para.is_some() {
        run
    } else {
        format!(
            r#"<w:p xmlns:watermark="{VML}" xmlns:w="{w}"><w:pPr><w:pStyle w:val="Header"/></w:pPr>{run}</w:p>"#
        )
    };
    let (start, end, text) = if container.empty {
        let name = qualified(&container.prefix, if para.is_some() { "p" } else { "hdr" });
        let text = format!(">{body}</{name}>");
        (container.tag_end - 2, container.tag_end, text)
    } else {
        (container.close, container.close, body)
    };
    Ok(part_scan::splice(xml, start, end, text.as_bytes()))
}

/// The elements of a header part.
pub(super) fn header(xml: &[u8]) -> Result<Tree> {
    let tree = shape::scan(xml)?;
    if !tree.root()?.is(b"hdr") {
        return Err(shape::invalid());
    }
    Ok(tree)
}

/// The header without its watermarks. A header that would be left without
/// content gets an empty paragraph, except one litchi added for the watermark.
/// Their picture relationships go to `pictures`.
#[inline(never)]
pub(super) fn strip(xml: &[u8], strict: bool, pictures: &mut BTreeSet<String>) -> Result<Vec<u8>> {
    let mut out = xml.to_vec();
    loop {
        let tree = header(&out)?;
        if let Some(mark) = shape::find(&tree).next() {
            mark.pictures(pictures);
            out = mark.remove(&out);
            continue;
        }
        let root = tree.root()?;
        if out.len() < xml.len()
            && tree.children(0).next().is_none()
            && out != empty_header(strict).as_bytes()
        {
            let paragraph = format!("<{}/>", qualified(&root.prefix, "p"));
            out = part_scan::splice(&out, root.close, root.close, paragraph.as_bytes());
        }
        return Ok(out);
    }
}

/// The identifier of the shape type a shape names.
#[inline(never)]
fn shape_type(shape: &Element) -> Option<&str> {
    Some(shape.attribute(b"type")?.trim_start_matches('#'))
}

/// Whether element `i` defines the VML shape type `kind`.
#[inline(never)]
fn defines(tree: &Tree, i: usize, kind: &str) -> bool {
    let e = &tree.elements[i];
    e.is(b"shapetype")
        && e.attribute(b"id") == Some(kind)
        && namespace(tree, i, &e.prefix) == Some(VML.as_bytes())
}

impl Mark<'_> {
    #[inline(never)]
    fn remove(&self, xml: &[u8]) -> Vec<u8> {
        let tree = self.tree;
        let shape = &tree.elements[self.index];
        let mut at = self.alternate.unwrap_or(self.index);
        let kind = shape_type(shape);
        let mut shapes = tree.elements.iter().filter(|e| e.is(b"shape"));
        let shared = shapes.any(|e| e.start != shape.start && shape_type(e) == kind);
        let mut cuts = Vec::new();
        while let Some(parent) = tree.elements[at].parent {
            if self.gallery == Some(at) {
                break;
            }
            let outer = &tree.elements[parent];
            if outer.is(b"group")
                && namespace(tree, parent, &outer.prefix) == Some(VML.as_bytes())
                && xml[outer.tag_end..tree.elements[at].start]
                    .iter()
                    .all(u8::is_ascii_whitespace)
                && xml[tree.elements[at].end..outer.close]
                    .iter()
                    .all(u8::is_ascii_whitespace)
            {
                at = parent;
                continue;
            }
            if !matches!(
                outer.local.as_ref(),
                b"pict" | b"r" | b"p" | b"sdtContent" | b"sdt"
            ) {
                break;
            }
            if outer.is(b"p")
                && self.gallery.is_none()
                && !xml[outer.start..outer.tag_end].starts_with(b"<w:p xmlns:watermark=")
            {
                break;
            }
            if (outer.is(b"sdtContent") || outer.is(b"sdt")) && self.gallery.is_none() {
                break;
            }
            let mut only = true;
            for sibling in tree.children(parent).filter(|&i| i != at) {
                let e = &tree.elements[sibling];
                if outer.is(b"pict")
                    && !shared
                    && kind.is_some_and(|kind| defines(tree, sibling, kind))
                {
                    cuts.push((e.start, e.end, Vec::new()));
                } else if !(outer.is(b"r") && e.is(b"rPr")
                    || outer.is(b"p") && e.is(b"pPr")
                    || outer.is(b"sdt") && (e.is(b"sdtPr") || e.is(b"sdtEndPr")))
                {
                    only = false;
                }
            }
            if !only {
                break;
            }
            at = parent;
        }
        let removed = &tree.elements[at];
        // The shape type may lie inside the run that goes.
        cuts.retain(|cut| cut.1 <= removed.start || removed.end <= cut.0);
        cuts.push((removed.start, removed.end, self.kept_paragraph(xml, at)));
        shape::apply(xml, cuts)
    }

    /// What stays in place of element `at`, which a content control for
    /// watermarks is or holds: its paragraph without the shape, when the
    /// table cell, header or text box around it would not end with one.
    #[inline(never)]
    fn kept_paragraph(&self, xml: &[u8], at: usize) -> Vec<u8> {
        let tree = self.tree;
        let (Some(_), Some(parent)) = (self.gallery, tree.elements[at].parent) else {
            return Vec::new();
        };
        // The paragraph around the shape, at any depth inside `at`, and
        // whether something that goes with the watermark declares namespaces
        // which the paragraph may use.
        let (mut paragraph, mut declared) = (None, false);
        let mut inside = Some(self.index);
        while let Some(i) = inside {
            let element = &tree.elements[i];
            if element.is(b"p") {
                (paragraph, declared) = (Some(i), false);
            } else {
                declared |= !element.declarations.is_empty();
            }
            inside = element.parent.filter(|_| i != at);
        }
        if paragraph.is_none() && !holds_blocks(tree, parent)
            || ends_with_paragraph(tree, parent, at)
        {
            return Vec::new();
        }
        let Some(paragraph) = paragraph.filter(|_| !declared) else {
            let name = qualified(&tree.elements[parent].prefix, "p");
            return format!("<{name}/>").into_bytes();
        };
        let element = &tree.elements[paragraph];
        let mut kept = xml[element.start..element.tag_end].to_vec();
        if let Some(properties) = tree.child(paragraph, b"pPr") {
            let properties = &tree.elements[properties];
            kept.extend_from_slice(&xml[properties.start..properties.end]);
        }
        kept.extend_from_slice(&xml[element.close..element.end]);
        kept
    }
}

/// Whether `parent` holds paragraphs, directly or as a content control around
/// them, and not runs.
fn holds_blocks(tree: &Tree, parent: usize) -> bool {
    let mut at = parent;
    while tree.elements[at].is(b"sdtContent")
        && let Some(control) = tree.elements[at].parent
        && let Some(outer) = tree.elements[control].parent
    {
        at = outer;
    }
    [&b"hdr"[..], b"tc", b"txbxContent"]
        .iter()
        .any(|name| tree.elements[at].is(name))
}

/// Whether the last block in `parent`, apart from `without`, is or ends with a
/// paragraph.
fn ends_with_paragraph(tree: &Tree, parent: usize, without: usize) -> bool {
    let block = |&i: &usize| {
        i != without
            && matches!(
                tree.elements[i].local.as_ref(),
                b"p" | b"tbl" | b"sdt" | b"sdtContent" | b"customXml" | b"altChunk"
            )
    };
    let mut at = parent;
    while let Some(last) = tree.children(at).filter(block).last() {
        if tree.elements[last].is(b"p") {
            return true;
        }
        if tree.elements[last].is(b"tbl") {
            return false;
        }
        at = last;
    }
    false
}
