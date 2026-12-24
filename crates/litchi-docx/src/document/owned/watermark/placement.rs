//! Insert an anchored run without increasing header height. On removal, prune
//! only its private wrappers, leaving unrelated paragraph content in place.
use super::shape::{self, Mark, PICTURE, TEXT, VML, namespace};
use super::{WatermarkShape, stories};
use crate::ImageWatermark;
use crate::document::Result;
use crate::part_scan::{self, Tree, escape, qualified};
use crate::writer::watermark::shape_types;

pub(super) fn empty_header(word: &str) -> String {
    // Distinguish a header we supplied from an existing empty or linked story.
    format!(r#"<w:hdr xmlns:w="{word}" xmlns:watermark="{VML}"></w:hdr>"#)
}

pub(super) fn insert(
    xml: &[u8],
    tree: &Tree,
    number: u32,
    strict: bool,
    p: &WatermarkShape,
    picture: Option<(&ImageWatermark, &str)>,
) -> Vec<u8> {
    let w = if strict {
        stories::STRICT_WORD_NAMESPACE
    } else {
        stories::WORD_NAMESPACE
    };
    let r = stories::relationships_namespace(strict);
    let (prefix, kind, definition, content, width, height, angle) = if let Some((image, id)) =
        picture
    {
        let (x, y) = image.dimensions_pt();
        let scale = (440.0 / x).min(1.0);
        (
            PICTURE,
            "_x0000_t75",
            shape_types::PICTURE,
            format!(r#"<v:imagedata r:id="{id}" o:title="" gain="19661f" blacklevel="22938f"/>"#),
            format!("{}pt", x * scale),
            format!("{}pt", y * scale),
            0.,
        )
    } else {
        let opacity = escape(p.opacity.as_deref().unwrap_or(".5"));
        let font = escape(p.font.as_deref().unwrap_or("Cambria"));
        let size = escape(p.size.as_deref().unwrap_or("1pt"));
        let text = escape(p.text.as_deref().unwrap_or("DRAFT"));
        (
            TEXT,
            "_x0000_t136",
            shape_types::TEXT,
            format!(
                r#"<v:fill opacity="{opacity}"/><v:textpath style="font-family:&quot;{font}&quot;;font-size:{size}" string="{text}"/>"#
            ),
            "439.9pt".to_owned(),
            "219.95pt".to_owned(),
            315.,
        )
    };
    let definition = if tree.elements.iter().enumerate().any(|(i, e)| {
        e.is(b"shapetype")
            && e.attribute(b"id") == Some(kind)
            && namespace(tree, i, &e.prefix) == Some(VML.as_bytes())
    }) {
        ""
    } else {
        definition
    };
    let width = escape(p.width.as_deref().unwrap_or(&width));
    let height = escape(p.height.as_deref().unwrap_or(&height));
    let angle = p.rotation.unwrap_or(angle);
    let fill = if picture.is_none() {
        format!(
            r#"fillcolor="{}" "#,
            escape(p.color.as_deref().unwrap_or("#C0C0C0"))
        )
    } else {
        String::new()
    };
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
    let paragraph = |i: &usize| {
        tree.elements[*i].is(b"p")
            && namespace(tree, *i, &tree.elements[*i].prefix) == Some(w.as_bytes())
    };
    let para = tree.children(0).find(paragraph).or_else(|| {
        (0..tree.elements.len()).filter(paragraph).find(|&i| {
            std::iter::successors(tree.elements[i].parent, |&at| tree.elements[at].parent).all(
                |at| {
                    matches!(
                        tree.elements[at].local.as_ref(),
                        b"hdr" | b"sdt" | b"sdtContent" | b"customXml" | b"tbl" | b"tr" | b"tc"
                    )
                },
            )
        })
    });
    let container = &tree.elements[para.unwrap_or(0)];
    let body = if para.is_some() {
        run
    } else {
        format!(
            r#"<w:p xmlns:watermark="{VML}" xmlns:w="{w}"><w:pPr><w:pStyle w:val="Header"/></w:pPr>{run}</w:p>"#
        )
    };
    if container.empty {
        let name = qualified(&container.prefix, if para.is_some() { "p" } else { "hdr" });
        part_scan::splice(
            xml,
            container.tag_end - 2,
            container.tag_end,
            format!(">{body}</{name}>").as_bytes(),
        )
    } else {
        part_scan::splice(xml, container.close, container.close, body.as_bytes())
    }
}

/// The header without its watermarks. A header litchi did not make keeps one
/// paragraph, as Word requires.
pub(super) fn strip(xml: &[u8], tree: &Tree) -> Result<Vec<u8>> {
    let Some(mut out) = shape::find(tree).next().map(|mark| mark.remove(xml)) else {
        return Ok(xml.to_vec());
    };
    loop {
        let tree = shape::scan(&out)?;
        let next = shape::find(&tree).next().map(|mark| mark.remove(&out));
        let Some(next) = next else {
            let root = tree.root()?;
            let made = [stories::WORD_NAMESPACE, stories::STRICT_WORD_NAMESPACE]
                .iter()
                .any(|w| out == empty_header(w).as_bytes());
            if made || root.empty || tree.children(0).next().is_some() {
                return Ok(out);
            }
            let paragraph = format!("<{}/>", qualified(&root.prefix, "p"));
            return Ok(part_scan::splice(
                &out,
                root.close,
                root.close,
                paragraph.as_bytes(),
            ));
        };
        out = next;
    }
}

impl Mark<'_> {
    fn remove(&self, xml: &[u8]) -> Vec<u8> {
        let tree = self.tree;
        let shape = &tree.elements[self.index];
        let mut at = self.alternate.unwrap_or(self.index);
        let kind = shape.attribute(b"type").map(|s| s.trim_start_matches('#'));
        let shared = tree.elements.iter().enumerate().any(|(i, e)| {
            i != self.index
                && e.is(b"shape")
                && e.attribute(b"type").map(|s| s.trim_start_matches('#')) == kind
        });
        let mut private_type = None;
        while let Some(parent) = tree.elements[at].parent {
            let outer = &tree.elements[parent];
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
                    && kind.is_some()
                    && e.is(b"shapetype")
                    && e.attribute(b"id") == kind
                    && namespace(tree, sibling, &e.prefix) == Some(VML.as_bytes())
                {
                    private_type = Some(e);
                } else if !(outer.is(b"r") && e.is(b"rPr")
                    || outer.is(b"p") && e.is(b"pPr")
                    || outer.is(b"sdt") && e.is(b"sdtPr"))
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
        let mut out = part_scan::splice(xml, removed.start, removed.end, b"");
        if let Some(t) = private_type
            && (t.end <= removed.start || t.start >= removed.end)
        {
            let shift = if t.start >= removed.end {
                removed.end - removed.start
            } else {
                0
            };
            out.drain(t.start - shift..t.end - shift);
        }
        out
    }
}
