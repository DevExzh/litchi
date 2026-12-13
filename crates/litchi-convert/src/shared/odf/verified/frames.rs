//! Drawing and placeholder profiles for an explicit Impress page. Keep
//! graphic, paragraph, run and placeholder definitions distinct, even when
//! the producer gives them the same name.

use super::*;
use crate::shared::odf::units::parse_length;
use std::collections::BTreeMap;

#[derive(Default)]
pub(super) struct Frames {
    graphic: BTreeSet<String>,
    presentation: BTreeSet<String>,
    paragraph: BTreeMap<String, u16>,
    text: BTreeMap<String, u16>,
    pub(super) visible_text: bool,
    title: bool,
    body: bool,
    has_notes: bool,
}

const CLASS: (&str, &str) = (PRESENTATIONNS, "class");
const STYLE: (&str, &str) = (PRESENTATIONNS, "style-name");
const TEXT_STYLE: (&str, &str) = (TEXTNS, "style-name");
const FILL: (&str, &str) = (DRAWNS, "fill");
const STROKE: (&str, &str) = (DRAWNS, "stroke");
const PAINT: (&str, &str) = (DRAWNS, "fill-color");
const INK: (&str, &str) = (SVGNS, "stroke-color");
const WEIGHT: (&str, &str) = (SVGNS, "stroke-width");

fn child<'a>(n: Node<'a, 'a>, key: (&str, &str)) -> Option<Node<'a, 'a>> {
    let mut it = n.children().filter(Node::is_element);
    let c = it.next()?;
    (c.has_tag_name(key) && it.next().is_none()).then_some(c)
}

fn units(n: Node<'_, '_>, key: &str) -> Option<i64> {
    let emu = parse_length(n.attribute((SVGNS, key))?)?.emu()?;
    (!emu.rounded && emu.value % 360 == 0).then_some(emu.value / 360)
}

impl Frames {
    pub(super) fn begin_page(&mut self) {
        self.title = false;
        self.body = false;
        self.has_notes = false;
    }

    pub(super) fn style(&mut self, n: Node<'_, '_>) -> Option<()> {
        let id = n.attribute((STYLENS, "name"))?;
        if !fields(n, &[(STYLENS, "name"), (STYLENS, "family")]) || !simple_name(id) {
            return None;
        }
        let size =
            self.graphic.len() + self.presentation.len() + self.paragraph.len() + self.text.len();
        if size >= 64 {
            return None;
        }
        let prop = |key| child(n, (STYLENS, key));
        match n.attribute((STYLENS, "family"))? {
            "graphic" => {
                let p = prop("graphic-properties")?;
                (leaf(p, &[FILL, PAINT, STROKE, INK, WEIGHT])
                    && p.attribute(FILL)? == "solid"
                    && hex_color(p.attribute(PAINT)?)
                    && p.attribute(STROKE)? == "solid"
                    && hex_color(p.attribute(INK)?)
                    && p.attribute(WEIGHT)? == "0.03cm"
                    && self.graphic.insert(id.into()))
                .then_some(())
            },
            "presentation" => {
                let p = prop("graphic-properties")?;
                let anchor = (DRAWNS, "textarea-vertical-align");
                let pad = (FONS, "padding");
                (leaf(p, &[FILL, STROKE, anchor, pad])
                    && p.attribute(FILL)? == "none"
                    && p.attribute(STROKE)? == "none"
                    && p.attribute(anchor)? == "top"
                    && p.attribute(pad)? == "0cm"
                    && self.presentation.insert(id.into()))
                .then_some(())
            },
            "paragraph" => {
                let p = prop("paragraph-properties")?;
                let align = (FONS, "text-align");
                let line = (FONS, "line-height");
                let height = positive_points(p.attribute(line)?, 14..=22)?;
                (leaf(p, &[align, line])
                    && p.attribute(align)? == "start"
                    && self.paragraph.insert(id.into(), height).is_none())
                .then_some(())
            },
            "text" => {
                let p = prop("text-properties")?;
                let font = (FONS, "font-family");
                let size = (FONS, "font-size");
                let color = (FONS, "color");
                let points = positive_points(p.attribute(size)?, 10..=18)?;
                (leaf(p, &[font, size, color])
                    && matches!(points, 10 | 12 | 14 | 18)
                    && p.attribute(font)? == "Liberation Sans"
                    && hex_color(p.attribute(color)?)
                    && self.text.insert(id.into(), points).is_none())
                .then_some(())
            },
            _ => None,
        }
    }

    pub(super) fn object(&mut self, n: Node<'_, '_>) -> Option<()> {
        if !fields(
            n,
            &[
                (SVGNS, "x"),
                (SVGNS, "y"),
                (SVGNS, "width"),
                (SVGNS, "height"),
                (DRAWNS, "style-name"),
                CLASS,
                STYLE,
            ],
        ) {
            return None;
        }
        let (x, y, w, h) = (
            units(n, "x")?,
            units(n, "y")?,
            units(n, "width")?,
            units(n, "height")?,
        );
        if w < 100 || h < 100 || x < 0 || y < 0 || x + w > 25000 || y + h > 15750 {
            return None;
        }
        if n.has_tag_name((DRAWNS, "custom-shape")) {
            let g = child(n, (DRAWNS, "enhanced-geometry"))?;
            return (n.attribute(CLASS).is_none()
                && n.attribute(STYLE).is_none()
                && self.graphic.contains(n.attribute((DRAWNS, "style-name"))?)
                && leaf(g, &[(DRAWNS, "type")])
                && g.attribute((DRAWNS, "type"))? == "rectangle")
                .then_some(());
        }
        if n.attribute((DRAWNS, "style-name")).is_some() {
            return None;
        }
        if let Some(pic) = child(n, (DRAWNS, "image")) {
            let href = pic
                .attribute((XLINKNS, "href"))?
                .strip_prefix("Pictures/")?;
            return (n.attribute(CLASS).is_none()
                && n.attribute(STYLE).is_none()
                && leaf(pic, &[(XLINKNS, "href"), (XLINKNS, "type")])
                && pic.attribute((XLINKNS, "type"))? == "simple"
                && href.ends_with(".png")
                && !href.contains('/'))
            .then_some(());
        }
        // An absolute line height avoids importing the target theme's
        // percentage leading. Restrict origins to tenth-inch grid lines.
        if y % 254 != 0 || !self.presentation.contains(n.attribute(STYLE)?) {
            return None;
        }
        let text = self.paragraph(n, w, h)?;
        self.visible_text = true;
        match n.attribute(CLASS)? {
            "title" if !self.title && n.parent_element()?.attribute((DRAWNS, "name"))? == text => {
                self.title = true
            },
            "outline" if !self.body => self.body = true,
            _ => return None,
        }
        Some(())
    }

    pub(super) fn notes(&mut self, n: Node<'_, '_>) -> Option<()> {
        if self.has_notes || !fields(n, &[]) {
            return None;
        }
        let f = child(n, (DRAWNS, "frame"))?;
        if !fields(
            f,
            &[
                (SVGNS, "x"),
                (SVGNS, "y"),
                (SVGNS, "width"),
                (SVGNS, "height"),
                STYLE,
                CLASS,
            ],
        ) || !matches_notes_slot(f)
            || !self.presentation.contains(f.attribute(STYLE)?)
        {
            return None;
        }
        self.paragraph(f, 15239, 11429)?;
        self.has_notes = true;
        Some(())
    }

    fn paragraph<'a>(&self, n: Node<'a, 'a>, w: i64, h: i64) -> Option<&'a str> {
        let b = child(n, (DRAWNS, "text-box"))?;
        let p = child(b, (TEXTNS, "p"))?;
        let run = child(p, (TEXTNS, "span"))?;
        let line = *self.paragraph.get(p.attribute(TEXT_STYLE)?)?;
        let size = *self.text.get(run.attribute(TEXT_STYLE)?)?;
        let text = run.text()?;
        if !fields(b, &[])
            || !fields(p, &[TEXT_STYLE])
            || run.attributes().len() != 1
            || run.children().count() != 1
            || !plain(text, 48)
            || line != size + 4
            || w < text.len() as i64 * i64::from(size) * 36
            || h < i64::from(line) * 36
        {
            return None;
        }
        Some(text)
    }
}

/// These are the currently emitted notes placeholder's inclusive bounds
/// on a stock PowerPoint notes master, in hundredths of a millimetre.
pub(crate) fn matches_notes_slot(n: Node<'_, '_>) -> bool {
    n.attribute(CLASS) == Some("notes")
        && units(n, "x") == Some(1905)
        && units(n, "y") == Some(12065)
        && units(n, "width") == Some(15239)
        && units(n, "height") == Some(11429)
}
