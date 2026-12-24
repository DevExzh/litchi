//! The visible DrawingML copy paired with a VML fallback.
use super::WatermarkShape;
use super::shape::{Edits, Mark, invalid, relation, tag};
use crate::document::{Error, Result};
use crate::part_scan::{Element, Tree, escape};

pub(super) const MC: &[u8] = b"http://schemas.openxmlformats.org/markup-compatibility/2006";

fn extent(value: &str) -> Result<f64> {
    let (n, scale) = if let Some(n) = value.strip_suffix("cm") {
        (n, 360_000.0)
    } else if let Some(n) = value.strip_suffix("in") {
        (n, 914_400.0)
    } else {
        (value.trim_end_matches("pt"), 12_700.0)
    };
    Ok(n.parse::<f64>().map_err(|_| invalid())? * scale)
}

/// The attribute text for `value`. The two copies round differently, so an
/// attribute within `tolerance` of a value that stays the same is kept.
fn number(stored: Option<&str>, value: f64, same: bool, tolerance: f64) -> Option<String> {
    let near = stored
        .unwrap_or("0")
        .parse::<f64>()
        .is_ok_and(|n| (n - value).abs() <= if same { tolerance } else { 0.5 });
    (!near).then(|| format!("{value:.0}"))
}

impl<'a> Mark<'a> {
    pub(super) fn alternate_image(&self) -> Option<&'a str> {
        let (i, _) = descendants(self.tree, self.alternate?).find(|(_, e)| e.is(b"blip"))?;
        Some(relation(self.tree, i, b":embed")?.1)
    }

    #[inline(never)]
    pub(super) fn update_choice(
        &self,
        xml: &[u8],
        p: &WatermarkShape,
        id: Option<&str>,
        resolve: fn(&str) -> Option<String>,
        edits: &mut Edits,
    ) -> Result<()> {
        let Some(root) = self.alternate else {
            return Ok(());
        };
        let (tree, old) = (self.tree, &self.values);
        let opacity = |v: &Option<String>| v.as_deref().and_then(|v| v.parse::<f64>().ok());
        let color = old.color.as_deref().and_then(resolve);
        for (key, differs) in [
            ("font", p.font.is_some() && p.font != old.font),
            ("size", p.size.is_some() && p.size != old.size),
            (
                "opacity",
                p.opacity.is_some() && opacity(&p.opacity) != opacity(&old.opacity),
            ),
            ("color", p.color.is_some() && p.color != color),
        ] {
            if differs {
                return Err(Error::Watermark(key));
            }
        }
        let mut choices = tree
            .children(root)
            .filter(|&c| tree.elements[c].is(b"Choice"))
            .peekable();
        if choices.peek().is_none() {
            return Err(Error::Watermark(""));
        }
        for choice in choices {
            self.update_drawing(xml, choice, p, id, edits)?;
        }
        Ok(())
    }

    #[inline(never)]
    fn update_drawing(
        &self,
        xml: &[u8],
        choice: usize,
        p: &WatermarkShape,
        id: Option<&str>,
        edits: &mut Edits,
    ) -> Result<()> {
        let (tree, old) = (self.tree, &self.values);
        let sizes = [
            ("width", &p.width, &old.width),
            ("height", &p.height, &old.height),
        ];
        let mut next = [("cx", None, false), ("cy", None, false)];
        for (slot, (_, value, before)) in next.iter_mut().zip(&sizes) {
            slot.1 = value.as_deref().map(extent).transpose()?;
            slot.2 = value == before;
        }
        let turn = p.rotation.map(|angle| angle * 60_000.);
        let turn = [("rot", turn, p.rotation == old.rotation), ("", None, true)];
        let (mut extents, mut transforms) = (0, 0);
        let mut pictures = Vec::new();
        let mut texts = Vec::new();
        for (i, e) in descendants(tree, choice) {
            let under = |local: &[u8]| e.parent.is_some_and(|j| tree.elements[j].is(local));
            let (values, tolerance) = if (e.is(b"extent") && (under(b"anchor") || under(b"inline")))
                || (e.is(b"ext") && under(b"xfrm"))
            {
                extents += 1;
                (&next, 1270.)
            } else if e.is(b"xfrm") {
                transforms += 1;
                (&turn, 1000.)
            } else if e.is(b"blip") {
                pictures.push(i);
                continue;
            } else {
                if e.is(b"t") && under(b"r") {
                    texts.push(e);
                }
                continue;
            };
            let [x, y] = values.map(|(key, value, same)| {
                let stored = e.attribute(key.as_bytes());
                (key, value.and_then(|v| number(stored, v, same, tolerance)))
            });
            tag(
                xml,
                edits,
                e,
                [(x.0, x.1.as_deref()), (y.0, y.1.as_deref())],
            )?;
        }
        for (key, value, before) in &sizes {
            if value.is_some() && value != before && extents != 2 {
                return Err(Error::Watermark(key));
            }
        }
        if p.rotation.is_some() && p.rotation != old.rotation && transforms != 1 {
            return Err(Error::Watermark("rotation"));
        }
        if let Some(id) = id {
            let &[i] = pictures.as_slice() else {
                return Err(Error::Watermark("image"));
            };
            // A linked file or a vector original would still show the old picture.
            let e = &tree.elements[i];
            let other = descendants(tree, i).any(|(_, e)| e.is(b"svgBlip"))
                || e.attributes.iter().any(|(k, _)| k.ends_with(b":link"));
            let (attr, _) = relation(tree, i, b":embed")
                .filter(|_| !other)
                .ok_or(Error::Watermark("image"))?;
            tag(xml, edits, e, [(attr, Some(id)), ("", None)])?;
        }
        if let Some(text) = &p.text {
            let outer = &tree.elements[choice];
            if crate::part_scan::run_text(&xml[outer.start..outer.end], &[])? != *text {
                let [e] = texts.as_slice() else {
                    return Err(Error::Watermark("text"));
                };
                if e.empty {
                    return Err(Error::Watermark("text"));
                }
                edits.push((e.tag_end, e.close, escape(text).into_bytes()));
            }
        }
        Ok(())
    }
}

fn descendants(tree: &Tree, root: usize) -> impl Iterator<Item = (usize, &Element)> {
    tree.elements
        .iter()
        .enumerate()
        .skip(root + 1)
        .take_while(move |(_, e)| e.depth > tree.elements[root].depth)
}
