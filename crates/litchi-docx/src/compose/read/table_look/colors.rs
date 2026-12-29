//! A themed colour can supersede a cached value, including an automatic one.

use super::super::{dom::Node, props};
use super::TextResolver;
use crate::color::Theme;
use crate::compose::{Shading, ShadingPattern, TableBorders};
use crate::properties::{Color, HexColor};
use litchi_core::RGBColor;

impl TextResolver<'_> {
    /// Report an unreadable colour even when there is a literal fallback.
    fn paint(&self, node: Node<'_>, key: &str, color: &mut Option<RGBColor>) -> bool {
        let (theme, tint, shade) = if key == "fill" {
            ("themeFill", "themeFillTint", "themeFillShade")
        } else {
            ("themeColor", "themeTint", "themeShade")
        };
        let raw = node.attr(key);
        let Some(name) = node.attr(theme).filter(|v| *v != "none") else {
            return raw.is_some() && props::color(raw).is_none();
        };
        let byte = |key| {
            node.attr(key)
                .map(|v| u8::from_str_radix(v, 16))
                .transpose()
        };
        let (Some(theme), Ok(theme_tint), Ok(theme_shade)) =
            (Theme::parse(name), byte(tint), byte(shade))
        else {
            return true;
        };
        let value = color.map_or(HexColor::Auto, |c| HexColor::Rgb([c.r, c.g, c.b]));
        let Some(HexColor::Rgb([r, g, b])) = self.resolver().and_then(|r| {
            r.theme_color(Color {
                value,
                theme: Some(theme),
                theme_tint,
                theme_shade,
            })
        }) else {
            return true;
        };
        *color = Some(RGBColor { r, g, b });
        false
    }

    pub(super) fn borders(&self, node: Option<Node<'_>>, lines: &mut TableBorders) -> bool {
        let Some(node) = node else { return false };
        let mut lost = false;
        for line in node.elements() {
            let side = match line.name() {
                "top" => &mut lines.top,
                "bottom" => &mut lines.bottom,
                "left" | "start" => &mut lines.left,
                "right" | "end" => &mut lines.right,
                "insideH" => &mut lines.inside_horizontal,
                "insideV" => &mut lines.inside_vertical,
                _ => continue,
            };
            if let Some(side) = side
                && !matches!(line.attr("val"), Some("nil" | "none"))
            {
                lost |= self.paint(line, "color", &mut side.color);
            }
        }
        lost
    }

    pub(super) fn shading(&self, node: Option<Node<'_>>, fill: &mut Option<Shading>) -> bool {
        let (Some(node), Some(fill)) = (node, fill) else {
            return false;
        };
        if fill.pattern == ShadingPattern::NIL {
            return false;
        }
        let mut lost = false;
        if fill.pattern != ShadingPattern(0) {
            lost |= self.paint(node, "color", &mut fill.color);
        }
        if fill.pattern != ShadingPattern(1) {
            lost |= self.paint(node, "fill", &mut fill.fill);
        }
        lost
    }

    pub(super) fn invalid_text(&self, node: Node<'_>) -> bool {
        node.elements().any(|n| match n.name() {
            "b" | "i" | "bCs" | "iCs" => !matches!(
                n.attr("val"),
                None | Some("true" | "false" | "1" | "0" | "on" | "off")
            ),
            "sz" | "szCs" => n.attr("val").and_then(|v| v.parse::<u16>().ok()).is_none(),
            "color" => {
                (n.attr("val").is_none() && matches!(n.attr("themeColor"), None | Some("none")))
                    || self.paint(n, "val", &mut props::color(n.attr("val")).flatten())
            },
            _ => false,
        })
    }
}
