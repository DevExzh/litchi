//! Resolve one frame's graphic properties once for a property iteration.
use super::{FrameProperty as P, Kind, Node, Ns, xml};
use std::borrow::Cow;

static GRAPHIC: &[P] = &[
    P::Wrap,
    P::Layer,
    P::Horizontal,
    P::Vertical,
    P::HorizontalRel,
    P::VerticalRel,
    P::Protect,
];

/// Borrowed values on the frame's graphic style, including inherited values.
#[doc(hidden)]
#[derive(Debug, Default)]
pub struct FrameStyle<'a> {
    values: [Option<&'a str>; GRAPHIC.len()],
    /// The frame names a style that the document does not define.
    pub missing: bool,
    /// The style has effective properties other than [`FrameProperty`].
    ///
    /// [`FrameProperty`]: super::FrameProperty
    pub extra: bool,
    /// The style is the standard text frame style with nothing but
    /// [`FrameProperty`] changed, as a new text box has it.
    ///
    /// [`FrameProperty`]: super::FrameProperty
    pub standard: bool,
}

impl<'a> FrameStyle<'a> {
    pub fn get(&self, key: P) -> Option<Cow<'a, str>> {
        let slot = (key as usize).checked_sub(P::Wrap as usize)?;
        self.values.get(slot)?.map(xml::unescape)
    }
}

/// Producers write many properties of a frame with the value that has no
/// effect. Only the others are formatting of their own.
fn neutral(key: &str, value: &str) -> bool {
    matches!(
        value,
        "none" | "false" | "standard" | "hidden" | "transparent" | "no-limit" | "100%"
    ) || (value.contains('0')
        && !value.bytes().any(|b| (b'1'..=b'9').contains(&b))
        && !key.ends_with("opacity")
        && !key.ends_with("gamma"))
}

impl<'a> Node<'a> {
    #[doc(hidden)]
    #[inline(never)]
    pub fn frame_style(self) -> FrameStyle<'a> {
        let mut values = FrameStyle::default();
        let Some(name) = self.style_name() else {
            return values;
        };
        let Some(mut style) = self.body().style_in_family(&name, "graphic") else {
            values.missing = true;
            return values;
        };
        let mut own = false;
        for _ in 0..=self.body().tree().common_names.len().min(64) {
            if let Some(tag) = super::super::table::properties(style, "graphic-properties") {
                let (_, p) = style.source();
                for (k, v) in xml::attributes(tag) {
                    if let Some(i) = GRAPHIC.iter().position(|key| {
                        let (ns, local) = key.name();
                        p.is(k.as_bytes(), ns, local)
                    }) {
                        values.values[i].get_or_insert(v);
                    } else {
                        values.extra |= !neutral(k, v);
                        own |= !values.standard;
                    }
                }
            }
            values.standard |= style.parent_name().as_deref() == Some("Frame");
            let Some(parent) = style.parent_style() else {
                break;
            };
            style = parent;
        }
        values.standard &= !own;
        values
    }

    /// Only plain paragraphs and their whitespace controls can be
    /// represented by a single text box add. Check indexed spans and gaps
    /// without walking or decoding the contents of a table or field.
    #[doc(hidden)]
    pub fn plain_box(self) -> bool {
        if xml::attributes(self.start_tag()).any(|(k, _)| !k.starts_with("xmlns:")) {
            return false;
        }
        let mut at = self.content_range().start;
        for p in self.children() {
            if p.kind() != Kind::Paragraph
                || p.range().start != at
                || xml::attributes(p.start_tag()).next().is_some()
            {
                return false;
            }
            at = p.content_range().start;
            for run in p.children() {
                if run.kind() != Kind::Text || run.range().start != at {
                    return false;
                }
                at = run.range().end;
            }
            if at != p.content_range().end {
                return false;
            }
            at = p.range().end;
        }
        at == self.content_range().end
    }

    /// A minimum is not a fixed extent. The body index also makes
    /// draw:a transparent, so check its opening tag at the frame boundary.
    #[doc(hidden)]
    pub fn needs_frame_context(self) -> bool {
        if xml::attributes(self.start_tag()).any(|(key, _)| {
            matches!(
                key.rsplit(':').next(),
                Some("min-height" | "min-width" | "transform")
            )
        }) {
            return true;
        }

        let before = self.body().content()[..self.range().start].trim_end();
        before.rfind('<').is_some_and(|i| {
            if before[i..].starts_with("</") {
                return false;
            }
            let p = self.body().prefixes();
            let name = xml::tag_name(&before[i..]).as_bytes();
            p.is(name, Ns::Draw, "a") || p.is(name, Ns::Text, "a")
        })
    }
}
