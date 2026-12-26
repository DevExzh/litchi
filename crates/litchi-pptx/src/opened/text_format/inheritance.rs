//! Inherited DrawingML paragraph and character properties.

mod table;
pub use table::TableTextStyles;

use super::{Node, children, element_attribute, element_scope, guard, root};
use crate::authoring::placeholder_family;
use crate::presentation_properties::metadata::color_map::Map;
use guard::Namespace::{Drawing, Presentation};
use litchi_drawingml::text::body::{ParagraphProperties, RunProperties, reader};
use quick_xml::{Reader, events::Event, name::NamespaceResolver};

/// The text styles owned by one presentation, master, layout, shape or cell.
/// Values are authored sizes, before any `normAutofit` font scale is applied.
#[derive(Default)]
pub struct TextStyles {
    /// The shape or cell's list style, or the presentation's default style.
    pub local: TextStyle,
    /// Master title, body and other text styles, in that order.
    pub master: [TextStyle; 3],
    /// The owner's explicit colour mapping.
    pub colors: Option<Map>,
    placeholders: Vec<TextStyle>,
}

/// The defaults for one text body, with the placeholder identity if present.
#[derive(Default)]
pub struct TextStyle {
    /// The authored index. An absent index matches zero on the layout.
    pub index: Option<u32>,
    /// The placeholder type, including the default `obj`.
    pub kind: Option<String>,
    /// Shape style font reference, with the colour of its glyphs.
    pub reference: Option<Box<RunProperties>>,
    levels: Vec<(Option<u8>, ParagraphProperties)>,
    hover: Vec<(usize, usize)>,
}

impl TextStyle {
    /// The requested level followed by its `defPPr` fallback.
    pub fn paragraphs(&self, level: u8) -> impl Iterator<Item = &ParagraphProperties> {
        [Some(level), None].into_iter().filter_map(move |wanted| {
            self.levels
                .iter()
                .find(|(at, _)| *at == wanted)
                .map(|(_, p)| p)
        })
    }

    /// Whether a run has a mouse-over action that can affect its colour.
    pub fn has_hover(&self, paragraph: usize, run: usize) -> bool {
        self.hover.binary_search(&(paragraph, run)).is_ok()
    }

    fn family(&self) -> Option<&str> {
        let kind = self.kind.as_deref()?;
        Some(match kind {
            "pic" | "tbl" | "chart" | "dgm" | "media" | "clipArt" => "body",
            _ => placeholder_family(kind),
        })
    }

    /// Select title, body or other master text by placeholder family.
    pub fn master_index(&self) -> usize {
        match self.family() {
            Some("title") => 0,
            Some("body") => 1,
            _ => 2,
        }
    }
}

impl TextStyles {
    /// Read a cell's list style in its graphic frame's namespace scope.
    ///
    /// # Errors
    /// Returns an error for malformed XML.
    pub fn cell(cell: crate::table::Cell<'_>) -> crate::Result<Self> {
        Self::scoped(cell.xml()?, cell.scoped_reader(None)?.resolver())
    }

    /// Select the layout placeholder by index, including the default zero.
    pub fn layout_placeholder(&self, shape: &TextStyle) -> Option<&TextStyle> {
        let family = shape.family()?;
        let same_index = |p: &&TextStyle| p.index.unwrap_or(0) == shape.index.unwrap_or(0);
        let same_family = |p: &&TextStyle| p.family() == Some(family);
        let mut candidates = self.placeholders.iter().filter(same_index);
        candidates.clone().find(same_family).or_else(|| {
            if family == "title" {
                self.placeholders.iter().find(same_family)
            } else if shape.index.is_some() {
                candidates.find(|p| p.family() != Some("title"))
            } else {
                None
            }
        })
    }

    /// A layout placeholder follows its master's family, independent of index.
    pub fn master_placeholder(&self, shape: &TextStyle) -> Option<&TextStyle> {
        let family = shape.family()?;
        self.placeholders
            .iter()
            .find(|p| p.kind.as_deref() == Some(family))
            .or_else(|| {
                self.placeholders
                    .iter()
                    .find(|p| p.family() == Some(family))
            })
    }

    /// Read the style-bearing children of a single owner. Invalid optional
    /// properties do not prevent inheritance of unrelated properties.
    ///
    /// # Errors
    /// Returns an error for malformed XML.
    pub fn read(xml: &[u8]) -> crate::Result<Self> {
        Self::scoped(xml, &NamespaceResolver::default())
    }

    #[cold]
    fn scoped(xml: &[u8], inherited: &NamespaceResolver) -> crate::Result<Self> {
        let node = root(xml)?;
        let scope = element_scope(xml, &node, inherited)?;
        let owner = Element { xml, node, scope };
        let mut styles = Self::default();
        match owner.node.local(xml) {
            b"tc" => styles
                .local
                .list(owner.a(b"txBody").and_then(|b| b.a(b"lstStyle"))),
            b"presentation" => styles.local.list(owner.p(b"defaultTextStyle")),
            b"sldMaster" | b"sldLayout" => {
                if let Some(tx) = owner.p(b"txStyles") {
                    for (style, name) in styles.master.iter_mut().zip([
                        b"titleStyle".as_slice(),
                        b"bodyStyle",
                        b"otherStyle",
                    ]) {
                        style.list(tx.p(name));
                    }
                }
                if let Some(tree) = owner.p(b"cSld").and_then(|s| s.p(b"spTree")) {
                    for shape in tree
                        .kids(Presentation)
                        .filter(|e| e.node.local(xml) == b"sp")
                    {
                        let mut style = TextStyle::default();
                        style.identity(&shape);
                        if style.kind.is_some() {
                            style.shape(&shape);
                            styles.placeholders.push(style);
                        }
                    }
                }
                styles.colors = owner.colors();
            },
            b"sld" => styles.colors = owner.colors(),
            b"sp" => {
                styles.local.identity(&owner);
                styles.local.shape(&owner);
            },
            _ => {},
        }
        // Mouse-over links have no local run projection. Keep their positions
        // only when present, using the same ordinals as the text body reader.
        if memchr::memmem::find(xml, b"hlinkMouseOver").is_some()
            && let Some(body) = match owner.node.local(xml) {
                b"tc" => owner.a(b"txBody"),
                b"sp" => owner.p(b"txBody"),
                _ => None,
            }
        {
            for (p, para) in body
                .kids(Drawing)
                .filter(|e| e.node.local(xml) == b"p")
                .enumerate()
            {
                for (r, run) in para
                    .kids(Drawing)
                    .filter(|e| matches!(e.node.local(xml), b"r" | b"fld" | b"br"))
                    .enumerate()
                {
                    if run.a(b"rPr").and_then(|e| e.a(b"hlinkMouseOver")).is_some() {
                        styles.local.hover.push((p, r));
                    }
                }
            }
        }
        Ok(styles)
    }
}

impl TextStyle {
    fn identity(&mut self, shape: &Element<'_>) {
        if let Some(ph) = shape
            .p(b"nvSpPr")
            .and_then(|nv| nv.p(b"nvPr"))
            .and_then(|nv| nv.p(b"ph"))
        {
            self.kind = Some(ph.attr(b"type").unwrap_or_else(|| "obj".into()));
            self.index = ph.attr(b"idx").and_then(|n| n.parse().ok());
        }
    }

    fn shape(&mut self, shape: &Element<'_>) {
        self.list(shape.p(b"txBody").and_then(|b| b.a(b"lstStyle")));
        if let Some(reference) = shape.p(b"style").and_then(|s| s.a(b"fontRef")) {
            let fonts = match reference.attr(b"idx").as_deref() {
                Some("major") => {
                    r#"<d:latin typeface="+mj-lt"/><d:ea typeface="+mj-ea"/><d:cs typeface="+mj-cs"/>"#
                },
                Some("minor") => {
                    r#"<d:latin typeface="+mn-lt"/><d:ea typeface="+mn-ea"/><d:cs typeface="+mn-cs"/>"#
                },
                _ => "",
            };
            let color = &reference.xml[reference.node.content()];
            let mut body = b"<d:pPr><d:defRPr><d:solidFill>".to_vec();
            body.extend_from_slice(color);
            body.extend_from_slice(b"</d:solidFill>");
            body.extend_from_slice(fonts.as_bytes());
            body.extend_from_slice(b"</d:defRPr></d:pPr>");
            self.reference = reference.paragraph(&body).and_then(|p| p.default_run);
        }
    }

    fn list(&mut self, list: Option<Element<'_>>) {
        let Some(list) = list else { return };
        for e in list.kids(Drawing) {
            let level = match e.node.local(e.xml) {
                b"defPPr" => None,
                [b'l', b'v', b'l', n @ b'1'..=b'9', b'p', b'P', b'r'] => Some(n - b'1'),
                _ => continue,
            };
            // List levels and pPr have the same CT_TextParagraphProperties
            // type. Feed the original attributes and children to DrawingML.
            let start = e.node.span.start + 1 + e.node.name_len;
            let mut p = b"<d:pPr".to_vec();
            p.extend_from_slice(&e.xml[start..e.node.close_start]);
            if !e.node.empty {
                p.extend_from_slice(b"</d:pPr>");
            }
            if let Some(para) = e.paragraph(&p) {
                self.levels.push((level, para));
            }
        }
    }
}

/// A borrowed view of one scoped element in the existing splice reader.
struct Element<'a> {
    xml: &'a [u8],
    node: Node,
    scope: NamespaceResolver,
}

impl<'a> Element<'a> {
    fn kids(&self, ns: guard::Namespace) -> impl Iterator<Item = Self> {
        children(self.xml, &self.node)
            .unwrap_or_default()
            .into_iter()
            .filter_map(move |node| {
                guard::member(self.xml, &node, &self.scope, ns)
                    .ok()?
                    .then_some(())?;
                Some(Self {
                    xml: self.xml,
                    scope: element_scope(self.xml, &node, &self.scope).ok()?,
                    node,
                })
            })
    }
    fn a(&self, local: &[u8]) -> Option<Self> {
        self.child(Drawing, local)
    }
    fn p(&self, local: &[u8]) -> Option<Self> {
        self.child(Presentation, local)
    }
    #[inline(never)]
    fn child(&self, ns: guard::Namespace, local: &[u8]) -> Option<Self> {
        self.kids(ns).find(|e| e.node.local(self.xml) == local)
    }
    fn attr(&self, key: &[u8]) -> Option<String> {
        element_attribute(&self.xml[self.node.span.clone()], key).ok()?
    }
    fn colors(&self) -> Option<Map> {
        let map = self
            .p(b"clrMap")
            .or_else(|| self.p(b"clrMapOvr")?.a(b"overrideClrMapping"))?;
        let mut reader = Reader::from_reader(&self.xml[map.node.span]);
        let (Event::Start(start) | Event::Empty(start)) = reader.read_event().ok()? else {
            return None;
        };
        Map::from_element(&start, reader.decoder(), "text colour map").ok()
    }
    fn paragraph(&self, properties: &[u8]) -> Option<ParagraphProperties> {
        let xml = [
            br#"<body xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/main"><d:p>"#
                .as_slice(),
            properties,
            b"</d:p></body>",
        ]
        .concat();
        let mut paragraphs =
            reader::paragraphs_for_display(&xml, self.scope.clone(), Default::default()).ok()?;
        Some(paragraphs.pop()?.properties)
    }
}
