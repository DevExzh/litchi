//! Geometry of the layout referenced by the first master page.

use crate::body::xml::{self, Ns, Prefixes};
use std::borrow::Cow;

/// A property on the master page's `style:page-layout-properties` element.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum Property {
    /// Physical paper width.
    Width,
    /// Physical paper height.
    Height,
    /// Print orientation.
    Orientation,
    /// Top margin.
    Top,
    /// Bottom margin.
    Bottom,
    /// Left margin.
    Left,
    /// Right margin.
    Right,
    /// Page number format.
    NumberFormat,
    /// Page writing mode.
    WritingMode,
}

impl Property {
    pub(crate) fn attribute(self) -> (Ns, &'static str) {
        match self {
            Self::Width => (Ns::Fo, "page-width"),
            Self::Height => (Ns::Fo, "page-height"),
            Self::Orientation => (Ns::Style, "print-orientation"),
            Self::Top => (Ns::Fo, "margin-top"),
            Self::Bottom => (Ns::Fo, "margin-bottom"),
            Self::Left => (Ns::Fo, "margin-left"),
            Self::Right => (Ns::Fo, "margin-right"),
            Self::NumberFormat => (Ns::Style, "num-format"),
            Self::WritingMode => (Ns::Style, "writing-mode"),
        }
    }
}

/// Start tags in styles.xml. The registry reader already visits these.
/// Keep offsets only, including when a layout contains a large image.
#[derive(Default)]
pub(crate) struct Index {
    root: usize,
    automatic: Option<usize>,
    masters: Option<usize>,
    in_automatic: bool,
    in_layout: bool,
    first: Option<usize>,
    layouts: Vec<(usize, Option<usize>)>,
    invalid: bool,
}

impl Index {
    pub(crate) fn record(&mut self, depth: usize, local: &[u8], offset: usize) {
        if depth == 1 {
            self.in_automatic = local == b"automatic-styles";
        }
        if depth == 2 {
            self.in_layout = self.in_automatic && local == b"page-layout";
        }
        match (depth, local) {
            (0, _) => self.root = offset,
            (1, b"automatic-styles") => self.invalid |= self.automatic.replace(offset).is_some(),
            (1, b"master-styles") => self.invalid |= self.masters.replace(offset).is_some(),
            (2, b"master-page") => {
                self.first.get_or_insert(offset);
            },
            (2, b"page-layout") if self.in_layout => self.layouts.push((offset, None)),
            (3, b"page-layout-properties") if self.in_layout => {
                if let Some((_, props)) = self.layouts.last_mut() {
                    self.invalid |= props.replace(offset).is_some();
                }
            },
            _ => {},
        }
    }

    pub(crate) fn resolve<'a>(&self, xml: &'a str) -> Option<Geometry<'a>> {
        let root = &xml[self.root..xml::tag_end(xml.as_bytes(), self.root)?];
        let p = Prefixes::of_root(root);
        // With two prefixes for the same attribute namespace, spelling a
        // new attribute with the last prefix could duplicate an earlier one.
        for (name, value) in xml::attributes(root) {
            if let Some(prefix) = name.strip_prefix("xmlns:") {
                let uri = xml::unescape(value);
                if [Ns::Fo, Ns::Style]
                    .iter()
                    .any(|&ns| ns.uri() == uri && prefix != p.prefix(ns))
                {
                    return None;
                }
            }
        }
        let tag = |at, ns, local| {
            let tag = &xml[at..xml::tag_end(xml.as_bytes(), at)?];
            (p.is_bound(ns)
                && p.is(xml::tag_name(tag).as_bytes(), ns, local)
                && !tag.contains("xmlns:"))
            .then_some(tag)
        };
        if self.invalid {
            return None;
        }
        let automatic = tag(self.automatic?, Ns::Office, "automatic-styles")?;
        let masters = tag(self.masters?, Ns::Office, "master-styles")?;
        let mut layout = None;
        let mut properties = None;
        if let Some(at) = self.first {
            let master = tag(at, Ns::Style, "master-page")?;
            let name = attribute(master, &p, Ns::Style, "page-layout-name")?;
            for &(at, props) in &self.layouts {
                let candidate = tag(at, Ns::Style, "page-layout")?;
                if attribute(candidate, &p, Ns::Style, "name").as_deref() == Some(&name) {
                    if layout.replace(candidate).is_some() {
                        return None;
                    }
                    if let Some(offset) = props {
                        properties = Some(tag(offset, Ns::Style, "page-layout-properties")?);
                    }
                }
            }
            layout?;
        } else if !self.layouts.is_empty() {
            return None;
        }
        Some(Geometry {
            prefixes: p,
            automatic,
            masters,
            layout,
            properties,
        })
    }
}

fn attribute<'a>(tag: &'a str, p: &Prefixes, ns: Ns, local: &str) -> Option<Cow<'a, str>> {
    xml::attributes(tag).find_map(|(key, value)| {
        p.is(key.as_bytes(), ns, local)
            .then(|| xml::unescape(value))
    })
}

/// Page settings of the first master page in declaration order. All master
/// pages referencing that layout and paragraphs using those masters share
/// its geometry. Text sections have their own independent section styles.
#[derive(Debug)]
pub struct Geometry<'a> {
    pub(crate) prefixes: Prefixes,
    pub(crate) automatic: &'a str,
    pub(crate) masters: &'a str,
    pub(crate) layout: Option<&'a str>,
    pub(crate) properties: Option<&'a str>,
}

impl<'a> Geometry<'a> {
    /// Whether the layout declares the namespaces required for this property.
    #[must_use]
    pub fn supports(&self, key: Property) -> bool {
        self.prefixes.is_bound(Ns::Style) && self.prefixes.is_bound(key.attribute().0)
    }

    /// The decoded ODF value, including a shorthand margin if present.
    #[must_use]
    pub fn get(&self, key: Property) -> Option<Cow<'a, str>> {
        let (ns, local) = key.attribute();
        if !self.supports(key) {
            return None;
        }
        let tag = self.properties?;
        if local.starts_with("margin-")
            && let Some(value) = attribute(tag, &self.prefixes, Ns::Fo, "margin")
        {
            return Some(value);
        }
        attribute(tag, &self.prefixes, ns, local)
    }
}
