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
    /// Number of text columns.
    Columns,
    /// Space between equal-width columns.
    Gap,
    /// Whether the columns have a visible separator.
    Separator,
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
            Self::Columns => (Ns::Fo, "column-count"),
            Self::Gap => (Ns::Fo, "column-gap"),
            Self::Separator => (Ns::Style, "style"),
        }
    }
}

#[derive(Default)]
struct Layout {
    start: usize,
    properties: Option<usize>,
    columns: Option<usize>,
    separator: Option<usize>,
    explicit: bool,
}

/// Start tags in styles.xml. The registry reader already visits these.
/// Keep offsets only, including when a layout contains a large image.
#[derive(Default)]
pub(crate) struct Index {
    root: usize,
    automatic: Option<usize>,
    masters: Option<usize>,
    container: usize,
    in_masters: bool,
    first: Option<usize>,
    layouts: Vec<Layout>,
    invalid: bool,
}

impl Index {
    /// Only follow direct children along the automatic-styles / page-layout /
    /// page-layout-properties / columns path. Most style descendants can be skipped.
    #[inline]
    pub(crate) fn record(
        &mut self,
        depth: usize,
        tag: &quick_xml::events::BytesStart<'_>,
        xml: &str,
    ) {
        if depth > self.container + 1 && !(depth == 2 && self.in_masters) {
            return;
        }
        let offset = tag.as_ptr() as usize - xml.as_ptr() as usize - 1;
        let name = tag.local_name();
        let local = name.as_ref();
        if depth == 0 {
            self.root = offset;
        } else if depth == 1 {
            self.in_masters = local == b"master-styles";
            self.container = usize::from(local == b"automatic-styles");
            if self.in_masters {
                self.invalid |= self.masters.replace(offset).is_some();
            }
            if self.container == 1 {
                self.invalid |= self.automatic.replace(offset).is_some();
            }
        } else if self.in_masters {
            if local == b"master-page" {
                self.first.get_or_insert(offset);
            }
        } else {
            self.container = depth - 1;
            if depth == 2 {
                if local == b"page-layout" {
                    self.layouts.push(Layout {
                        start: offset,
                        ..Layout::default()
                    });
                    self.container = 2;
                }
                return;
            }
            let Some(layout) = self.layouts.last_mut() else {
                return;
            };
            let slot = match (depth, local) {
                (3, b"page-layout-properties") => &mut layout.properties,
                (4, b"columns") => &mut layout.columns,
                (5, b"column-sep") => &mut layout.separator,
                (5, b"column") => {
                    layout.explicit = true;
                    return;
                },
                _ => return,
            };
            self.container = depth;
            self.invalid |= slot.replace(offset).is_some();
        }
    }

    pub(crate) fn resolve<'a>(&self, xml: &'a str) -> Option<Geometry<'a>> {
        if self.invalid || self.automatic.is_none() || self.masters.is_none() {
            return None;
        }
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
        let automatic = tag(self.automatic?, Ns::Office, "automatic-styles")?;
        let masters = tag(self.masters?, Ns::Office, "master-styles")?;
        let mut layout = None;
        let mut properties = None;
        let mut columns = None;
        let mut separator = None;
        let mut explicit = false;
        if let Some(at) = self.first {
            let master = tag(at, Ns::Style, "master-page")?;
            let name = attribute(master, &p, Ns::Style, "page-layout-name")?;
            for row in &self.layouts {
                let candidate = tag(row.start, Ns::Style, "page-layout")?;
                if attribute(candidate, &p, Ns::Style, "name").as_deref() == Some(&name) {
                    if layout.replace(candidate).is_some() {
                        return None;
                    }
                    explicit = row.explicit;
                    if let Some(at) = row.columns {
                        columns = Some(tag(at, Ns::Style, "columns")?);
                    }
                    if let Some(at) = row.separator {
                        separator = Some(tag(at, Ns::Style, "column-sep")?);
                    }
                    if let Some(offset) = row.properties {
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
            columns,
            separator,
            explicit,
            additional: self.layouts.len() > 1,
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
    pub(crate) columns: Option<&'a str>,
    pub(crate) separator: Option<&'a str>,
    explicit: bool,
    additional: bool,
}

impl<'a> Geometry<'a> {
    /// Whether a dump of the first layout would omit another layout.
    #[must_use]
    pub fn has_other_layouts(&self) -> bool {
        self.additional
    }

    /// Whether the layout can carry this assignment without losing other values.
    #[must_use]
    pub fn supports(&self, key: Property) -> bool {
        if matches!(
            key,
            Property::Top | Property::Bottom | Property::Left | Property::Right
        ) && let Some(tag) = self.properties
            && let Some(margin) = attribute(tag, &self.prefixes, Ns::Fo, "margin")
            && litchi_odf_common::value::parse_length(&margin).is_err()
        {
            return false;
        }
        self.prefixes.is_bound(Ns::Style) && self.prefixes.is_bound(key.attribute().0)
    }

    /// A count or gap change cannot replace explicitly sized columns.
    #[must_use]
    pub fn has_explicit_columns(&self) -> bool {
        self.explicit
    }

    /// The decoded ODF value, including a shorthand margin if present.
    /// Separator visibility is represented as `true` or `false`.
    #[must_use]
    pub fn get(&self, key: Property) -> Option<Cow<'a, str>> {
        let (ns, local) = key.attribute();
        if !self.prefixes.is_bound(ns) {
            return None;
        }
        if matches!(key, Property::Columns | Property::Gap) {
            return attribute(self.columns?, &self.prefixes, ns, local);
        }
        if key == Property::Separator {
            self.columns?;
            let visible = self.separator.is_some_and(|sep| {
                attribute(sep, &self.prefixes, ns, local).as_deref() != Some("none")
            });
            return Some(Cow::Borrowed(if visible { "true" } else { "false" }));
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
