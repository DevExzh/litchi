//! Geometry of the layout referenced by the first master page.

use crate::body::xml::{self, Ns, Prefixes, attribute};
use std::borrow::Cow;
use std::ops::Range;

/// A property of the master page’s layout or its column settings.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum Property {
    /// Physical paper width.
    Width,
    /// Physical paper height.
    Height,
    /// Print orientation.
    Orientation,
    /// Distance from the page top to the header, or to the text when there is no header.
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
    /// Mirror the inner and outer margins of facing pages.
    Mirrored,
    /// Binding offset within the page margin.
    Gutter,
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
            Self::Mirrored => (Ns::Style, "page-usage"),
            Self::Gutter => (Ns::Loext, "margin-gutter"),
        }
    }
}

#[derive(Default)]
struct Layout {
    // All these elements are below the document root. Zero denotes absence.
    start: u32,
    properties: u32,
    columns: u32,
    separator: u32,
    region_geometry: bool,
    explicit: bool,
}

/// Start tags in styles.xml. The registry reader already visits these.
/// Keep offsets only, including when a layout contains a large image.
#[derive(Default)]
pub(crate) struct Index {
    root: Range<usize>,
    pub(crate) defaults: crate::metadata::defaults::Index,
    automatic: Option<usize>,
    masters: Option<usize>,
    container: usize,
    in_masters: bool,
    first: Option<usize>,
    layouts: Vec<Layout>,
    invalid: bool,
}

impl Index {
    pub(crate) fn has_layout(&self) -> bool {
        !self.layouts.is_empty()
    }

    pub(crate) fn defaults<'a>(
        &self,
        xml: Option<&'a str>,
    ) -> Option<crate::metadata::Defaults<'a>> {
        let xml = xml.unwrap_or_default();
        self.defaults.resolve(xml, xml.get(self.root.clone())?)
    }

    /// Only follow direct children along the automatic-styles / page-layout /
    /// page-layout-properties / columns path. Most style descendants can be skipped.
    #[inline]
    pub(crate) fn record(
        &mut self,
        depth: usize,
        tag: &quick_xml::events::BytesStart<'_>,
        xml: &str,
    ) {
        if self.defaults.needs_tag(depth) {
            self.defaults.record(
                depth,
                tag.local_name().as_ref(),
                tag.as_ptr() as usize - xml.as_ptr() as usize - 1,
                xml,
            );
        }
        if depth > self.container + 1 && !(depth == 2 && self.in_masters) {
            return;
        }
        let offset = tag.as_ptr() as usize - xml.as_ptr() as usize - 1;
        let name = tag.local_name();
        let local = name.as_ref();
        if depth == 0 {
            self.root = offset..offset + 1 + tag.len();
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
            let Ok(offset) = u32::try_from(offset) else {
                self.invalid = true;
                return;
            };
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
                (3, b"header-style" | b"footer-style") => {
                    self.container = depth;
                    return;
                },
                (4, b"header-footer-properties") => {
                    let raw = &xml[offset as usize..offset as usize + 1 + tag.len()];
                    layout.region_geometry |=
                        xml::attributes(raw).any(|(key, _)| xml::declaration(key).is_none());
                    return;
                },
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
            self.invalid |= std::mem::replace(slot, offset) != 0;
        }
    }

    pub(crate) fn resolve<'a>(&self, xml: &'a str) -> Option<Geometry<'a>> {
        if self.invalid || self.automatic.is_none() || self.masters.is_none() {
            return None;
        }
        let root = xml.get(self.root.clone())?;
        let mut p = Prefixes::page(root)?;
        let tag = |at| xml.get(at..xml::tag_end(xml.as_bytes(), at)?);
        let automatic = tag(self.automatic?)?;
        let masters = tag(self.masters?)?;
        // Record how the layout was resolved while its tags are in hand.
        // Only simple root bindings can be replayed as basic page geometry.
        let scoped_tag = |tag: &str| tag.contains("xmlns:") || !xml::tag_name(tag).contains(':');
        let mut scoped = p.page_aliases()
            || [automatic, masters].iter().any(|tag| {
                scoped_tag(tag)
                    || xml::tag_name(tag).split_once(':').map(|v| v.0) != Some(p.prefix(Ns::Office))
            });
        let mut master_style = None;
        let name = {
            let scope = p.scoped(masters)?;
            if !scope.element(masters, Ns::Office, "master-styles") {
                return None;
            }
            if let Some(at) = self.first {
                let master = tag(at)?;
                scoped |= scoped_tag(master);
                let names = scope.scoped(master)?;
                if !names.element(master, Ns::Style, "master-page") {
                    return None;
                }
                Some(attribute(master, &names, Ns::Style, "page-layout-name")?)
            } else {
                // A new master cannot inherit a binding from automatic-styles.
                if scope.is_bound(Ns::Style) {
                    master_style = Some(scope.prefix(Ns::Style).into());
                }
                None
            }
        };
        p.style_bindings(automatic)?;
        if !p.element(automatic, Ns::Office, "automatic-styles") {
            return None;
        }
        let mut layout = None;
        let mut properties = None;
        let mut columns = None;
        let mut separator = None;
        let mut explicit = false;
        let mut region_geometry = false;
        if let Some(name) = name {
            // Most layouts are unrelated. A literal name or an entity
            // reference must occur before the first property child.
            let mut search = None;
            for row in &self.layouts {
                let start = row.start as usize;
                if self.layouts.len() > 1 && row.properties != 0 {
                    let opening = &xml.as_bytes()[start..row.properties as usize];
                    if !opening.contains(&b'&')
                        && search
                            .get_or_insert_with(|| memchr::memmem::Finder::new(name.as_bytes()))
                            .find(opening)
                            .is_none()
                    {
                        continue;
                    }
                }
                let candidate = tag(start)?;
                let names = p.scoped(candidate)?;
                let is_layout = names.element(candidate, Ns::Style, "page-layout");
                scoped |= !is_layout || scoped_tag(candidate);
                if is_layout
                    && attribute(candidate, &names, Ns::Style, "name").as_deref() == Some(&name)
                {
                    if layout.replace(candidate).is_some() {
                        return None;
                    }
                    explicit = row.explicit;
                    region_geometry = row.region_geometry;
                    if row.properties != 0 {
                        properties = Some(tag(row.properties as usize)?);
                    }
                    if row.columns != 0 {
                        columns = Some(tag(row.columns as usize)?);
                    }
                    if row.separator != 0 {
                        separator = Some(tag(row.separator as usize)?);
                    }
                }
            }
            p.style_bindings(layout?)?;
        } else if !self.layouts.is_empty() {
            return None;
        }
        // A local alias on columns must not affect edits on their parent.
        let mut scopes = [None, None, None];
        let mut names = &p;
        for ((current, local), slot) in [
            (properties, "page-layout-properties"),
            (columns, "columns"),
            (separator, "column-sep"),
        ]
        .into_iter()
        .zip(&mut scopes)
        {
            let Some(current) = current else { break };
            scoped |= scoped_tag(current);
            if current.contains("xmlns") {
                let mut inner = Box::new(names.clone());
                inner.style_bindings(current)?;
                names = slot.insert(inner);
            }
            if !names.element(current, Ns::Style, local) {
                return None;
            }
        }
        let names = scopes[0].as_deref().unwrap_or(&p);
        let gutter_supported = !names.shadowed(Ns::Loext);
        let mut values = [None; 9];
        if let Some(tag) = properties {
            use Property as P;
            let keys = [
                P::Width,
                P::Height,
                P::Orientation,
                P::Top,
                P::Bottom,
                P::Left,
                P::Right,
                P::NumberFormat,
                P::WritingMode,
            ];
            let mut margin = None;
            for (name, value) in xml::attributes(tag) {
                if names.is(name.as_bytes(), Ns::Fo, "margin") {
                    margin = Some(value);
                    continue;
                }
                if let Some(key) = keys.iter().find(|key| {
                    let (ns, local) = key.attribute();
                    names.is(name.as_bytes(), ns, local)
                }) {
                    values[*key as usize] = Some(value);
                }
            }
            if margin.is_some() {
                values[P::Top as usize..=P::Right as usize].fill(margin);
            }
        }
        Some(Geometry {
            scoped,
            scopes,
            region_geometry,
            gutter_supported,
            values,
            prefixes: p,
            automatic,
            masters,
            master_style,
            layout,
            properties,
            columns,
            separator,
            explicit,
            additional: self.layouts.len() > 1,
        })
    }
}

/// Page settings of the first master page in declaration order. All master
/// pages referencing that layout and paragraphs using those masters share
/// its geometry. Text sections have their own independent section styles.
#[derive(Debug)]
pub struct Geometry<'a> {
    values: [Option<&'a str>; 9],
    pub(crate) prefixes: Prefixes,
    scoped: bool,
    scopes: [Option<Box<Prefixes>>; 3],
    pub(crate) automatic: &'a str,
    pub(crate) masters: &'a str,
    pub(crate) master_style: Option<Box<str>>,
    pub(crate) layout: Option<&'a str>,
    pub(crate) properties: Option<&'a str>,
    pub(crate) columns: Option<&'a str>,
    pub(crate) separator: Option<&'a str>,
    explicit: bool,
    additional: bool,
    region_geometry: bool,
    gutter_supported: bool,
}

impl<'a> Geometry<'a> {
    #[inline(never)]
    pub(crate) fn prefixes_for(&self, key: Property) -> &Prefixes {
        let depth = match key {
            Property::Mirrored => 0,
            Property::Columns | Property::Gap => 2,
            Property::Separator => 3,
            _ => 1,
        };
        self.scopes[..depth]
            .iter()
            .rev()
            .find_map(Option::as_deref)
            .unwrap_or(&self.prefixes)
    }

    /// Whether reading the layout involved local declarations, default
    /// namespaces or aliases beyond a single explicit prefix at the root.
    #[must_use]
    pub fn uses_scoped_names(&self) -> bool {
        self.scoped
    }

    /// Whether a dump of the first layout would omit another layout.
    #[must_use]
    pub fn has_other_layouts(&self) -> bool {
        self.additional
    }

    /// Whether replaying only the page margins omits header or footer geometry.
    #[must_use]
    pub fn has_region_geometry(&self) -> bool {
        self.region_geometry
    }

    /// Whether the layout can carry this assignment without losing other values.
    #[must_use]
    pub fn supports(&self, key: Property) -> bool {
        let names = self.prefixes_for(key);
        if matches!(
            key,
            Property::Top | Property::Bottom | Property::Left | Property::Right
        ) && let Some(tag) = self.properties
            && let Some(margin) = attribute(tag, names, Ns::Fo, "margin")
            && litchi_odf_common::value::parse_length(&margin).is_err()
        {
            return false;
        }
        if key == Property::Mirrored
            && !matches!(self.get(key).as_deref(), None | Some("all" | "mirrored"))
        {
            return false;
        }
        // A new layout supplies its own missing style and FO bindings.
        if self.layout.is_none() {
            return key != Property::Gutter || self.gutter_supported;
        }
        names.is_bound(Ns::Style)
            && (if key == Property::Gutter {
                self.gutter_supported
            } else {
                names.is_bound(key.attribute().0)
            })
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
        let names = self.prefixes_for(key);
        if key == Property::Gutter && self.gutter_supported {
            return attribute(self.properties?, names, ns, local);
        }
        if key == Property::Mirrored {
            return attribute(self.layout?, names, ns, local);
        }
        if !names.is_bound(ns) {
            return None;
        }
        if matches!(key, Property::Columns | Property::Gap) {
            return attribute(self.columns?, names, ns, local);
        }
        if key == Property::Separator {
            self.columns?;
            let visible = self
                .separator
                .is_some_and(|sep| attribute(sep, names, ns, local).as_deref() != Some("none"));
            return Some(Cow::Borrowed(if visible { "true" } else { "false" }));
        }
        self.values.get(key as usize)?.map(xml::unescape)
    }
}
