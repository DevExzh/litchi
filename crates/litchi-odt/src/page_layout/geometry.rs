//! Geometry of the layout referenced by the first master page.

use crate::body::xml::{self, Ns, Prefixes};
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
    /// Page offset of an active header.
    Header,
    /// Page offset of an active footer.
    Footer,
}

impl Property {
    pub(crate) fn attribute(self) -> (Ns, &'static str) {
        match self {
            Self::Width => (Ns::Fo, "page-width"),
            Self::Height => (Ns::Fo, "page-height"),
            Self::Orientation => (Ns::Style, "print-orientation"),
            Self::Top | Self::Header => (Ns::Fo, "margin-top"),
            Self::Bottom | Self::Footer => (Ns::Fo, "margin-bottom"),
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
    regions: [[u32; 2]; 2],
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
    region: Option<usize>,
    in_masters: bool,
    first: Option<usize>,
    in_first: bool,
    regions: [usize; 2],
    layouts: Vec<Layout>,
    invalid: bool,
}

impl Index {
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
        if depth == 3 && self.in_first {
            let i = match tag.local_name().as_ref() {
                b"header" => 0,
                b"footer" => 1,
                _ => return,
            };
            self.regions[i] = tag.as_ptr() as usize - xml.as_ptr() as usize - 1;
            return;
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
            self.in_first = false;
            self.in_masters = local == b"master-styles";
            self.container = usize::from(local == b"automatic-styles");
            if self.in_masters {
                self.invalid |= self.masters.replace(offset).is_some();
            }
            if self.container == 1 {
                self.invalid |= self.automatic.replace(offset).is_some();
            }
        } else if self.in_masters {
            self.in_first = self.first.is_none() && local == b"master-page";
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
            if depth == 3 {
                self.region = match local {
                    b"header-style" => Some(0),
                    b"footer-style" => Some(1),
                    _ => None,
                };
            }
            if let Some(i) = self.region {
                if depth == 3 || (depth == 4 && local == b"header-footer-properties") {
                    let slot = &mut layout.regions[i][depth - 3];
                    *slot = if *slot == 0 { offset } else { u32::MAX };
                    self.container = depth;
                }
                return;
            }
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
            self.invalid |= std::mem::replace(slot, offset) != 0;
        }
    }

    pub(crate) fn resolve<'a>(&self, xml: &'a str) -> Option<Geometry<'a>> {
        if self.invalid || self.automatic.is_none() || self.masters.is_none() {
            return None;
        }
        let root = xml.get(self.root.clone())?;
        let p = Prefixes::page(root)?;
        let gutter_supported = p.is_bound(Ns::Loext) || !root.contains("xmlns:loext");
        let tag = |at, ns, local| {
            let tag = &xml[at..xml::tag_end(xml.as_bytes(), at)?];
            (p.is_bound(ns)
                && p.is(xml::tag_name(tag).as_bytes(), ns, local)
                && (!tag.contains("xmlns:")
                    || local == "page-layout-properties"
                        && xml::attributes(tag).all(|(k, v)| {
                            !k.starts_with("xmlns:") || (k == "xmlns:loext" && v == Ns::Loext.uri())
                        })))
            .then_some(tag)
        };
        let automatic = tag(self.automatic?, Ns::Office, "automatic-styles")?;
        let masters = tag(self.masters?, Ns::Office, "master-styles")?;
        let mut layout = None;
        let mut properties = None;
        let mut columns = None;
        let mut separator = None;
        let mut explicit = false;
        let mut region_styles = [[None; 2]; 2];
        if let Some(at) = self.first {
            let master = tag(at, Ns::Style, "master-page")?;
            let name = attribute(master, &p, Ns::Style, "page-layout-name")?;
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
                let candidate = tag(start, Ns::Style, "page-layout")?;
                if attribute(candidate, &p, Ns::Style, "name").as_deref() == Some(&name) {
                    if layout.replace(candidate).is_some() {
                        return None;
                    }
                    explicit = row.explicit;
                    for (pair, offsets) in region_styles.iter_mut().zip(row.regions) {
                        for (value, offset) in pair.iter_mut().zip(offsets) {
                            if offset == u32::MAX {
                                *value = Some("");
                            } else if offset != 0 {
                                let at = offset as usize;
                                *value = xml::tag_end(xml.as_bytes(), at).map(|end| &xml[at..end]);
                            }
                        }
                    }
                    if row.columns != 0 {
                        columns = Some(tag(row.columns as usize, Ns::Style, "columns")?);
                    }
                    if row.separator != 0 {
                        separator = Some(tag(row.separator as usize, Ns::Style, "column-sep")?);
                    }
                    if row.properties != 0 {
                        properties = Some(tag(
                            row.properties as usize,
                            Ns::Style,
                            "page-layout-properties",
                        )?);
                    }
                }
            }
            layout?;
        } else if !self.layouts.is_empty() {
            return None;
        }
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
                if p.is(name.as_bytes(), Ns::Fo, "margin") {
                    margin = Some(value);
                    continue;
                }
                if let Some(key) = keys.iter().find(|key| {
                    let (ns, local) = key.attribute();
                    p.is(name.as_bytes(), ns, local)
                }) {
                    values[*key as usize] = Some(value);
                }
            }
            if margin.is_some() {
                values[P::Top as usize..=P::Right as usize].fill(margin);
            }
        }
        let regions = std::array::from_fn(|i| {
            self.regions[i] != 0
                && tag(self.regions[i], Ns::Style, ["header", "footer"][i]).is_some_and(|t| {
                    !matches!(
                        attribute(t, &p, Ns::Style, "display").as_deref(),
                        Some("false" | "0")
                    )
                })
        });
        Some(Geometry {
            region_styles,
            gutter_supported,
            regions,
            values,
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
    values: [Option<&'a str>; 9],
    pub(crate) prefixes: Prefixes,
    pub(crate) automatic: &'a str,
    pub(crate) masters: &'a str,
    pub(crate) layout: Option<&'a str>,
    pub(crate) properties: Option<&'a str>,
    pub(crate) columns: Option<&'a str>,
    pub(crate) separator: Option<&'a str>,
    explicit: bool,
    additional: bool,
    regions: [bool; 2],
    pub(crate) region_styles: [[Option<&'a str>; 2]; 2],
    gutter_supported: bool,
}

impl<'a> Geometry<'a> {
    /// Whether a dump of the first layout would omit another layout.
    #[must_use]
    pub fn has_other_layouts(&self) -> bool {
        self.additional
    }

    pub(crate) fn twips(raw: &str) -> litchi_core::Result<f64> {
        use litchi_odf_common::value::{LengthUnit, parse_length};
        let length = parse_length(raw)?;
        let n = if length.unit() == LengthUnit::Pixel {
            length.value() * 15.
        } else {
            length.to_inches()?.value() * 1440.
        };
        if n.abs() > i32::MAX as f64 {
            return Err(litchi_core::Error::InvalidFormat(
                "ODT region distance is out of range".into(),
            ));
        }
        Ok(n.round())
    }

    fn region_available(&self, i: usize) -> bool {
        let [style, properties] = self.region_styles[i];
        let bound = |tag: &str, local: &str| {
            self.prefixes
                .is(xml::tag_name(tag).as_bytes(), Ns::Style, local)
                && !tag.contains("xmlns:")
        };
        self.regions[i]
            && self
                .get([Property::Top, Property::Bottom][i])
                .is_none_or(|v| Self::twips(&v).is_ok())
            && style.is_none_or(|tag| bound(tag, ["header-style", "footer-style"][i]))
            && properties.is_none_or(|tag| {
                // Word can save a signed minimum height when the body margin
                // lies inside the header or footer distance.
                bound(tag, "header-footer-properties")
                    && attribute(tag, &self.prefixes, Ns::Fo, "min-height")
                        .is_none_or(|s| Self::twips(&s).is_ok())
            })
    }

    /// Whether the layout can carry this assignment without losing other values.
    #[must_use]
    pub fn supports(&self, key: Property) -> bool {
        if matches!(
            key,
            Property::Top
                | Property::Bottom
                | Property::Left
                | Property::Right
                | Property::Header
                | Property::Footer
        ) && let Some(tag) = self.properties
            && let Some(margin) = attribute(tag, &self.prefixes, Ns::Fo, "margin")
            && litchi_odf_common::value::parse_length(&margin).is_err()
        {
            return false;
        }
        if matches!(key, Property::Header | Property::Footer)
            && !self.region_available(usize::from(key == Property::Footer))
        {
            return false;
        }
        if key == Property::Mirrored
            && !matches!(self.get(key).as_deref(), None | Some("all" | "mirrored"))
        {
            return false;
        }
        self.prefixes.is_bound(Ns::Style)
            && (if key == Property::Gutter {
                self.gutter_supported
            } else {
                self.prefixes.is_bound(key.attribute().0)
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
        if matches!(key, Property::Header | Property::Footer) {
            let i = usize::from(key == Property::Footer);
            if !self.region_available(i) {
                return None;
            }
            // Without a height Word treats this as a body margin instead.
            attribute(
                self.region_styles[i][1]?,
                &self.prefixes,
                Ns::Fo,
                "min-height",
            )?;
            return self.get([Property::Top, Property::Bottom][i]);
        }
        if key == Property::Gutter && self.gutter_supported {
            return attribute(self.properties?, &self.prefixes, ns, local);
        }
        if key == Property::Mirrored {
            return attribute(self.layout?, &self.prefixes, ns, local);
        }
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
        self.values.get(key as usize)?.map(xml::unescape)
    }
}
