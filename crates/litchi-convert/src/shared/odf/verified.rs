//! Source constructs verified by paired LibreOffice renders.
//!
//! Consumption proves that a reader used a field. This independent, closed
//! vocabulary also checks the owning part, parent, values and combinations.
//! Extend it only with positive source/target controls in the native oracle.
//! A rejected container covers its subtree. Other siblings still need a rule.

use super::consumption::{Document, category};
use crate::{Category, FileFormat, Location, Reason, Result, report::Recorder};
use litchi_odf_common::namespace::*;
use roxmltree::{Attribute, Node};
use std::collections::BTreeSet;

#[cfg(feature = "odp")]
mod frames;
#[cfg(feature = "odp")]
pub(crate) use frames::matches_notes_slot;

pub(crate) struct Rendering {
    #[cfg(feature = "odp")]
    frames: frames::Frames,
    source: FileFormat,
    target: FileFormat,
    uncertain: BTreeSet<Category>,
    pages: usize,
    layouts: usize,
    masters: usize,
    backgrounds: BTreeSet<String>,
    names: BTreeSet<String>,
    master: Option<String>,
    layout: Option<String>,
    columns: u32,
    rows: u32,
    cells: u32,
}

impl Rendering {
    pub(crate) fn new(source: FileFormat, target: FileFormat) -> Self {
        Self {
            #[cfg(feature = "odp")]
            frames: frames::Frames::default(),
            source,
            target,
            uncertain: BTreeSet::new(),
            pages: 0,
            layouts: 0,
            masters: 0,
            backgrounds: BTreeSet::new(),
            names: BTreeSet::new(),
            master: None,
            layout: None,
            columns: 0,
            rows: 0,
            cells: 0,
        }
    }

    /// Check content and page definitions together before falling back
    /// to the empty-grid rules. Settings and metadata are checked separately.
    #[cfg(feature = "ods")]
    pub(crate) fn fixed_sheets(
        &mut self,
        doc: &Document<'_>,
        common: Option<&Document<'_>>,
        resolved: &super::read::Styles<'_>,
    ) -> bool {
        if matches!(
            self.target,
            FileFormat::Xlsx | FileFormat::Xls | FileFormat::Xlsb
        ) && let Some(pages) =
            common.and_then(|c| calc::verified(doc, c, resolved, self.target, &mut self.uncertain))
        {
            self.pages = pages;
            self.rows = 1;
            return true;
        }
        false
    }

    /// Accumulate the materialized features before checking layout. A
    /// visible row can be rejected as a unit without a second pass over
    /// the cells, including ones inside a large repeated run.
    #[cfg(feature = "ods")]
    pub(crate) fn grid(&mut self, populated: bool, formulas: bool, merges: bool) {
        for (present, category) in [
            (populated, Category::Cells),
            (formulas, Category::Formulas),
            (merges, Category::Merges),
        ] {
            if present {
                self.uncertain.insert(category);
            }
        }
    }

    pub(crate) fn part(&mut self, part: &'static str, doc: &Document<'_>) {
        if self.source != self.target {
            self.odf(part, doc, doc.root().raw);
        }
    }

    fn odf(&mut self, part: &'static str, doc: &Document<'_>, n: Node<'_, '_>) {
        if doc.unused(n) {
            return;
        }
        #[cfg(feature = "odp")]
        if self.source == FileFormat::Odp
            && self.target == FileFormat::Pptx
            && part == "content.xml"
        {
            let parent =
                |key: (&str, &str)| n.parent_element().is_some_and(|p| p.has_tag_name(key));
            if n.has_tag_name((STYLENS, "style"))
                && parent((OFFICENS, "automatic-styles"))
                && n.attribute((STYLENS, "family")) != Some("drawing-page")
            {
                if self.frames.style(n).is_none() {
                    self.uncertain.insert(Category::Styles);
                }
                return;
            }
            if n.has_tag_name((DRAWNS, "page")) {
                self.frames.begin_page();
            }
            if n.has_tag_name((PRESENTATIONNS, "notes")) && parent((DRAWNS, "page")) {
                if self.frames.notes(n).is_none() {
                    self.uncertain.insert(Category::SpeakerNotes);
                }
                return;
            }
            if (n.has_tag_name((DRAWNS, "frame")) || n.has_tag_name((DRAWNS, "custom-shape")))
                && parent((DRAWNS, "page"))
                && self.frames.object(n).is_some()
            {
                return;
            }
        }
        if let Err(feature) = self.element(part, n) {
            self.uncertain.insert(feature);
            return;
        }
        for a in n.attributes() {
            if !unit_repeat(n, a) && !Self::attribute(n, a) {
                let feature = match (a.namespace(), a.name()) {
                    (Some(TABLENS), "protected" | "structure-protected") => Category::Protection,
                    (Some(TABLENS), "formula") => Category::Formulas,
                    (Some(TABLENS), "style-name" | "default-cell-style-name") => {
                        Category::CellStyles
                    },
                    (Some(TABLENS), "number-columns-spanned" | "number-rows-spanned") => {
                        Category::Merges
                    },
                    (
                        Some(TABLENS),
                        "visibility" | "number-columns-repeated" | "number-rows-repeated",
                    ) => Category::Dimensions,
                    (Some(OFFICENS), "value-type" | "date-value" | "time-value" | "currency") => {
                        Category::NumberFormats
                    },
                    _ => category(n, part, self.source),
                };
                self.uncertain.insert(feature);
            }
        }
        for child in n.children() {
            if child.is_element() {
                self.odf(part, doc, child);
            } else if child.is_text() && child.text().is_some_and(|v| !v.trim().is_empty()) {
                self.uncertain.insert(Category::Text);
            }
        }
    }

    fn element(&mut self, part: &str, n: Node<'_, '_>) -> std::result::Result<(), Category> {
        let parent = |ns: &str, local: &str| {
            n.parent_element()
                .is_some_and(|p| p.has_tag_name((ns, local)))
        };
        let root = n.parent().is_some_and(|p| p.is_root());
        let content = part == "content.xml";
        let styles = part == "styles.xml";
        let calc = self.source == FileFormat::Ods
            && matches!(
                self.target,
                FileFormat::Xls | FileFormat::Xlsx | FileFormat::Xlsb
            );
        let impress = self.source == FileFormat::Odp && self.target == FileFormat::Pptx;
        match (n.tag_name().namespace(), n.tag_name().name()) {
            (Some(OFFICENS), "document-content") if root && content => {},
            (Some(OFFICENS), "document-styles") if root && styles => {},
            (Some(OFFICENS), "document-settings") if root && part == "settings.xml" => {},
            (Some(OFFICENS), "document-meta") if root && part == "meta.xml" => {},
            (Some(OFFICENS), "settings") if parent(OFFICENS, "document-settings") => {},
            (Some(OFFICENS), "meta") if parent(OFFICENS, "document-meta") => {},
            (Some(OFFICENS), "automatic-styles" | "font-face-decls")
                if parent(OFFICENS, "document-content") || parent(OFFICENS, "document-styles") => {
            },
            (Some(OFFICENS), "master-styles") if calc && parent(OFFICENS, "document-styles") => {},
            (Some(OFFICENS), "styles") if parent(OFFICENS, "document-styles") => {},
            (Some(OFFICENS), "body") if parent(OFFICENS, "document-content") => {},
            (Some(OFFICENS), "spreadsheet") if calc && parent(OFFICENS, "body") => {},
            // Empty, hidden grid bands. A visible column would expose the
            // differing default widths and font metrics of the Excel readers.
            (Some(TABLENS), "table") if calc && parent(OFFICENS, "spreadsheet") => {
                if self.pages > 0 && self.rows == 0 {
                    self.uncertain.insert(Category::Dimensions);
                }
                self.rows = 0;
                self.columns = 0;
                self.pages += 1;
                if !unique(&mut self.names, n.attribute((TABLENS, "name"))) {
                    return Err(Category::SheetViews);
                }
                if !n
                    .children()
                    .any(|c| c.has_tag_name((TABLENS, "table-column")))
                {
                    self.uncertain.insert(Category::Dimensions);
                }
            },
            (Some(TABLENS), "table-column") if calc && parent(TABLENS, "table") => {
                self.columns = self
                    .columns
                    .saturating_add(repeat(n, "number-columns-repeated"));
                if n.attribute((TABLENS, "visibility")) != Some("collapse")
                    || self.rows != 0
                    || self.columns > 256
                {
                    return Err(Category::Dimensions);
                }
            },
            (Some(TABLENS), "table-row") if calc && parent(TABLENS, "table") => {
                self.rows = self.rows.saturating_add(repeat(n, "number-rows-repeated"));
                self.cells = 0;
                if self.rows > 256 || n.attribute((TABLENS, "visibility")) != Some("collapse") {
                    return Err(Category::Dimensions);
                }
            },
            (Some(TABLENS), "table-cell") if calc && parent(TABLENS, "table-row") => {
                self.cells = self.cells.saturating_add(1);
                if n.attributes().any(|a| !unit_repeat(n, a))
                    || n.has_children()
                    || self.cells > self.columns
                {
                    if n.attribute((TABLENS, "formula")).is_some() {
                        return Err(Category::Formulas);
                    }
                    if n.attribute((TABLENS, "number-columns-spanned")).is_some()
                        || n.attribute((TABLENS, "number-rows-spanned")).is_some()
                    {
                        return Err(Category::Merges);
                    }
                    return Err(Category::Cells);
                }
            },
            (Some(TABLENS), "table-column-group" | "table-row-group") if calc => {
                return Err(Category::Dimensions);
            },
            (Some(OFFICENS), "presentation") if impress && parent(OFFICENS, "body") => {},
            (Some(OFFICENS), "master-styles") if impress && parent(OFFICENS, "document-styles") => {
            },
            (Some(STYLENS), "page-layout")
                if impress && styles && parent(OFFICENS, "automatic-styles") =>
            {
                self.layouts += 1;
                if !bind(&mut self.layout, n.attribute((STYLENS, "name")))
                    || !one_child(n, STYLENS, "page-layout-properties")
                {
                    return Err(Category::SlideSize);
                }
            },
            (Some(STYLENS), "page-layout-properties")
                if impress && parent(STYLENS, "page-layout") =>
            {
                if !matches!(
                    (
                        n.attribute((FONS, "page-width")),
                        n.attribute((FONS, "page-height"))
                    ),
                    (Some("25cm"), Some("18cm"))
                        | (Some("28cm"), Some("21cm" | "15.75cm"))
                        | (Some("25.4cm" | "33.867cm"), Some("19.05cm"))
                ) {
                    return Err(Category::SlideSize);
                }
            },
            (Some(STYLENS), "master-page") if impress && parent(OFFICENS, "master-styles") => {
                self.masters += 1;
                if n.children().any(|c| c.is_element())
                    || !bind(&mut self.master, n.attribute((STYLENS, "name")))
                    || !bind(&mut self.layout, n.attribute((STYLENS, "page-layout-name")))
                {
                    return Err(Category::MastersLayouts);
                }
            },
            (Some(STYLENS), "style")
                if impress && content && parent(OFFICENS, "automatic-styles") =>
            {
                if n.attribute((STYLENS, "family")) != Some("drawing-page")
                    || !unique(&mut self.backgrounds, n.attribute((STYLENS, "name")))
                    || !one_child(n, STYLENS, "drawing-page-properties")
                {
                    return Err(Category::Styles);
                }
            },
            (Some(STYLENS), "drawing-page-properties") if impress && parent(STYLENS, "style") => {
                if n.attribute((DRAWNS, "fill")) != Some("solid")
                    || !n.attribute((DRAWNS, "fill-color")).is_some_and(|v| {
                        v.len() == 7
                            && v.starts_with('#')
                            && v.as_bytes()[1..].iter().all(u8::is_ascii_hexdigit)
                    })
                {
                    return Err(Category::Backgrounds);
                }
            },
            (Some(DRAWNS), "page") if impress && parent(OFFICENS, "presentation") => {
                self.pages += 1;
                if self.pages > 32
                    || !n
                        .attribute((DRAWNS, "name"))
                        .is_some_and(|name| label(name) && self.names.insert(name.to_owned()))
                {
                    self.uncertain.insert(Category::SlideShows);
                }
                if !bind(&mut self.master, n.attribute((DRAWNS, "master-page-name"))) {
                    self.uncertain.insert(Category::MastersLayouts);
                }
                // An implicit canvas can acquire a solid white master fill
                // even when an empty page happens to print identically.
                if !n
                    .attribute((DRAWNS, "style-name"))
                    .is_some_and(|name| self.backgrounds.contains(name))
                {
                    self.uncertain.insert(Category::Backgrounds);
                }
            },
            (Some(DRAWNS), "frame") if impress => {
                // Native PPTX import can shorten even an exactly encoded
                // picture frame by one drawing unit and alter edge pixels.
                if n.children().any(|c| c.has_tag_name((TABLENS, "table"))) {
                    return Err(Category::Tables);
                }
                if n.children().any(|c| c.has_tag_name((DRAWNS, "image"))) {
                    return Err(Category::Images);
                }
                return Err(Category::Shapes);
            },
            _ => return Err(category(n, part, self.source)),
        }
        Ok(())
    }

    fn attribute(n: Node<'_, '_>, a: Attribute<'_, '_>) -> bool {
        match (
            n.tag_name().namespace(),
            n.tag_name().name(),
            a.namespace(),
            a.name(),
        ) {
            (
                Some(OFFICENS),
                "document-content" | "document-styles" | "document-settings" | "document-meta",
                Some(OFFICENS),
                "version",
            ) => a.value() == "1.3",
            (Some(TABLENS), "table", Some(TABLENS), "name") => simple_name(a.value()),
            (Some(TABLENS), "table-column" | "table-row", Some(TABLENS), "visibility") => {
                a.value() == "collapse"
            },
            (Some(TABLENS), "table-column", Some(TABLENS), "number-columns-repeated")
            | (Some(TABLENS), "table-row", Some(TABLENS), "number-rows-repeated") => a
                .value()
                .parse::<u32>()
                .is_ok_and(|v| (1..=256).contains(&v)),
            (Some(DRAWNS), "page", Some(DRAWNS), "name") => label(a.value()),
            (Some(DRAWNS), "page", Some(DRAWNS), "master-page-name" | "style-name")
            | (Some(STYLENS), "master-page", Some(STYLENS), "name" | "page-layout-name")
            | (Some(STYLENS), "style" | "page-layout", Some(STYLENS), "name") => {
                simple_name(a.value())
            },
            // Values and owner relationships are checked together in element.
            (Some(STYLENS), "style", Some(STYLENS), "family")
            | (Some(STYLENS), "drawing-page-properties", Some(DRAWNS), "fill" | "fill-color")
            | (Some(STYLENS), "page-layout-properties", Some(FONS), "page-width" | "page-height") => {
                true
            },
            _ => false,
        }
    }

    #[cfg(feature = "odp")]
    pub(crate) fn fixed_canvas(&self) -> bool {
        self.target == FileFormat::Pptx
            && self.masters == 1
            && self.layouts == 1
            && self.pages > 0
            && self.uncertain.is_empty()
    }

    pub(crate) fn finish(mut self, rec: &mut Recorder<'_>) -> Result<()> {
        if self.target == self.source {
            return Ok(());
        }
        // Keep the geometry mapping for fixed canvases. The nominal line
        // spacing still moves the printed baseline on PowerPoint import, even
        // when a low-resolution raster rounds to the same pixels.
        #[cfg(feature = "odp")]
        if self.source == FileFormat::Odp
            && self.target == FileFormat::Pptx
            && let Err(category) = super::equivalence::slide_defaults(
                self.masters == 1 && self.layouts == 1 && self.pages > 0,
                self.frames.visible_text,
            )
        {
            self.uncertain.insert(category);
        }
        if self.source == FileFormat::Odp
            && (self.masters != 1 || self.layouts != 1 || self.pages == 0)
        {
            self.uncertain.insert(Category::MastersLayouts);
        } else if self.source == FileFormat::Ods && (self.pages == 0 || self.rows == 0) {
            self.uncertain.insert(Category::SheetViews);
        }
        for feature in self.uncertain {
            rec.degraded(feature, Location::Document, Reason::Approximated)?;
        }
        Ok(())
    }
}

fn label(s: &str) -> bool {
    simple_name(s) || (plain(s, 31) && s.bytes().all(|b| b.is_ascii_alphabetic() || b == b' '))
}

fn simple_name(s: &str) -> bool {
    !s.is_empty() && s.len() <= 31 && s.bytes().all(|b| b.is_ascii_alphanumeric() || b == b'-')
}

fn one_child(n: Node<'_, '_>, ns: &str, name: &str) -> bool {
    let mut children = n.children().filter(|c| c.is_element());
    children.next().is_some_and(|c| c.has_tag_name((ns, name))) && children.next().is_none()
}

fn repeat(n: Node<'_, '_>, key: &str) -> u32 {
    n.attribute((TABLENS, key))
        .map_or(1, |s| s.parse().unwrap_or(u32::MAX))
}

fn bind(slot: &mut Option<String>, name: Option<&str>) -> bool {
    let Some(name) = name.filter(|v| simple_name(v)) else {
        return false;
    };
    slot.get_or_insert_with(|| name.to_owned()) == name
}

/// Bound the number of visible tabs or pages independently of source repeats.
/// Reusing a label can cause a target reader to generate a different name.
fn unique(names: &mut BTreeSet<String>, name: Option<&str>) -> bool {
    names.len() < 32 && name.is_some_and(|s| simple_name(s) && names.insert(s.to_owned()))
}

#[cfg(feature = "ods")]
mod calc;

/// Closed attribute sets for the profiles below. Required values are checked
/// by each owner. Whitespace between elements has no effect on the layout.
fn unit_repeat(n: Node<'_, '_>, a: Attribute<'_, '_>) -> bool {
    a.namespace() == Some(TABLENS)
        && n.tag_name().namespace() == Some(TABLENS)
        && matches!(
            (n.tag_name().name(), a.name()),
            ("table-row", "number-rows-repeated")
                | (
                    "table-column" | "table-cell" | "covered-table-cell",
                    "number-columns-repeated"
                )
        )
        && a.value().parse::<u32>() == Ok(1)
}

fn fields(n: Node<'_, '_>, allowed: &[(&str, &str)]) -> bool {
    n.attributes().all(|a| {
        unit_repeat(n, a)
            || a.namespace()
                .is_some_and(|ns| allowed.contains(&(ns, a.name())))
    }) && n
        .children()
        .filter(Node::is_text)
        .all(|t| t.text().unwrap_or_default().trim().is_empty())
}

fn leaf(n: Node<'_, '_>, allowed: &[(&str, &str)]) -> bool {
    fields(n, allowed) && !n.children().any(|c| c.is_element())
}

fn hex_color(v: &str) -> bool {
    v.len() == 7 && v.starts_with('#') && v.as_bytes()[1..].iter().all(u8::is_ascii_hexdigit)
}

fn positive_points(value: &str, range: std::ops::RangeInclusive<u16>) -> Option<u16> {
    let points = value.strip_suffix("pt")?.parse().ok()?;
    range.contains(&points).then_some(points)
}

fn plain(s: &str, max: usize) -> bool {
    !s.is_empty()
        && s.len() <= max
        && s.trim() == s
        && !s.contains("  ")
        && s.bytes()
            .all(|b| b.is_ascii_alphanumeric() || b" .,-".contains(&b))
}
