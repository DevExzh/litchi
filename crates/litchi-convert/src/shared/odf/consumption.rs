//! Per-occurrence coverage of the source XML. Traversing a subtree or indexing
//! a style does not consume its contents. Each attribute has a separate bit.

use crate::{Category, FileFormat, Location, Reason, Result, report::Recorder};
use litchi_odf_common::namespace::*;
use roxmltree::{Document as Xml, Node as XmlNode};
use std::cell::Cell;

// The first three bits describe the element. Attribute bits follow in XML order.
const ELEMENT: usize = 0;
const UNUSED_AUTOMATIC: usize = 1;
const REPORTED_SUBTREE: usize = 2;
const ATTRIBUTES: usize = 3;

pub(crate) struct Document<'input> {
    pub(crate) xml: Xml<'input>,
    starts: Vec<u32>,
    bits: Vec<Cell<u64>>,
}

impl<'input> Document<'input> {
    pub(super) fn checked(xml: Xml<'input>, format: FileFormat) -> Result<Self> {
        let mut count = 0;
        let mut starts = Vec::with_capacity(xml.descendants().len());
        // Subtree boundaries are contiguous in roxmltree. The depth stack
        // needs one entry per open element, independent of the part size.
        let mut ends = Vec::new();
        for n in xml.descendants() {
            starts.push(count as u32);
            count += ATTRIBUTES + n.attributes().len();
            if !n.is_element() {
                continue;
            }
            while ends.last().is_some_and(|&end| end < n.id().get()) {
                ends.pop();
            }
            let depth = ends.len() as u64 + 1;
            if depth > super::read::MAX_XML_DEPTH {
                return Err(super::read::limit(
                    format,
                    litchi_odf_common::SemanticLimitKind::Depth,
                    depth,
                    super::read::MAX_XML_DEPTH,
                ));
            }
            if n.has_children()
                && let Some(last) = n.descendants().next_back()
            {
                ends.push(last.id().get());
            }
        }
        Ok(Self {
            xml,
            starts,
            bits: vec![Cell::new(0); count.div_ceil(64)],
        })
    }
    pub(crate) fn root(&self) -> Node<'_, 'input> {
        Node {
            raw: self.xml.root_element(),
            doc: self,
        }
    }
    fn bit(&self, n: XmlNode<'_, '_>, field: usize) -> (&Cell<u64>, u64) {
        let i = self.starts[n.id().get() as usize] as usize + field;
        (&self.bits[i / 64], 1 << (i % 64))
    }

    /// The definition index only marks named automatic styles with no
    /// references. A later lookup can still make the definition effective.
    pub(super) fn unused(&self, n: XmlNode<'_, '_>) -> bool {
        let (bits, mask) = self.bit(n, UNUSED_AUTOMATIC);
        if bits.get() & mask == 0 {
            return false;
        }
        let (bits, mask) = self.bit(n, ELEMENT);
        bits.get() & mask == 0
    }

    pub(crate) fn descendants(&self) -> impl DoubleEndedIterator<Item = Node<'_, 'input>> {
        self.xml.descendants().map(|raw| Node { raw, doc: self })
    }

    pub(crate) fn finish<'a>(
        &'a self,
        part: &'static str,
        format: FileFormat,
        styles: Option<&super::read::Styles<'_>>,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        // Preserve source order and aggregate equal expanded names. Neither
        // the source size nor repetitions can grow the diagnostic index past
        // the caller's retention limit.
        let mut index = std::collections::HashMap::new();
        // Repeated style records generally use the same attribute order.
        // A slot is a hint only: compare the complete field before counting it.
        let mut recent = [usize::MAX; 256];
        let mut pending: Vec<(Field<'_>, u64)> = Vec::new();
        let capacity = rec.options().limits.max_findings.min(4096);
        let mut skip_until = 0;
        for n in self.xml.descendants().filter(XmlNode::is_element) {
            if n.id().get() < skip_until {
                continue;
            }
            let consumed = |field| {
                let (bits, mask) = self.bit(n, field);
                bits.get() & mask != 0
            };
            if consumed(REPORTED_SUBTREE) || self.unused(n) {
                if let Some(last) = n.descendants().next_back() {
                    skip_until = last.id().get() + 1;
                }
                continue;
            }
            let mut cat = None;
            let mut miss = |attr: Option<Name<'a>>, position: usize| -> Result<()> {
                let field = Field {
                    category: match attr {
                        Some((
                            Some(STYLENS | TABLENS),
                            "cell-protect"
                            | "protected"
                            | "structure-protected"
                            | "protection-key"
                            | "protection-key-digest-algorithm",
                        )) => Category::Protection,
                        Some((Some(TABLENS), "print" | "print-ranges")) => Category::PrintSettings,
                        Some((Some(TABLENS), "formula")) => Category::Formulas,
                        Some((Some(XLINKNS), "href")) if n.has_tag_name((TEXTNS, "a")) => {
                            Category::Hyperlinks
                        },
                        _ => *cat.get_or_insert_with(|| category(n, part, format)),
                    },
                    element: (n.tag_name().namespace(), n.tag_name().name()),
                    attribute: attr,
                    setting: n
                        .has_tag_name((CONFIGNS, "config-item"))
                        .then(|| n.attribute((CONFIGNS, "name")))
                        .flatten(),
                };
                let hint = (field.element.1.len() % 16) * 16 + position % 16;
                if let Some((key, count)) = pending.get_mut(recent[hint])
                    && *key == field
                {
                    *count += 1;
                    return Ok(());
                }
                if let Some(&slot) = index.get(&field) {
                    recent[hint] = slot;
                    let entry: &mut (Field<'_>, u64) = &mut pending[slot];
                    entry.1 += 1;
                } else if rec.options().on_loss == crate::OnLoss::Fail || pending.len() >= capacity
                {
                    field.report(part, 1, rec)?;
                } else {
                    recent[hint] = pending.len();
                    index.insert(field, pending.len());
                    pending.push((field, 1));
                }
                Ok(())
            };
            let claimed = consumed(ELEMENT);
            let unhandled_text = n.children().filter(XmlNode::is_text).any(|t| {
                let (bits, mask) = self.bit(t, 0);
                bits.get() & mask == 0 && t.text().is_some_and(|v| !v.trim().is_empty())
            });
            if (!claimed && !structural(n, part))
                || (unhandled_text && !n.has_tag_name((METANS, "generator")))
            {
                miss(None, 0)?;
            }
            for (i, a) in n.attributes().enumerate() {
                // The item finding identifies the configuration key. Its ODF
                // primitive type is part of the same unexplained setting.
                if !claimed
                    && n.has_tag_name((CONFIGNS, "config-item"))
                    && a.namespace() == Some(CONFIGNS)
                    && matches!(a.name(), "name" | "type")
                {
                    continue;
                }
                let mapped = claimed
                    && consumed(i + ATTRIBUTES)
                    && super::owners::accepts(part, format, n, a)
                    && super::consumption_values::mapped(n, a)
                    && styles.is_none_or(|s| s.resolves(n, a));
                if !(mapped || irrelevant(n, a, part)) {
                    miss(Some((a.namespace(), a.name())), i + 1)?;
                }
            }
        }
        for (field, occurrences) in pending {
            field.report(part, occurrences, rec)?;
        }
        Ok(())
    }
}

type Name<'a> = (Option<&'a str>, &'a str);

#[derive(Clone, Copy, Eq, PartialEq)]
struct Field<'a> {
    category: Category,
    element: Name<'a>,
    attribute: Option<Name<'a>>,
    setting: Option<&'a str>,
}

impl std::hash::Hash for Field<'_> {
    fn hash<H: std::hash::Hasher>(&self, h: &mut H) {
        // Avoid rehashing the same long standard namespace URI for every
        // occurrence. Extension URIs retain their full keyed string hash.
        fn namespace<H: std::hash::Hasher>(ns: Option<&str>, h: &mut H) -> u8 {
            match ns {
                None => 0,
                Some(OFFICENS) => 1,
                Some(STYLENS) => 2,
                Some(TEXTNS) => 3,
                Some(TABLENS) => 4,
                Some(DRAWNS) => 5,
                Some(FONS) => 6,
                Some(SVGNS) => 7,
                Some(PRESENTATIONNS) => 8,
                Some(CONFIGNS) => 9,
                Some(NUMBERNS) => 10,
                Some(METANS) => 11,
                Some(DCNS) => 12,
                Some(ANIMNS) => 13,
                Some(SMILNS) => 14,
                Some(XLINKNS) => 15,
                Some(CALCEXTNS) => 16,
                Some(uri) => {
                    std::hash::Hash::hash(uri, h);
                    255
                },
            }
        }
        self.category.hash(h);
        let elem = namespace(self.element.0, h);
        let attr = self.attribute.map(|a| namespace(a.0, h)).unwrap_or(254);
        h.write_u16(u16::from_le_bytes([elem, attr]));
        self.element.1.hash(h);
        if let Some(a) = self.attribute {
            a.1.hash(h);
        }
        if let Some(s) = self.setting {
            s.hash(h);
        }
    }
}

fn diagnostic_name((ns, local): Name<'_>) -> String {
    let bounded = |s: &str| s.floor_char_boundary(s.len().min(160));
    let ns = ns.unwrap_or("");
    let (ns, local) = (&ns[..bounded(ns)], &local[..bounded(local)]);
    let mut name = String::with_capacity(ns.len() + local.len() + 2);
    name.push('{');
    name.push_str(ns);
    name.push('}');
    name.push_str(local);
    name
}

impl Field<'_> {
    fn report(self, part: &'static str, occurrences: u64, rec: &mut Recorder<'_>) -> Result<()> {
        rec.dropped_with(self.category, Location::Document, || Reason::UnmappedOdf {
            part,
            element: diagnostic_name(self.element),
            attribute: self.attribute.map(diagnostic_name),
            setting: self
                .setting
                .map(|v| v[..v.floor_char_boundary(v.len().min(160))].to_owned()),
            occurrences,
        })
    }
}

#[derive(Clone, Copy)]
pub(crate) struct Node<'a, 'input> {
    pub(crate) raw: XmlNode<'a, 'input>,
    doc: &'a Document<'input>,
}

impl PartialEq for Node<'_, '_> {
    fn eq(&self, other: &Self) -> bool {
        self.raw == other.raw
    }
}
impl Eq for Node<'_, '_> {}
impl std::hash::Hash for Node<'_, '_> {
    fn hash<H: std::hash::Hasher>(&self, h: &mut H) {
        self.raw.hash(h);
    }
}

impl<'a, 'input> Node<'a, 'input> {
    fn mark(self, i: usize) {
        let (bits, mask) = self.doc.bit(self.raw, i);
        bits.set(bits.get() | mask);
    }
    pub(crate) fn consumed(self) -> Self {
        self.mark(ELEMENT);
        self
    }
    pub(crate) fn unused_automatic(self) {
        self.mark(UNUSED_AUTOMATIC);
    }
    /// An existing typed finding covers this entire discarded object.
    #[cfg(feature = "ods")]
    pub(crate) fn reported(self) {
        self.mark(REPORTED_SUBTREE);
    }
    fn wrap(self, raw: XmlNode<'a, 'input>) -> Self {
        Self { raw, doc: self.doc }
    }
    pub(crate) fn has_tag_name(self, name: (&str, &str)) -> bool {
        self.raw.has_tag_name(name)
    }
    /// Inspect a value without claiming it, including in selectors and validation.
    #[inline]
    pub(crate) fn attribute(self, name: (&str, &str)) -> Option<&'a str> {
        self.raw.attribute(name)
    }

    /// A successful conversion nominates this occurrence for coverage. The
    /// part, owning element, value domain and reference are checked in finish.
    #[inline]
    pub(crate) fn map_attribute<T>(
        self,
        (ns, key): (&str, &str),
        convert: impl FnOnce(&'a str) -> Option<T>,
    ) -> Option<T> {
        let (i, a) = self
            .raw
            .attributes()
            .enumerate()
            .find(|(_, a)| a.name() == key && a.namespace() == Some(ns))?;
        let result = convert(a.value())?;
        self.mark(i + ATTRIBUTES);
        Some(result)
    }

    /// Use a string verbatim in the model or as the key of a mapped definition.
    #[inline]
    pub(crate) fn copied(self, key: (&str, &str)) -> Option<&'a str> {
        self.map_attribute(key, Some)
    }

    /// Acknowledge a switch or identifier after its handler has used it.
    pub(crate) fn accept(self, key: (&str, &str)) {
        self.map_attribute(key, |_| Some(()));
    }
    pub(crate) fn is_element(&self) -> bool {
        self.raw.is_element()
    }
    pub(crate) fn is_text(&self) -> bool {
        self.raw.is_text()
    }
    pub(crate) fn text(self) -> Option<&'a str> {
        let v = self.raw.text()?;
        if self.is_text() {
            self.mark(ELEMENT);
        } else if let Some(child) = self.children().next().filter(Self::is_text) {
            child.mark(ELEMENT);
        }
        Some(v)
    }
    pub(crate) fn id(self) -> roxmltree::NodeId {
        self.raw.id()
    }
    pub(crate) fn tag_name(self) -> roxmltree::ExpandedName<'a, 'input> {
        self.raw.tag_name()
    }
    pub(crate) fn attributes(self) -> roxmltree::Attributes<'a, 'input> {
        self.raw.attributes()
    }
    pub(crate) fn parent(self) -> Option<Self> {
        self.raw.parent().map(|n| self.wrap(n))
    }
    pub(crate) fn children(self) -> impl DoubleEndedIterator<Item = Self> {
        self.raw.children().map(move |n| self.wrap(n))
    }
    pub(crate) fn descendants(self) -> impl DoubleEndedIterator<Item = Self> {
        self.raw.descendants().map(move |n| self.wrap(n))
    }
    pub(crate) fn ancestors(self) -> impl Iterator<Item = Self> {
        self.raw.ancestors().map(move |n| self.wrap(n))
    }
}

// Only scaffolding and producer bookkeeping are exempt. A child or attribute
// of an exempt element still needs its own disposition.
fn structural(n: XmlNode<'_, '_>, part: &str) -> bool {
    let tag = n.tag_name();
    let in_root = |root| {
        n.parent().is_some_and(|p| {
            p.has_tag_name((OFFICENS, root)) && p.parent().is_some_and(|d| d.is_root())
        })
    };
    match (tag.namespace(), tag.name()) {
        (Some(OFFICENS), "document-content") => {
            matches!(part, "content.xml" | "embedded content.xml")
                && n.parent().is_some_and(|p| p.is_root())
        },
        (Some(OFFICENS), "document-meta") => {
            part == "meta.xml" && n.parent().is_some_and(|p| p.is_root())
        },
        (Some(OFFICENS), "document-settings") => {
            part == "settings.xml" && n.parent().is_some_and(|p| p.is_root())
        },
        (Some(OFFICENS), "document-styles") => {
            part == "styles.xml" && n.parent().is_some_and(|p| p.is_root())
        },
        (Some(OFFICENS), "body") => in_root("document-content"),
        (Some(OFFICENS), "automatic-styles" | "font-face-decls") => {
            in_root("document-styles") || in_root("document-content")
        },
        (Some(OFFICENS), "styles" | "master-styles") => in_root("document-styles"),
        (Some(OFFICENS), "settings") => in_root("document-settings"),
        (Some(OFFICENS), "meta") => in_root("document-meta"),
        (Some(OFFICENS), "scripts") => {
            in_root("document-content") && !n.children().any(|c| c.is_element())
        },
        (Some(METANS), "generator" | "document-statistic") => {
            part == "meta.xml"
                && n.parent()
                    .is_some_and(|p| p.has_tag_name((OFFICENS, "meta")))
        },
        _ => false,
    }
}

fn irrelevant(n: XmlNode<'_, '_>, a: roxmltree::Attribute<'_, '_>, part: &str) -> bool {
    match (a.namespace(), a.name()) {
        (Some(OFFICENS), "version") => {
            matches!(a.value(), "1.0" | "1.1" | "1.2" | "1.3")
                && n.parent().is_some_and(|p| p.is_root())
        },
        (
            Some(METANS),
            "page-count"
            | "table-count"
            | "cell-count"
            | "object-count"
            | "image-count"
            | "paragraph-count"
            | "word-count"
            | "character-count"
            | "non-whitespace-character-count"
            | "ole-object-count"
            | "draw-count",
        ) => part == "meta.xml" && n.has_tag_name((METANS, "document-statistic")),
        (Some(TABLENS), "precision-as-shown" | "automatic-find-labels") => {
            n.has_tag_name((TABLENS, "calculation-settings")) && matches!(a.value(), "false" | "0")
        },
        (Some(TABLENS), "null-year") => {
            n.has_tag_name((TABLENS, "calculation-settings")) && a.value() == "1930"
        },
        (Some(STYLENS), "diagonal-bl-tr" | "diagonal-tl-br" | "rotation-align") => {
            n.has_tag_name((STYLENS, "table-cell-properties")) && a.value() == "none"
        },
        (Some(STYLENS), "repeat-content") => {
            n.has_tag_name((STYLENS, "table-cell-properties")) && matches!(a.value(), "false" | "0")
        },
        (Some(STYLENS), "text-align-source") => {
            n.has_tag_name((STYLENS, "table-cell-properties")) && a.value() == "value-type"
        },
        (Some(XLINKNS), "type") => {
            a.value() == "simple" && n.attribute((XLINKNS, "href")).is_some()
        },
        _ => false,
    }
}

pub(super) fn category(n: XmlNode<'_, '_>, part: &str, format: FileFormat) -> Category {
    if part == "embedded content.xml" {
        return Category::Charts;
    }
    if part == "meta.xml" {
        return Category::Metadata;
    }
    if part == "settings.xml" {
        let setting = n.attribute((CONFIGNS, "name")).unwrap_or("");
        if setting.starts_with("Print") || setting.starts_with("IsPrint") {
            return Category::PrintSettings;
        }
        if matches!(
            setting,
            "AutoCalculate" | "IterationEnabled" | "IterationCount" | "IterationEpsilon"
        ) {
            return Category::Calculation;
        }
        if format == FileFormat::Ods
            && n.ancestors()
                .any(|p| p.attribute((CONFIGNS, "name")) == Some("ooo:view-settings"))
        {
            return Category::SheetViews;
        }
        return Category::Settings;
    }
    for node in n.ancestors().filter(XmlNode::is_element) {
        let ns = node.tag_name().namespace();
        let tag = node.tag_name().name();
        let cat = match (ns, tag) {
            (Some(OFFICENS), "annotation-end") => Category::Comments,
            (Some(OFFICENS), "forms") => Category::Controls,
            (Some(OFFICENS), "scripts") => Category::Macros,
            (Some(PRESENTATIONNS), "animations" | "show-shape" | "hide-shape" | "play") => {
                Category::Animations
            },
            (Some(PRESENTATIONNS), "event-listener" | "sound") => Category::Actions,
            (Some(DRAWNS), "plugin" | "floating-frame" | "applet") => Category::Media,
            (Some(STYLENS), "font-face") => Category::Fonts,
            (Some(STYLENS), "graphic-properties") => Category::Shapes,
            (Some(STYLENS), "drawing-page-properties") => Category::Backgrounds,
            (Some(STYLENS), "table-cell-properties") if format == FileFormat::Odp => {
                Category::Tables
            },
            (Some(NUMBERNS), _) => Category::NumberFormats,
            (Some(CONFIGNS), _) => Category::Settings,
            (Some(PRESENTATIONNS), "notes") => Category::SpeakerNotes,
            (Some(OFFICENS), "annotation") => Category::Comments,
            (Some(TABLENS), "table-template") => Category::CellStyles,
            (
                Some(TABLENS),
                "calculation-settings"
                | "iteration"
                | "null-date"
                | "consolidation"
                | "label-ranges",
            ) => Category::Calculation,
            (Some(TABLENS), "named-expressions" | "named-range" | "named-expression") => {
                Category::DefinedNames
            },
            (Some(STYLENS), "page-layout" | "page-layout-properties" | "header" | "footer")
                if format == FileFormat::Ods =>
            {
                Category::PrintSettings
            },
            (Some(STYLENS), "text-properties") => Category::CharacterFormatting,
            (Some(STYLENS), "paragraph-properties") => Category::ParagraphFormatting,
            (Some(STYLENS), "master-page" | "master-styles") => Category::MastersLayouts,
            (Some(STYLENS), _) if format == FileFormat::Ods => Category::CellStyles,
            (Some(STYLENS), _) => Category::Styles,
            (Some(TABLENS), _) if format == FileFormat::Odp => Category::Tables,
            (Some(TABLENS), _) => Category::Cells,
            (Some(TEXTNS), "a") => Category::Hyperlinks,
            (Some(TEXTNS), _) => Category::Text,
            (Some(ANIMNS | SMILNS), _) => Category::Animations,
            (Some(DRAWNS), "image") => Category::Images,
            (Some(DRAWNS), _) => Category::Shapes,
            _ => continue,
        };
        return cat;
    }
    Category::Other
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{Options, shared::odf::read::document};

    #[test]
    fn reading_an_attribute_does_not_claim_its_value() {
        let xml = format!(
            r#"<office:document-content xmlns:office="{OFFICENS}" xmlns:table="{TABLENS}"><table:table-row table:visibility="collapse"/></office:document-content>"#
        );
        let doc = document(&xml, FileFormat::Ods).unwrap();
        let row = doc.root().children().next().unwrap().consumed();
        assert_eq!(row.attribute((TABLENS, "visibility")), Some("collapse"));
        let opts = Options::new();
        let mut rec = Recorder::new(&opts);
        doc.finish("content.xml", FileFormat::Ods, None, &mut rec)
            .unwrap();
        let report = rec.finish(()).report;
        assert!(
            matches!(report.findings(),[f] if matches!(&f.reason,Reason::UnmappedOdf{attribute:Some(a),occurrences:1,..} if a.ends_with("}visibility")))
        );
    }
}
