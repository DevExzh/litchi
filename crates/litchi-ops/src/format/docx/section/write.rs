//! Edit logical sections and verify the rewritten layout.

use super::super::{Docx, DocxEditor, Node, element, main_part, setters, spec, write::Commit};
use super::{K, STRICT_DIRECTION, SectionKey, TEXT_DIRECTION, resolve};
use crate::Result;
use crate::registry::{Access, Operation};
use crate::value::{Scalar, ValueType};
use litchi_docx::header_footer::Role;
use litchi_docx::section::{Descriptor, Inventory, Reference, layout::raw::Field as F};

static SIDES: &[(F, F, F, F)] = &[
    (F::TopVal, F::TopSz, F::TopColor, F::TopSpace),
    (F::LeftVal, F::LeftSz, F::LeftColor, F::LeftSpace),
    (F::BottomVal, F::BottomSz, F::BottomColor, F::BottomSpace),
    (F::RightVal, F::RightSz, F::RightColor, F::RightSpace),
];

struct Layout {
    size: Option<litchi_docx::section::PageSize>,
    margins: Option<litchi_docx::section::Margins>,
    columns: Option<litchi_docx::section::Columns>,
    start: Option<litchi_docx::section::Start>,
    reorient: bool,
    width_set: bool,
    height_set: bool,
    attrs: Vec<(F, Option<String>)>,
    clear_borders: bool,
    box_border: bool,
}

impl Layout {
    fn of(section: &Descriptor) -> Self {
        Self {
            size: section.page_size(),
            margins: section.margins(),
            columns: section.columns(),
            start: section.start(),
            reorient: false,
            width_set: false,
            height_set: false,
            attrs: Vec::new(),
            clear_borders: false,
            box_border: false,
        }
    }

    fn border(&mut self, side: F, text: &str) -> Result<()> {
        use litchi_docx::properties::HexColor;
        let (_, sz, color, space) = SIDES
            .iter()
            .find(|s| s.0 == side)
            .ok_or_else(|| element::refusal("unknown page border side"))?;
        let b = setters::parse_border(text)?;
        if text.split(';').count() > 4
            || b.size.is_some_and(|s| s.0 > 96)
            || b.space.is_some_and(|s| s.0 > 31)
        {
            return Err(crate::Error::new(
                crate::Code::InvalidValue,
                "invalid page border size, spacing or extra component",
            ));
        }
        self.attrs.extend([
            (side, Some(b.style.as_str().to_owned())),
            (*sz, b.size.map(|n| n.0.to_string())),
            (
                *color,
                b.color.map(|c| match c {
                    HexColor::Auto => "auto".to_owned(),
                    HexColor::Rgb([r, g, b]) => format!("{r:02X}{g:02X}{b:02X}"),
                }),
            ),
            (*space, b.space.map(|n| n.0.to_string())),
        ]);
        Ok(())
    }

    fn prepare(
        &mut self,
        key: &str,
        input: &crate::props::PropValue<'_>,
        operation: Operation,
        assigned: &mut super::super::aliases::Assigned,
    ) -> Result<()> {
        use crate::props::PropValue;
        let (index, mut entry) = resolve(key)?;
        assigned.record(index, entry.spec.name, key)?;
        // Keep direction=rtl/ltr and allow boolean input under its bidi alias.
        if key.eq_ignore_ascii_case("bidi")
            && (matches!(input, PropValue::Bool(_))
                || input
                    .as_text()
                    .is_some_and(|v| spec::DIRECTION.get(v).is_none()))
        {
            entry.spec.ty = ValueType::Bool;
        }
        if matches!(operation, Operation::Add)
            && matches!(entry.access, Access::SetAndAdd(K::Count))
            && let Some((count, space)) = input.as_text().and_then(|s| s.split_once(','))
        {
            resolve("columnSpace")?
                .1
                .prepare(operation, &PropValue::from(space), |k, v| self.apply(k, v))?;
            return entry.prepare(operation, &PropValue::from(count), |k, v| self.apply(k, v));
        }
        let clear = entry.clear
            && input
                .as_text()
                .is_some_and(|s| s.eq_ignore_ascii_case("none") || s.eq_ignore_ascii_case("off"));
        entry.prepare(
            operation,
            if clear { &PropValue::Null } else { input },
            |k, v| self.apply(k, v),
        )
    }

    fn apply(&mut self, key: SectionKey, val: Option<Scalar<'_>>) -> Result<()> {
        use litchi_docx::section::{Emu, Orientation, Start};
        let invalid =
            || crate::Error::new(crate::Code::InvalidValue, "invalid section property value");
        let length = || match val {
            Some(Scalar::Length(value)) => Ok(Some(Emu::from_twips(setters::twips(value)?.0))),
            _ => Err(invalid()),
        };
        match (key, val) {
            (K::Start, Some(Scalar::Token(v))) => {
                self.start = Some(Start::from_xml(v).ok_or_else(invalid)?)
            },
            (K::Orientation, Some(Scalar::Token(v))) => {
                self.size.get_or_insert_default().orientation =
                    Orientation::from_xml(v).ok_or_else(invalid)?;
                self.reorient = true;
            },
            (K::Width, _) => {
                self.size.get_or_insert_default().width = length()?;
                self.width_set = true;
            },
            (K::Height, _) => {
                self.size.get_or_insert_default().height = length()?;
                self.height_set = true;
            },
            (K::Top, _) => self.margins.get_or_insert_default().top = length()?,
            (K::Bottom, _) => self.margins.get_or_insert_default().bottom = length()?,
            (K::Left, _) => self.margins.get_or_insert_default().left = length()?,
            (K::Right, _) => self.margins.get_or_insert_default().right = length()?,
            (K::Footer, _) => self.margins.get_or_insert_default().footer = length()?,
            (K::Header, _) => self.margins.get_or_insert_default().header = length()?,
            (K::Gutter, _) => self.margins.get_or_insert_default().gutter = length()?,
            (K::Space, _) => self.columns.get_or_insert_default().space = length()?,
            (K::Count, Some(Scalar::Int(v))) => {
                self.columns.get_or_insert_default().count =
                    u16::try_from(v).map_err(|_| invalid())?
            },
            (K::Separator, Some(Scalar::Bool(v))) => {
                self.columns.get_or_insert_default().separator = v
            },
            (K::EqualWidth, Some(Scalar::Bool(v))) => {
                self.columns.get_or_insert_default().equal_width = v
            },
            (K::Borders, Some(Scalar::Token(v))) => {
                self.clear_borders = v == "none";
                self.box_border = v == "box";
            },
            (K::Attr(field), Some(Scalar::Text(v))) => self.border(field, v)?,
            (K::Attr(field), scalar) => {
                let value = match scalar {
                    None => None,
                    Some(Scalar::Bool(v)) => Some(u8::from(v).to_string()),
                    Some(Scalar::Int(v)) => Some(v.to_string()),
                    Some(Scalar::Token(v)) => Some(
                        match (field, v) {
                            (F::Bidi, "rtl") => "1",
                            (F::Bidi, _) => "0",
                            (F::LineRestart, "restartPage") => "newPage",
                            (F::LineRestart, "restartSection") => "newSection",
                            (F::FootPosition, "beneath") => "beneathText",
                            (F::PageFormat, "japaneseDigitalTen") => "japaneseDigitalTenThousand",
                            _ => v,
                        }
                        .to_owned(),
                    ),
                    _ => return Err(invalid()),
                };
                self.attrs.push((field, value));
            },
            _ => return Err(invalid()),
        }
        Ok(())
    }
}

// Word resolves each default, first-page and even-page link independently,
// including links hidden by the current section's page settings.
#[derive(Clone, Copy, Default, PartialEq)]
struct Stories<'a>([Option<(Role, &'a Reference)>; 6]);

impl<'a> Stories<'a> {
    fn apply(&mut self, section: &'a Descriptor) {
        for (offset, role, refs) in [
            (0, Role::Header, section.headers()),
            (3, Role::Footer, section.footers()),
        ] {
            for link in refs {
                self.0[offset + link.kind as usize - 1] = Some((role, link));
            }
        }
    }
}

impl Docx {
    pub(in super::super) fn remove_sections(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        budget: usize,
    ) -> Result<Commit> {
        use super::super::{marks::MarkValue, node::Value};
        use litchi_docx::section::layout;

        let final_section = || {
            element::refusal("the final section of a Word document cannot be removed")
                .with_suggestion("set its page layout instead, or remove an earlier /section[N] to join it to the following section")
        };
        let mut breaks = Vec::with_capacity(nodes.len());
        for node in nodes {
            match &node.value {
                Value::Section(_) => return Err(final_section()),
                Value::Mark(mark) if let MarkValue::Section(all, index) = mark.as_ref() => {
                    if *index + 1 == all.sections().len() {
                        return Err(final_section());
                    }
                    breaks.push(*index);
                },
                _ => return Err(element::refusal("select only section breaks to remove")),
            }
        }
        self.change_main(
            editor,
            budget,
            breaks.len(),
            |before, limits, document, _| {
                let limits = limits.sections_value();
                let snapshot = layout::Snapshot::from_document(document, limits)?;
                let sections = snapshot.inventory().sections();
                let mut removed = vec![false; sections.len()];
                let mut cuts = Vec::with_capacity(breaks.len());
                for index in breaks {
                    let span = snapshot.section_break_range(index).ok_or_else(|| {
                        element::refusal("the section break has no editable source range")
                    })?;
                    removed[index] = true;
                    cuts.push((span, Vec::new()));
                }
                let mut original = Stories::default();
                let mut surviving = Stories::default();
                for (i, section) in sections.iter().enumerate() {
                    original.apply(section);
                    if removed[i] {
                        continue;
                    }
                    surviving.apply(section);
                    if surviving != original {
                        let mut missing = Vec::new();
                        for (old, new) in original.0.into_iter().zip(surviving.0) {
                            if let Some(link) = old
                                && old != new
                            {
                                missing.push(link);
                            }
                        }
                        cuts.push(document.section_with_inherited_stories(&snapshot, i, &missing)?);
                        surviving = original;
                    }
                }
                let xml = main_part::splice(before, cuts, budget)?;
                let inventory = Inventory::parse(&xml, limits)?;
                let mut wanted = Stories::default();
                let mut actual = Stories::default();
                let mut remaining = inventory.sections().iter();
                for (section, deleted) in sections.iter().zip(removed) {
                    wanted.apply(section);
                    if deleted {
                        continue;
                    }
                    let next = remaining
                        .next()
                        .ok_or_else(|| element::refusal("the following section is missing"))?;
                    actual.apply(next);
                    if actual != wanted {
                        return Err(element::refusal(
                            "removing the section break would change a header or footer",
                        ));
                    }
                }
                if remaining.next().is_some() {
                    return Err(element::refusal("the section break could not be removed"));
                }
                Ok(xml)
            },
        )
    }

    pub(in super::super) fn set_sections(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        props: &crate::props::Props<'_>,
        budget: usize,
    ) -> Result<Commit> {
        use super::super::{marks::MarkValue, node::Value as V};
        use litchi_docx::section::Selector;

        let mut selectors = Vec::with_capacity(nodes.len());
        for node in nodes {
            let selector = match &node.value {
                V::Section(_) => Selector::body_final(),
                V::Mark(mark) => match mark.as_ref() {
                    MarkValue::Section(_, index) => Selector::from(*index),
                    _ => return Err(element::refusal("expected a section")),
                },
                _ => return Err(element::refusal("expected a section")),
            };
            selectors.push(selector);
        }
        self.change_main(
            editor,
            budget,
            selectors.len(),
            |before, limits, document, _| {
                rewrite_sections(
                    before,
                    limits.sections_value(),
                    document,
                    Some(&selectors),
                    props,
                    Operation::Set,
                    budget,
                )
            },
        )
    }
}

pub(in super::super) fn rewrite_sections(
    before: &std::sync::Arc<Vec<u8>>,
    limits: &litchi_docx::section::Limits,
    document: &litchi_docx::document::Snapshot,
    selectors: Option<&[litchi_docx::section::Selector]>,
    props: &crate::props::Props<'_>,
    operation: Operation,
    budget: usize,
) -> Result<std::sync::Arc<Vec<u8>>> {
    use litchi_docx::section::layout;
    let snapshot = layout::Snapshot::from_document(document, limits)?;
    let mut replacements = Vec::new();
    let mut expected = Vec::new();
    let mut seen = std::collections::BTreeSet::new();
    // The last logical section can be implicit until a root write.
    let last = [(snapshot.inventory().sections().len() - 1).into()];
    let root = selectors.is_none();
    for &selector in selectors.unwrap_or(&last) {
        let section = snapshot
            .section(selector)
            .ok_or_else(|| element::refusal("section is missing"))?;
        if !seen.insert(section.position().get()) {
            continue;
        }
        let adding = matches!(operation, Operation::Add);
        let preceding = &snapshot.inventory().sections()[..section.position().get()];
        let implicit = section.ownership() == litchi_docx::section::Ownership::Implicit;
        let body_prefix = if adding {
            document.body_word_prefix()?
        } else {
            None
        };
        let mut empty = None;
        let mut tree = if implicit {
            let namespace = document.word_namespace();
            let section = if body_prefix.as_deref() == Some("w") {
                "<w:sectPr/>".to_owned()
            } else {
                format!(r#"<w:sectPr xmlns:w="{namespace}"/>"#)
            };
            let xml = format!(
                r#"<w:document xmlns:w="{namespace}"><w:body>{section}</w:body></w:document>"#
            );
            if root {
                empty = Some((0..0, section.into_bytes()));
            }
            layout::raw::Tree::from_xml_at(xml.into_bytes(), 0, limits)?
        } else {
            snapshot.raw_tree_at(selector, limits)?
        };
        let mut changed = Layout::of(section);
        if adding {
            changed.start = Some(litchi_docx::section::Start::NewPage);
        }
        let mut assigned = super::super::aliases::Assigned::default();
        for (key, input) in props.iter() {
            changed
                .prepare(key.as_str(), input, operation, &mut assigned)
                .map_err(|error| {
                    error
                        .with_property_wire(key.as_str().to_owned())
                        .with_format(litchi_core::FileFormat::Docx)
                })?;
        }
        if document.word_namespace() == "http://purl.oclc.org/ooxml/wordprocessingml/main" {
            for (field, value) in &mut changed.attrs {
                if *field == F::TextDirection
                    && let Some(text) = value
                    && let Some(i) = TEXT_DIRECTION
                        .values()
                        .iter()
                        .position(|t| *t == text.as_str())
                {
                    *text = STRICT_DIRECTION[i].to_owned();
                }
            }
        }
        if changed.box_border {
            for &(side, ..) in SIDES {
                if !changed.attrs.iter().any(|p| p.0 == side) {
                    changed.border(side, "single;32;auto")?;
                }
            }
        }
        let Layout {
            mut size,
            mut margins,
            columns,
            start,
            reorient,
            width_set,
            height_set,
            mut attrs,
            clear_borders,
            box_border: _,
        } = changed;
        // Word and LibreOffice lay a page out by its width and height;
        // the orientation attribute alone does not turn the page.
        if reorient
            && !(width_set && height_set)
            && let Some(page) = size.as_mut()
        {
            let old = section.page_size().unwrap_or_default();
            let mut oriented = litchi_docx::section::PageSize {
                orientation: page.orientation,
                ..old
            };
            orient_page(&mut oriented, old.orientation, preceding, root);
            if !width_set {
                page.width = oriented.width;
            }
            if !height_set {
                page.height = oriented.height;
            }
        }
        if root
            && reorient
            && let Some(page) = size.as_ref()
            && let (Some(w), Some(h)) = (page.width, page.height)
            && w != h
            && (w > h) != (page.orientation == litchi_docx::section::Orientation::Landscape)
        {
            return Err(crate::Error::new(
                crate::Code::InvalidValue,
                "page dimensions conflict with orientation",
            )
            .with_property_wire("orientation"));
        }
        // A new CT_PageMar needs all seven distances, even when the
        // source omitted some and no margin override changed a value.
        if (adding || margins != section.margins())
            && let Some(local) = margins.as_mut()
        {
            complete_margins(local, preceding);
        }
        // The native tree has already decoded the source. These setters
        // validate the requested geometry before they mutate their snapshot.
        let invalid_layout = |error, keys: &[&str]| match error {
            litchi_docx::Error::InvalidFormat(reason) => {
                let mut error = crate::Error::new(crate::Code::InvalidValue, reason)
                    .with_format(litchi_core::FileFormat::Docx);
                if let Some((key, _)) = props
                    .iter()
                    .find(|(key, _)| keys.iter().any(|name| key.eq_ignore_ascii_case(name)))
                {
                    error = error.with_property_wire(key.as_str().to_owned());
                }
                error
            },
            other => crate::Error::from(other),
        };
        if section.page_size() != size {
            tree.set_page_size(size)
                .map_err(|e| invalid_layout(e, &["pageWidth", "pageHeight", "orientation"]))?;
        }
        if section.margins() != margins {
            tree.set_margins(margins).map_err(|e| {
                invalid_layout(
                    e,
                    &[
                        "marginTop",
                        "marginBottom",
                        "marginLeft",
                        "marginRight",
                        "marginFooter",
                        "marginHeader",
                        "marginGutter",
                    ],
                )
            })?;
        }
        if section.columns_ref() != columns.as_ref() {
            tree.set_columns(columns.clone()).map_err(|e| {
                if root
                    && props
                        .iter()
                        .any(|(key, _)| key.eq_ignore_ascii_case("columns.equalWidth"))
                {
                    return invalid_layout(e, &["columns.equalWidth"]);
                }
                invalid_layout(
                    e,
                    &[
                        "columns",
                        "columns.equalWidth",
                        "columns.separator",
                        "columnSpace",
                    ],
                )
            })?;
        }
        if section.start() != start {
            tree.set_start(start)?;
        }
        // ECMA-376 Part 1 §17.6.17. The break governs the preceding
        // content, so copy its final layout and leave the body owner intact.
        let replacement = if adding {
            let fragment = tree.section_break_fragment(&mut attrs, clear_borders)?;
            let prefix = body_prefix.map_or_else(String::new, |p| format!("{p}:"));
            let mut para = format!("<{prefix}p><{prefix}pPr>").into_bytes();
            para.extend_from_slice(&fragment);
            para.extend_from_slice(format!("</{prefix}pPr></{prefix}p>").as_bytes());
            let end = document.body_content_end();
            (end..end, para)
        } else if let Some(replacement) = tree
            .section_fragment_with(&mut attrs, clear_borders)?
            .or(empty)
        {
            if implicit {
                let end = document.body_content_end();
                if !before
                    .get(end..)
                    .is_some_and(|tail| tail.starts_with(b"</"))
                {
                    return Err(element::refusal("the implicit section has no body end tag"));
                }
                (end..end, replacement.1)
            } else {
                replacement
            }
        } else {
            continue;
        };
        replacements.push(replacement);
        expected.push((selector, size, margins, columns, start, attrs));
    }
    if replacements.is_empty() {
        return Ok(before.clone());
    }
    let xml = main_part::splice(before, replacements, budget)?;
    let inventory = Inventory::parse(&xml, limits)?;
    for (selector, size, margins, columns, start, attrs) in expected {
        if !inventory.section(selector).is_some_and(|s| {
            s.page_size() == size
                && s.margins() == margins
                && s.columns_ref() == columns.as_ref()
                && s.start() == start
                && attrs
                    .iter()
                    .all(|(field, wanted)| s.attribute(*field) == wanted.as_deref())
        }) {
            return Err(element::refusal(
                "section properties differ after rewriting the main part",
            ));
        }
    }
    Ok(xml)
}

/// Complete missing page dimensions from the preceding section or the
/// Word-compatible Letter default. An authored A4 dimension identifies its
/// companion on a partial page size. ECMA-376 Part 1 §17.6.13 makes the
/// printer paper code descriptive only.
fn orient_page(
    page: &mut litchi_docx::section::PageSize,
    old: litchi_docx::section::Orientation,
    preceding: &[Descriptor],
    root: bool,
) {
    use litchi_docx::section::{Emu, Orientation};
    if !root && page.orientation == old && page.width.is_some() && page.height.is_some() {
        return;
    }
    let inherited = preceding
        .iter()
        .rev()
        .filter_map(Descriptor::page_size)
        .find_map(|p| Some((p.width?, p.height?)));
    let (short, long) = if let Some((w, h)) = inherited {
        (w.min(h), w.max(h))
    } else {
        let a4 = litchi_docx::builder::SectionProperties::a4();
        let a4_dimension = [page.width, page.height].into_iter().flatten().any(|v| {
            [a4.page_width, a4.page_height]
                .into_iter()
                .any(|twips| v.get().abs_diff(Emu::from_twips(i64::from(twips)).get()) <= 635)
        });
        let paper = if a4_dimension {
            a4
        } else {
            litchi_docx::builder::SectionProperties::letter()
        };
        (
            Emu::from_twips(i64::from(paper.page_width)),
            Emu::from_twips(i64::from(paper.page_height)),
        )
    };
    let (mut w, mut h) = if old == Orientation::Landscape {
        (long, short)
    } else {
        (short, long)
    };
    w = page.width.unwrap_or(w);
    h = page.height.unwrap_or(h);
    if (page.orientation == Orientation::Landscape && w < h)
        || (page.orientation == Orientation::Portrait && w > h)
    {
        std::mem::swap(&mut w, &mut h);
    }
    page.width = Some(w);
    page.height = Some(h);
}

/// CT_PageMar requires all seven distances. Preserve inherited values before
/// falling back to the page margins used by the DOCX authoring model.
fn complete_margins(local: &mut litchi_docx::section::Margins, preceding: &[Descriptor]) {
    use litchi_docx::section::{Emu, Margins};
    fn inherit(local: &mut Margins, ancestor: Margins) {
        local.top = local.top.or(ancestor.top);
        local.bottom = local.bottom.or(ancestor.bottom);
        local.left = local.left.or(ancestor.left);
        local.right = local.right.or(ancestor.right);
        local.header = local.header.or(ancestor.header);
        local.footer = local.footer.or(ancestor.footer);
        local.gutter = local.gutter.or(ancestor.gutter);
    }
    for ancestor in preceding.iter().rev().filter_map(Descriptor::margins) {
        inherit(local, ancestor);
    }
    let defaults = litchi_docx::builder::SectionProperties::default();
    let distance = |value| Some(Emu::from_twips(i64::from(value)));
    inherit(
        local,
        Margins {
            top: distance(defaults.margin_top),
            bottom: distance(defaults.margin_bottom),
            left: distance(defaults.margin_left),
            right: distance(defaults.margin_right),
            header: distance(defaults.header_distance),
            footer: distance(defaults.footer_distance),
            gutter: distance(defaults.gutter),
        },
    );
}
