//! Local page layout for a logical section of the main story.

use super::{Docx, DocxOwner};
use crate::Result;
use crate::node::{Value, spec::PropSpec};
use crate::value::{Length, LengthSpec, ValueType};
use litchi_docx::section::{Descriptor, Inventory};

pub(super) fn inventory(docx: &Docx) -> Result<&Inventory> {
    let cache = &docx.parts().sections;
    if let Some(sections) = cache.get() {
        docx.owner().check_source()?;
        return Ok(sections);
    }
    let sections = match docx.owner() {
        DocxOwner::Source(p) => p.document()?.visible_sections()?,
        DocxOwner::Eager(p) => p.document()?.section_inventory()?,
    };
    docx.owner().finish(Ok(cache.get_or_init(|| sections)))
}

#[derive(Clone, Copy)]
pub(crate) enum SectionKey {
    Start,
    Width,
    Height,
    Orientation,
    Top,
    Bottom,
    Left,
    Right,
    Header,
    Footer,
    Gutter,
    Count,
    Space,
    Separator,
    EqualWidth,
}

static ORIENTATION: crate::value::Tokens =
    crate::value::Tokens::new("orientation", &["portrait", "landscape"], &[]);
static START: crate::value::Tokens = crate::value::Tokens::new(
    "section break",
    &[
        "continuous",
        "nextColumn",
        "nextPage",
        "evenPage",
        "oddPage",
    ],
    &[],
);

const fn property(
    name: &'static str,
    ty: ValueType,
    key: SectionKey,
) -> crate::registry::Entry<SectionKey> {
    crate::registry::Entry {
        spec: PropSpec::new(name, ty),
        access: crate::registry::Access::Set(key),
        clear: false,
        constraint: match key {
            SectionKey::Count => crate::registry::Constraint::Int { min: 1, max: 45 },
            _ => crate::registry::Constraint::None,
        },
    }
}

crate::registry::registry! {
    pub(super) SECTION_PROPS, SECTION_REGISTRY: SectionKey {
        property("type", ValueType::Token(&START), SectionKey::Start),
        property("pageWidth", ValueType::Length(LengthSpec::EXTENT), SectionKey::Width),
        property("pageHeight", ValueType::Length(LengthSpec::EXTENT), SectionKey::Height),
        property("orientation", ValueType::Token(&ORIENTATION), SectionKey::Orientation),
        property("marginTop", ValueType::Length(super::spec::SIGNED_POINTS), SectionKey::Top),
        property("marginBottom", ValueType::Length(super::spec::SIGNED_POINTS), SectionKey::Bottom),
        property("marginLeft", ValueType::Length(LengthSpec::EXTENT), SectionKey::Left),
        property("marginRight", ValueType::Length(LengthSpec::EXTENT), SectionKey::Right),
        property("marginHeader", ValueType::Length(LengthSpec::EXTENT), SectionKey::Header),
        property("marginFooter", ValueType::Length(LengthSpec::EXTENT), SectionKey::Footer),
        property("marginGutter", ValueType::Length(LengthSpec::EXTENT), SectionKey::Gutter),
        property("columns", ValueType::Int, SectionKey::Count),
        property("columnSpace", ValueType::Length(LengthSpec::EXTENT), SectionKey::Space),
        property("columns.separator", ValueType::Bool, SectionKey::Separator),
        property("columns.equalWidth", ValueType::Bool, SectionKey::EqualWidth),
    }
}

pub(super) fn value(section: &Descriptor, index: usize) -> Option<Value<'static>> {
    let emu = |value: litchi_docx::section::Emu| Value::Length(Length::from_emu(value.get()));
    Some(match SECTION_PROPS.get(index)?.name {
        "type" => Value::Token(section.start()?.to_xml()),
        "pageWidth" => emu(section.page_size()?.width?),
        "pageHeight" => emu(section.page_size()?.height?),
        "orientation" => Value::Token(section.page_size()?.orientation.to_xml()),
        "marginTop" => emu(section.margins()?.top?),
        "marginBottom" => emu(section.margins()?.bottom?),
        "marginLeft" => emu(section.margins()?.left?),
        "marginRight" => emu(section.margins()?.right?),
        "marginHeader" => emu(section.margins()?.header?),
        "marginFooter" => emu(section.margins()?.footer?),
        "marginGutter" => emu(section.margins()?.gutter?),
        "columns" => Value::Int(i64::from(section.columns_ref()?.count)),
        "columnSpace" => emu(section.columns_ref()?.space?),
        "columns.separator" => Value::Bool(section.columns_ref()?.separator),
        "columns.equalWidth" => Value::Bool(section.columns_ref()?.equal_width),
        _ => return None,
    })
}

struct Layout {
    size: Option<litchi_docx::section::PageSize>,
    margins: Option<litchi_docx::section::Margins>,
    columns: Option<litchi_docx::section::Columns>,
    start: Option<litchi_docx::section::Start>,
    reorient: bool,
    width_set: bool,
    height_set: bool,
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
        }
    }

    fn apply(&mut self, key: SectionKey, val: Option<crate::value::Scalar<'_>>) -> Result<()> {
        use crate::value::Scalar;
        use SectionKey as K;
        use litchi_docx::section::{Emu, Orientation, Start};
        let invalid =
            || crate::Error::new(crate::Code::InvalidValue, "invalid section property value");
        let length = || match val {
            Some(Scalar::Length(value)) => {
                Ok(Some(Emu::from_twips(super::setters::twips(value)?.0)))
            },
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
            _ => return Err(invalid()),
        }
        Ok(())
    }
}

impl Docx {
    pub(super) fn set_sections(
        &self,
        editor: super::DocxEditor,
        nodes: &[super::Node<'_>],
        props: &crate::props::Props<'_>,
        budget: usize,
    ) -> Result<super::write::Commit> {
        use super::{marks::MarkValue, node::Value as V};
        use litchi_docx::section::Selector;

        let mut selectors = Vec::with_capacity(nodes.len());
        for node in nodes {
            let selector = match &node.value {
                V::Section(_) => Selector::body_final(),
                V::Mark(mark) => match mark.as_ref() {
                    MarkValue::Section(_, index) => Selector::from(*index),
                    _ => return Err(super::element::refusal("expected a section")),
                },
                _ => return Err(super::element::refusal("expected a section")),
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
                    &selectors,
                    props,
                    budget,
                )
            },
        )
    }
}

fn rewrite_sections(
    before: &std::sync::Arc<Vec<u8>>,
    limits: &litchi_docx::section::Limits,
    document: &litchi_docx::document::Snapshot,
    selectors: &[litchi_docx::section::Selector],
    props: &crate::props::Props<'_>,
    budget: usize,
) -> Result<std::sync::Arc<Vec<u8>>> {
    use litchi_docx::section::layout;
    let snapshot = layout::Snapshot::from_document(document, limits)?;
    let mut replacements = Vec::new();
    let mut expected = Vec::new();
    let mut seen = std::collections::BTreeSet::new();
    for &selector in selectors {
        let section = snapshot
            .section(selector)
            .ok_or_else(|| super::element::refusal("section is missing"))?;
        if !seen.insert(section.position().get()) {
            continue;
        }
        let implicit = section.ownership() == litchi_docx::section::Ownership::Implicit;
        let mut tree = if implicit {
            let namespace = document.word_namespace();
            let xml = format!(
                r#"<w:document xmlns:w="{namespace}"><w:body><w:sectPr xmlns:w="{namespace}"/></w:body></w:document>"#
            );
            layout::raw::Tree::from_xml_at(xml.into_bytes(), 0, limits)?
        } else {
            snapshot.raw_tree_at(selector, limits)?
        };
        let mut changed = Layout::of(section);
        for (key, input) in props.iter() {
            SECTION_REGISTRY
                .resolve(key.as_str())
                .and_then(|(_, entry)| {
                    entry.prepare(crate::registry::Operation::Set, input, |key, val| {
                        changed.apply(key, val)
                    })
                })
                .map_err(|error| {
                    error
                        .with_property_wire(key.as_str().to_owned())
                        .with_format(litchi_core::FileFormat::Docx)
                })?;
        }
        let Layout {
            mut size,
            mut margins,
            columns,
            start,
            reorient,
            width_set,
            height_set,
        } = changed;
        // Word and LibreOffice lay a page out by its width and height;
        // the orientation attribute alone does not turn the page.
        if reorient
            && !(width_set && height_set)
            && let Some(page) = size.as_mut()
        {
            let preceding = &snapshot.inventory().sections()[..section.position().get()];
            let old = section.page_size().unwrap_or_default();
            let mut oriented = litchi_docx::section::PageSize {
                orientation: page.orientation,
                ..old
            };
            orient_page(&mut oriented, old.orientation, preceding);
            if !width_set {
                page.width = oriented.width;
            }
            if !height_set {
                page.height = oriented.height;
            }
        }
        if margins != section.margins()
            && let Some(local) = margins.as_mut()
        {
            complete_margins(
                local,
                &snapshot.inventory().sections()[..section.position().get()],
            );
        }
        // The native tree has already decoded the source. These setters
        // validate the requested geometry before they mutate their snapshot.
        let invalid_layout = |error, keys: &[&str]| match error {
            litchi_docx::Error::InvalidFormat(reason) => {
                let mut error = crate::Error::new(crate::Code::InvalidValue, reason)
                    .with_format(litchi_core::FileFormat::Docx);
                if let Some((key, _)) = props.iter().find(|(key, _)| keys.contains(&key.as_str())) {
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
        if let Some(replacement) = tree.section_fragment()? {
            if implicit {
                let end = document.body_content_end();
                if !before
                    .get(end..)
                    .is_some_and(|tail| tail.starts_with(b"</"))
                {
                    return Err(super::element::refusal(
                        "the implicit section has no body end tag",
                    ));
                }
                replacements.push((end..end, replacement.1));
            } else {
                replacements.push(replacement);
            }
            expected.push((selector, size, margins, columns, start));
        }
    }
    if replacements.is_empty() {
        return Ok(before.clone());
    }
    let xml = super::main_part::splice(before, replacements, budget)?;
    let inventory = Inventory::parse(&xml, limits)?;
    for (selector, size, margins, columns, start) in expected {
        if !inventory.section(selector).is_some_and(|s| {
            s.page_size() == size
                && s.margins() == margins
                && s.columns_ref() == columns.as_ref()
                && s.start() == start
        }) {
            return Err(super::element::refusal(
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
) {
    use litchi_docx::section::{Emu, Orientation};
    if page.orientation == old && page.width.is_some() && page.height.is_some() {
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
