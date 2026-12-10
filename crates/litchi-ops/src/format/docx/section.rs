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
        constraint: crate::registry::Constraint::None,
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

impl Docx {
    pub(super) fn set_sections(
        &self,
        editor: super::DocxEditor,
        nodes: &[super::Node<'_>],
        props: &crate::props::Props<'_>,
        budget: usize,
    ) -> Result<super::write::Commit> {
        use super::{marks::MarkValue, node::Value as V};
        use litchi_docx::section::{Selector, layout};
        use std::sync::Arc;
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
        self.change_main(editor, budget, selectors.len(), |before, limits, _| {
            let mut xml = Arc::clone(before);
            for selector in selectors {
                let limits = limits.sections_value();
                let snapshot = layout::Snapshot::from_shared(Arc::clone(&xml), limits)?;
                let mut tree = snapshot.raw_tree_at(selector, limits)?;
                let section = snapshot
                    .section(selector)
                    .ok_or_else(|| super::element::refusal("section is missing"))?;
                let mut size = section.page_size().unwrap_or_default();
                let mut margins = section.margins().unwrap_or_default();
                let mut columns = section.columns().unwrap_or_default();
                let mut start = section.start();
                for (key, input) in props.iter() {
                    let result = SECTION_REGISTRY
                        .resolve(key.as_str())
                        .and_then(|(_, entry)| {
                            entry.prepare(crate::registry::Operation::Set, input, |key, val| {
                                use crate::value::Scalar;
                                use SectionKey as K;
                                use litchi_docx::section::{Emu, Orientation, Start};
                                let invalid = || {
                                    crate::Error::new(
                                        crate::Code::InvalidValue,
                                        "invalid section property value",
                                    )
                                };
                                let length = || match val {
                                    Some(Scalar::Length(value)) => {
                                        Ok(Some(Emu::from_twips(super::setters::twips(value)?.0)))
                                    },
                                    _ => Err(invalid()),
                                };
                                match (key, val) {
                                    (K::Start, Some(Scalar::Token(v))) => {
                                        start = Some(Start::from_xml(v).ok_or_else(invalid)?)
                                    },
                                    (K::Orientation, Some(Scalar::Token(v))) => {
                                        size.orientation =
                                            Orientation::from_xml(v).ok_or_else(invalid)?
                                    },
                                    (K::Width, _) => size.width = length()?,
                                    (K::Height, _) => size.height = length()?,
                                    (K::Top, _) => margins.top = length()?,
                                    (K::Bottom, _) => margins.bottom = length()?,
                                    (K::Left, _) => margins.left = length()?,
                                    (K::Right, _) => margins.right = length()?,
                                    (K::Footer, _) => margins.footer = length()?,
                                    (K::Header, _) => margins.header = length()?,
                                    (K::Gutter, _) => margins.gutter = length()?,
                                    (K::Space, _) => columns.space = length()?,
                                    (K::Count, Some(Scalar::Int(v))) => {
                                        columns.count = u16::try_from(v).map_err(|_| invalid())?
                                    },
                                    (K::Separator, Some(Scalar::Bool(v))) => columns.separator = v,
                                    (K::EqualWidth, Some(Scalar::Bool(v))) => {
                                        columns.equal_width = v
                                    },
                                    _ => return Err(invalid()),
                                }
                                Ok(())
                            })
                        });
                    result.map_err(|error| {
                        error
                            .with_property_wire(key.as_str().to_owned())
                            .with_format(litchi_core::FileFormat::Docx)
                    })?;
                }
                if section.page_size().unwrap_or_default() != size {
                    tree.set_page_size(Some(size))?;
                }
                if section.margins().unwrap_or_default() != margins {
                    tree.set_margins(Some(margins))?;
                }
                if section.columns_ref().cloned().unwrap_or_default() != columns {
                    tree.set_columns(Some(columns))?;
                }
                if section.start() != start {
                    tree.set_start(start)?;
                }
                xml = tree.shared_xml()?;
            }
            Ok(xml)
        })
    }
}
