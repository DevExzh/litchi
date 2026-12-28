//! Main-story revision and drawing metadata. Embedded payloads stay deferred.

use super::{
    Docx, Kind,
    marks::{MarkValue, source_or},
    node::Value,
};
use crate::Result;
use crate::node::{Value as NodeValue, spec::PropSpec};
use crate::value::{Length, ValueType};
use litchi_docx::{
    drawing,
    revision::{Revision, RevisionType},
};
use std::borrow::Cow;
use std::sync::Arc;

static REVIEW_ACTION: crate::value::Tokens =
    crate::value::Tokens::new("revision action", &["accept", "reject"], &[]);
const fn read(name: &'static str, ty: ValueType) -> crate::registry::Entry<()> {
    crate::registry::Entry::read(PropSpec::new(name, ty))
}

crate::registry::registry! {
    pub(super) REVISION_PROPS, REVISION_REGISTRY: () {
        read("type", ValueType::Text),
        read("author", ValueType::Text),
        read("date", ValueType::Text),
        read("id", ValueType::Int),
        read("text", ValueType::Text),
        read("nativePath", ValueType::Text),
        read("revision.beforeLost", ValueType::Bool),
        read("paraMarkDel.author", ValueType::Text),
        read("paraMarkDel.date", ValueType::Text),
        read("paraMarkDel.id", ValueType::Int),
        read("paraMarkIns.author", ValueType::Text),
        read("paraMarkIns.date", ValueType::Text),
        read("paraMarkIns.id", ValueType::Int),
        read("sectPrChange.author", ValueType::Text),
        read("sectPrChange.date", ValueType::Text),
        read("sectPrChange.id", ValueType::Text),
        read("tblPrChange.author", ValueType::Text),
        read("tblPrChange.date", ValueType::Text),
        read("tblPrChange.id", ValueType::Text),
        read("tcPrChange.author", ValueType::Text),
        read("tcPrChange.date", ValueType::Text),
        read("tcPrChange.id", ValueType::Text),
        read("trPrChange.author", ValueType::Text),
        read("trPrChange.date", ValueType::Text),
        read("trPrChange.id", ValueType::Text),
        {
            let mut spec = PropSpec::new("action", ValueType::Token(&REVIEW_ACTION));
            spec.access.get = false;
            crate::registry::Entry {spec, access:crate::registry::Access::Set(()), constraint:crate::registry::Constraint::None, clear:false}
        },
    }
}
pub(super) use super::shape::SHAPE_PROPS;

pub(super) fn revision_type(rev: &Revision) -> &'static str {
    use RevisionType as R;
    match rev.revision_type() {
        R::Insert | R::ParagraphMarkInsert | R::RowInsert | R::CellInsert | R::NumberingInsert => {
            "ins"
        },
        R::Delete | R::ParagraphMarkDelete | R::RowDelete | R::CellDelete => "del",
        R::MoveFrom | R::ParagraphMarkMoveFrom => "moveFrom",
        R::MoveTo | R::ParagraphMarkMoveTo => "moveTo",
        R::Unknown => "unknown",
        _ => "format",
    }
}

pub(super) fn matches_identity(rev: &Revision, key: &str, value: &str) -> bool {
    if key.eq_ignore_ascii_case("id") {
        rev.id() == value
    } else if key.eq_ignore_ascii_case("type") {
        revision_type(rev).eq_ignore_ascii_case(value)
    } else {
        key.eq_ignore_ascii_case("author") && rev.author() == Some(value)
    }
}

pub(super) fn revisions(docx: &Docx) -> Result<&[Arc<Revision>]> {
    let cache = &docx.parts().revisions;
    if let Some(all) = cache.get() {
        docx.owner().check_source()?;
        return Ok(all);
    }
    let loaded = source_or(
        docx,
        |p| p.document()?.revisions(),
        |p| p.document()?.revisions(),
    )?;
    Ok(cache.get_or_init(|| {
        loaded
            .into_iter()
            .filter(|r| !r.is_historical())
            .map(Arc::new)
            .collect()
    }))
}

pub(super) fn items(docx: &Docx, parent: &Value, kind: Kind) -> Result<Vec<MarkValue>> {
    Ok(match (parent, kind) {
        (Value::Document, Kind::Section) => {
            let sections = super::section::inventory(docx)?;
            // The block iterator already yields the body-final sectPr on its
            // historical path. The document axis supplies the other boundaries.
            sections
                .sections()
                .iter()
                .filter(|s| s.ownership() != litchi_docx::section::Ownership::BodyFinal)
                .map(|s| MarkValue::Section(sections.clone(), s.position().get()))
                .collect()
        },
        (Value::Document, Kind::Revision) => {
            let all = revisions(docx)?;
            all.iter()
                .map(|rev| MarkValue::Revision(Arc::clone(rev)))
                .collect()
        },
        (Value::Paragraph { paragraph, .. }, Kind::Shape) => paragraph
            .drawing_objects()?
            .into_iter()
            .filter(|object| {
                !object.is_inline()
                    && matches!(object.kind(), drawing::Kind::Shape | drawing::Kind::TextBox)
            })
            .map(MarkValue::Shape)
            .collect(),
        (Value::Paragraph { paragraph, .. }, Kind::Ole) => paragraph
            .embedded_objects()?
            .into_iter()
            .map(MarkValue::Ole)
            .collect(),
        _ => Vec::new(),
    })
}

pub(super) fn value(mark: &MarkValue, index: usize) -> Option<NodeValue<'static>> {
    let text = |s: &str| NodeValue::Text(Cow::Owned(s.to_owned()));
    let length = |emu| NodeValue::Length(Length::from_emu(emu));
    match mark {
        MarkValue::Revision(rev) => match REVISION_PROPS.get(index)?.name {
            "type" => Some(text(revision_type(rev))),
            "author" => rev.author().map(text),
            "date" => rev.date().map(text),
            "text" => Some(text(rev.text())),
            "id" => rev.id().parse().ok().map(NodeValue::Int),
            "nativePath" => rev.native_path().map(text),
            "revision.beforeLost" => rev
                .has_previous_formatting()
                .then_some(NodeValue::Bool(true)),
            _ => {
                use super::spec::index_of;
                use RevisionType as R;
                // Each marker contributes an adjacent author, date and ID triple.
                let owner = match rev.revision_type() {
                    R::ParagraphMarkInsert => {
                        const { index_of(REVISION_PROPS, "paraMarkIns.author") }
                    },
                    R::ParagraphMarkDelete => {
                        const { index_of(REVISION_PROPS, "paraMarkDel.author") }
                    },
                    R::SectionPropertiesChange => {
                        const { index_of(REVISION_PROPS, "sectPrChange.author") }
                    },
                    R::TablePropertiesChange => {
                        const { index_of(REVISION_PROPS, "tblPrChange.author") }
                    },
                    R::RowPropertiesChange => {
                        const { index_of(REVISION_PROPS, "trPrChange.author") }
                    },
                    R::CellPropertiesChange => {
                        const { index_of(REVISION_PROPS, "tcPrChange.author") }
                    },
                    _ => return None,
                };
                match index.checked_sub(owner)? {
                    0 => rev.author().map(text),
                    1 => rev.date().map(text),
                    2 if matches!(REVISION_PROPS[index].ty, ValueType::Int) => {
                        rev.id().parse().ok().map(NodeValue::Int)
                    },
                    2 => Some(text(rev.id())),
                    _ => None,
                }
            },
        },
        MarkValue::Shape(shape) => match SHAPE_PROPS.get(index)?.name {
            "name" => Some(text(shape.name())),
            "alt" => Some(text(shape.description())),
            "geometry" => shape
                .preset()
                .map(|p| text(p.token()))
                .or_else(|| shape.unknown_preset().map(text)),
            "width" => Some(length(shape.width_emu())),
            "height" => Some(length(shape.height_emu())),
            key => placement_value(shape.floating_position(), key),
        },
        _ => None,
    }
}

pub(super) fn placement_value(
    position: Option<&drawing::FloatingPosition>,
    key: &str,
) -> Option<NodeValue<'static>> {
    let text = |value: &str| NodeValue::Text(Cow::Owned(value.to_owned()));
    let length = |value| NodeValue::Length(Length::from_emu(value));
    match key {
        "floating" => Some(NodeValue::Bool(position.is_some())),
        "wrap" => position?.wrap.map(text),
        "hPosition" | "anchor.x" => position?.horizontal.offset.map(length),
        "vPosition" | "anchor.y" => position?.vertical.offset.map(length),
        "hRelative" => position?.horizontal.relative.as_deref().map(text),
        "vRelative" => position?.vertical.relative.as_deref().map(text),
        "hAlign" => position?.horizontal.alignment.as_deref().map(text),
        "vAlign" => position?.vertical.alignment.as_deref().map(text),
        "relativeHeight" => position?
            .relative_height
            .map(|v| NodeValue::Int(i64::from(v))),
        "behindText" | "behindDoc" => position?.behind_text.map(NodeValue::Bool),
        _ => None,
    }
}
