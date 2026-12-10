//! Main-story revision and drawing metadata. Embedded payloads stay deferred.

use super::{
    Docx, Kind,
    marks::{MarkValue, source_or},
    node::Value,
};
use crate::Result;
use crate::node::{Value as NodeValue, spec::PropSpec};
use crate::value::{Length, LengthSpec, ValueType};
use litchi_docx::{
    RunContent, drawing,
    revision::{Revision, RevisionType},
};
use std::borrow::Cow;
use std::sync::Arc;

static REVIEW_ACTION: crate::value::Tokens =
    crate::value::Tokens::new("revision action", &["accept", "reject"], &[]);
crate::registry::registry! {
    pub(super) REVISION_PROPS, REVISION_REGISTRY: () {
        crate::registry::Entry::read(PropSpec::new("type", ValueType::Text)),
        crate::registry::Entry::read(PropSpec::new("author", ValueType::Text)),
        crate::registry::Entry::read(PropSpec::new("date", ValueType::Text)),
        crate::registry::Entry::read(PropSpec::new("id", ValueType::Int)),
        crate::registry::Entry::read(PropSpec::new("text", ValueType::Text)),
        {
            let mut spec = PropSpec::new("action", ValueType::Token(&REVIEW_ACTION));
            spec.access.get = false;
            crate::registry::Entry {spec, access:crate::registry::Access::Set(()), constraint:crate::registry::Constraint::None, clear:false}
        },
    }
}
pub(super) const SHAPE_PROPS: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("alt", ValueType::Text),
    PropSpec::new("geometry", ValueType::Text),
    PropSpec::new("width", ValueType::Length(LengthSpec::EXTENT)),
    PropSpec::new("height", ValueType::Length(LengthSpec::EXTENT)),
    PropSpec::new("anchor", ValueType::Bool),
    PropSpec::new("wrap", ValueType::Text),
    PropSpec::new("hPosition", ValueType::Length(super::spec::SIGNED_POINTS)),
    PropSpec::new("vPosition", ValueType::Length(super::spec::SIGNED_POINTS)),
    PropSpec::new("anchor.x", ValueType::Length(super::spec::SIGNED_POINTS)),
    PropSpec::new("anchor.y", ValueType::Length(super::spec::SIGNED_POINTS)),
    PropSpec::new("hRelative", ValueType::Text),
    PropSpec::new("vRelative", ValueType::Text),
    PropSpec::new("hAlign", ValueType::Text),
    PropSpec::new("vAlign", ValueType::Text),
    PropSpec::new("behindText", ValueType::Bool),
    PropSpec::new("relativeHeight", ValueType::Int),
];
pub(super) const OLE_PROPS: &[PropSpec] = &[
    PropSpec::new("objectType", ValueType::Text),
    PropSpec::new("display", ValueType::Text),
    PropSpec::new("progId", ValueType::Text),
    PropSpec::new("relId", ValueType::Text),
];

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

pub(super) fn items(docx: &Docx, parent: &Value, kind: Kind) -> Result<Vec<MarkValue>> {
    Ok(match (parent, kind) {
        (Value::Document, Kind::Section) => {
            let sections = super::section::inventory(docx)?;
            (0..sections.sections().len())
                .map(|i| MarkValue::Section(sections.clone(), i))
                .collect()
        },
        (Value::Document, Kind::Revision) => {
            let cache = &docx.parts().revisions;
            let all = if let Some(all) = cache.get() {
                all
            } else {
                let loaded = source_or(
                    docx,
                    |p| p.document()?.revisions(),
                    |p| p.document()?.revisions(),
                )?;
                cache.get_or_init(|| loaded.into_iter().map(Arc::new).collect())
            };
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
        (Value::Paragraph { paragraph, .. }, Kind::Ole) => {
            let mut objects = Vec::new();
            for run in paragraph.addressable_runs()? {
                for part in run.contents()? {
                    if let RunContent::EmbeddedObject(object) = part
                        && (object.ole_r_id().is_some() || object.prog_id().is_some())
                    {
                        objects.push(MarkValue::Ole(*object));
                    }
                }
            }
            objects
        },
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
            _ => None,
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
        MarkValue::Ole(object) => match OLE_PROPS.get(index)?.name {
            "objectType" => Some(text("ole")),
            "progId" => object.prog_id().map(text),
            "relId" => object.ole_r_id().map(text),
            "display" => Some(text(
                if object
                    .draw_aspect()
                    .is_some_and(|s| s.eq_ignore_ascii_case("icon"))
                {
                    "icon"
                } else {
                    "content"
                },
            )),
            _ => None,
        },
        MarkValue::Section(sections, pos) => super::section::value(sections.section(*pos)?, index),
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
        "anchor" => Some(NodeValue::Bool(position.is_some())),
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
        "behindText" => position?.behind_text.map(NodeValue::Bool),
        _ => None,
    }
}
