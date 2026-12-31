//! An object belongs to the paragraph or text box containing its field begin. The
//! separator identifies the storage and the result identifies the preview.

use super::node::{Item, Node};
use super::spec::Kind;
use super::{DocSource, objects};
use crate::Result;
use crate::extract::{Content, damaged};
use crate::node::{Value, spec::PropSpec};
use crate::value::{Length, LengthSpec, ValueType};
use litchi_core::Position;
use litchi_doc::{
    FieldStory, FieldType, Paragraph, body_text::Story, embedded_object::Description,
};
use std::sync::Arc;

pub(super) static PROPS: &[PropSpec] = &[
    PropSpec::new("objectType", ValueType::Text),
    PropSpec::new("progId", ValueType::Text),
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("linked", ValueType::Bool),
    PropSpec::new("display", ValueType::Text),
    PropSpec::new("width", ValueType::Length(LengthSpec::EXTENT)),
    PropSpec::new("height", ValueType::Length(LengthSpec::EXTENT)),
    PropSpec::new("fileSize", ValueType::Int),
];

#[derive(Debug)]
pub(crate) struct Object {
    pub(super) story: FieldStory,
    pub(super) start: u32,
    end: u32,
    pub(super) id: Option<u32>,
    pub(super) program: Option<String>,
    extent: Option<(i32, i32)>,
    description: Description,
}

impl Object {
    #[cold]
    pub(super) fn tracked_removal(&self, doc: &super::Doc) -> crate::Error {
        use litchi_doc::tracked_revision::RevisionKind;
        let revisions = match doc.parsed().tracked_revisions() {
            Ok(revisions) => revisions,
            Err(error) => return error.into(),
        };
        for (index, revision) in revisions.iter().enumerate() {
            if revision.start_cp > self.end || revision.end_cp <= self.start {
                continue;
            }
            let kind = match revision.kind {
                RevisionKind::Insertion => "insertion",
                RevisionKind::Deletion => "deletion",
                RevisionKind::MoveFrom | RevisionKind::MoveTo => "move",
                _ => continue,
            };
            return crate::Error::new(
                crate::Code::UnsupportedCapability,
                format!("the DOC object overlaps tracked {kind} /revision[{}]. Accept or reject the change in Word before removing the object", index + 1),
            ).with_format(litchi_core::FileFormat::Doc);
        }
        crate::Error::new(
            crate::Code::UnsupportedCapability,
            "accept or reject the tracked changes on this DOC object in Word before removing it",
        )
        .with_format(litchi_core::FileFormat::Doc)
    }

    pub(super) fn value(&self, index: usize) -> Option<Value<'_>> {
        let info = &self.description;
        Some(match index {
            0 => Value::Text("ole".into()),
            1 => Value::Text(self.program.as_deref()?.into()),
            2 => Value::Text(info.name.as_deref()?.into()),
            3 => Value::Bool(info.linked),
            4 => Value::Text(if info.icon? { "icon" } else { "content" }.into()),
            5 => Value::Length(Length::from_twips(self.extent?.0)),
            6 => Value::Length(Length::from_twips(self.extent?.1)),
            7 if !info.linked => Value::Int(i64::try_from(info.payload_size?).ok()?),
            _ => return None,
        })
    }

    pub(super) fn content(&self, node: &Node<'_>) -> Result<Option<Content>> {
        Ok(self.compound(node)?.map(|bytes| Content::new(bytes, None)))
    }

    pub(super) fn compound(&self, node: &Node<'_>) -> Result<Option<Vec<u8>>> {
        let (false, Some(id), DocSource::Retained(package)) =
            (self.description.linked, self.id, &node.doc.0.source)
        else {
            return Ok(None);
        };
        let bytes = package.object_compound(id).map_err(damaged)?;
        Ok(Some(bytes))
    }
}

fn fields<'a>(parent: &Node<'a>, p: &Paragraph) -> Result<(u32, &'a [litchi_doc::Field])> {
    let reader = parent.doc.parsed();
    let (Some(table), Some(range)) = (reader.fields_table(), p.cp_range()) else {
        return Ok((0, &[]));
    };
    if !p.text()?.contains('\x13') {
        return Ok((0, &[]));
    }
    let (story, field_story) = match parent.top_kind() {
        Some(Kind::Body) if parent.kind == Kind::TextBox => (Story::Textbox, FieldStory::Textbox),
        Some(Kind::Body) => (Story::Main, FieldStory::Main),
        Some(Kind::Header | Kind::Footer) if parent.kind == Kind::TextBox => {
            (Story::HeaderTextbox, FieldStory::HeaderTextbox)
        },
        Some(Kind::Header | Kind::Footer) => (Story::Header, FieldStory::Header),
        Some(Kind::Footnote) => (Story::Footnote, FieldStory::Footnote),
        Some(Kind::Endnote) => (Story::Endnote, FieldStory::Endnote),
        Some(Kind::Comments) => (Story::Comment, FieldStory::Comment),
        _ => return Ok((0, &[])),
    };
    let Some(origin) = reader.story_range(story)?.map(|r| r.start()) else {
        return Ok((0, &[]));
    };
    let fields = table.fields(field_story);
    let first = fields.partition_point(|f| f.start_cp < range.start().saturating_sub(origin));
    let end = fields.partition_point(|f| f.start_cp < range.end().saturating_sub(origin));
    Ok((origin, &fields[first..end]))
}

fn is_object(field: &&litchi_doc::Field) -> bool {
    matches!(
        field.field_type,
        FieldType::EmbeddedObject | FieldType::Link
    )
}

// Word uses the separator's low bit for this occurrence. Only 0xff
// leaves the choice to the storage's ObjInfo.
fn icon(reader: &litchi_doc::Document, field: &litchi_doc::Field) -> Option<bool> {
    use litchi_doc::parts::fields::FieldMarkerValue;
    let cp = field.separator_cp?;
    let markers = reader.fields_table()?.story(field.story)?.markers();
    let index = markers.binary_search_by_key(&cp, |m| m.position).ok()?;
    match markers[index].descriptor.value {
        FieldMarkerValue::Separator { ignored } if ignored != 0xff => Some(ignored & 1 != 0),
        _ => None,
    }
}

pub(super) fn count(parent: &Node<'_>, p: &Paragraph) -> Result<usize> {
    Ok(fields(parent, p)?.1.iter().filter(is_object).count())
}

pub(super) fn text_box_count(parent: &Node<'_>) -> usize {
    let reader = parent.doc.parsed();
    let Item::TextBox(b) = &parent.item else {
        return 0;
    };
    let fields = if let Some(pos) = b.header {
        reader.header_text_box_fields(pos)
    } else if let Some(pos) = parent.own_position() {
        reader.text_box_fields(pos)
    } else {
        return 0;
    };
    fields.iter().filter(is_object).count()
}

pub(super) fn text_box_nodes<'f>(parent: &Node<'f>) -> Result<Vec<Node<'f>>> {
    let mut nodes = Vec::new();
    if let Some(pos) = parent.own_position()
        && text_box_count(parent) != 0
    {
        let reader = parent.doc.parsed();
        let paragraphs = match &parent.item {
            Item::TextBox(b) if let Some(i) = b.header => reader.header_text_box_paragraphs(i)?,
            _ => reader.text_box_paragraphs(pos)?,
        };
        for p in paragraphs {
            append(parent, &p, &mut nodes)?;
        }
    }
    Ok(nodes)
}

pub(super) fn nodes<'f>(parent: &Node<'f>, p: &Paragraph) -> Result<Vec<Node<'f>>> {
    let mut nodes = Vec::new();
    append(parent, p, &mut nodes)?;
    Ok(nodes)
}

fn append<'f>(parent: &Node<'f>, p: &Paragraph, nodes: &mut Vec<Node<'f>>) -> Result<()> {
    let (origin, fields) = fields(parent, p)?;
    let reader = parent.doc.parsed();
    let runs = p.iter_runs().as_slice();
    let run_at = |cp| {
        let i = runs.partition_point(|r| r.cp_range().is_some_and(|range| range.end() <= cp));
        runs.get(i)
            .filter(|r| r.cp_range().is_some_and(|range| range.contains(cp)))
    };
    for field in fields.iter().filter(is_object) {
        let separator = field.separator_cp.map(|cp| origin + cp);
        let id = separator
            .and_then(run_at)
            .filter(|r| r.is_ole_object() || r.properties().is_obj)
            .and_then(|r| r.properties().pic_offset);
        let mut description = match (&parent.doc.0.source, id) {
            (DocSource::Retained(package), Some(id)) => package.object_description(id)?,
            _ => Description::default(),
        };
        description.linked |= field.field_type == FieldType::Link;
        description.icon = icon(reader, field).or(description.icon);
        let extent = separator
            .filter(|cp| cp + 1 < origin + field.end_cp)
            .and_then(|cp| run_at(cp + 1))
            .and_then(litchi_doc::Run::image)
            .and_then(|image| objects::inline_extent(reader, image));
        let program = reader
            .field_text(field)?
            .instruction
            .split_whitespace()
            .nth(1)
            .filter(|value| !value.starts_with('\\'))
            .map(|value| value.trim_matches('"').to_owned());
        let object = Object {
            story: field.story,
            start: field.start_cp,
            end: field.end_cp,
            id,
            program,
            extent,
            description,
        };
        nodes.push(parent.child(
            Kind::Ole,
            Item::Ole(Arc::new(object)),
            Position::new(nodes.len()),
        ));
    }
    Ok(())
}
