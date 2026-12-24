//! Consecutive inserts share one source index and one checked publication.

use super::{
    Commit, NewNode, Node, Path, PathArg, Placement, Position, Predicate, Rtf, SemanticLimits,
    Step, bound, coalesce, native_edit, publish_format, update,
};
use crate::{Code, ElementKind as K, Error, Result, transaction::LimitKind};
use litchi_core::FileFormat;
use litchi_rtf::edit::{InlineChange, InlineObject};

mod bookmark;
mod field;

fn is_picture(node: &NewNode<'_>) -> bool {
    ["picture", "image", "img"]
        .iter()
        .any(|s| node.kind_name().eq_ignore_ascii_case(s))
}

pub(super) fn accepts(node: &NewNode<'_>) -> bool {
    matches!(node.kind(), Some(K::Field | K::Hyperlink)) || is_picture(node)
}

pub(super) fn target(parent: &PathArg<'_>, node: &NewNode<'_>) -> Option<usize> {
    if accepts(node)
        && !parent.raw
        && matches!(node.placement(), None | Some(Placement::End))
        && let Some(coalesce::Target::Paragraph(p)) = coalesce::direct_target(parent.path())
    {
        return Some(p.get());
    }
    None
}

pub(super) fn add(
    file: &Rtf,
    parent: Node<'_>,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    let p = parent
        .body_paragraph()
        .and(parent.paragraph_position())
        .filter(|_| {
            parent.element_kind() == super::super::Kind::Paragraph
                && matches!(node.placement(), None | Some(Placement::End))
        })
        .ok_or_else(|| {
            Error::new(
                Code::UnsupportedCapability,
                "append RTF objects at the end of a body paragraph",
            )
            .with_format(FileFormat::Rtf)
        })?;
    if node.kind() == Some(K::Bookmark) {
        return bookmark::add(file, p.get(), node.props(), limits);
    }
    let mut batch = Objects::new(file);
    let path = batch.push(p.get(), node, limits)?;
    Ok((batch.commit(file, limits, None)?, path))
}

pub(super) struct Objects {
    // Paragraph-local picture and hyperlink counts and document field count.
    counts: Vec<[usize; 3]>,
    added_fields: usize,
    bytes: usize,
    items: Vec<(usize, InlineObject)>,
}

impl Objects {
    pub(super) fn new(file: &Rtf) -> Self {
        let package = &file.0.package;
        let mut pictures = package.inline_pictures_from(0, 0).peekable();
        let mut fields = super::super::parts::fields(file, false)
            .map(|i| &package.fields()[i])
            .peekable();
        let mut total = 0;
        let mut counts = Vec::new();
        for p in package.body().paragraphs() {
            let range = p.text_range();
            let mut count = [0; 3];
            while let Some((_, at)) = pictures.next_if(|(_, at)| *at <= range.end) {
                count[0] += usize::from(at >= range.start);
            }
            while let Some(field) = fields.next_if(|field| field.position <= range.end) {
                total += 1;
                count[1] += usize::from(
                    field.owner == litchi_rtf::FieldOwner::Body
                        && field.position >= range.start
                        && field.field_type == litchi_rtf::field::FieldType::Hyperlink,
                );
            }
            count[2] = total;
            counts.push(count);
        }
        Self {
            counts,
            added_fields: 0,
            bytes: 0,
            items: Vec::new(),
        }
    }

    pub(super) fn ordered(&self, p: usize) -> bool {
        self.items.last().is_none_or(|(prev, _)| *prev <= p)
    }

    pub(super) fn push(
        &mut self,
        p: usize,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<Path<'static>> {
        let count = self.counts.get_mut(p).ok_or_else(|| {
            Error::new(Code::PathNotFound, "the RTF body paragraph does not exist")
                .with_format(FileFormat::Rtf)
        })?;
        let picture = is_picture(node);
        let (object, is_link) = if picture {
            (
                super::picture::create(node.props(), limits.max_staged_bytes())?,
                false,
            )
        } else {
            field::create(node)?
        };
        let bytes = self
            .bytes
            .saturating_add(object.encoded_len())
            .saturating_add(size_of::<InlineObject>());
        bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        self.bytes = bytes;
        let path = if picture || node.kind() == Some(K::Hyperlink) {
            let name = if picture { "picture" } else { "hyperlink" };
            let i = count[usize::from(!picture)];
            Path::from_steps([
                Step::new("body"),
                Step::new("p").with(Predicate::Index(Position::new(p))),
                Step::new(name).with(Predicate::Index(Position::new(i))),
            ])
        } else {
            Path::from_steps([Step::new("field").with(Predicate::Index(Position::new(
                count[2] + self.added_fields,
            )))])
        };
        count[0] += usize::from(picture);
        count[1] += usize::from(is_link);
        self.added_fields += usize::from(!picture);
        self.items.push((p, object));
        Ok(path)
    }

    pub(super) fn commit(
        self,
        file: &Rtf,
        limits: &SemanticLimits,
        first: Option<usize>,
    ) -> Result<Commit> {
        let native = native_edit(file, limits)?
            .commit_inline(InlineChange::Append(self.items))
            .map_err(|e| {
                if let litchi_rtf::edit::Error::Update { index, source } = e {
                    let error = Error::from(*source);
                    if let Some(start) = first {
                        return error.with_item(start + index);
                    }
                    return error;
                }
                Error::from(e)
            })?;
        publish_format(file, native, limits)
    }
}
