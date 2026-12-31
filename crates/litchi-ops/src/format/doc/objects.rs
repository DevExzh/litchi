//! Pictures, legacy form fields and tracked revisions in the DOC node tree.
use super::node::{Item, Node};
use super::spec::Kind;
use crate::error::Result;
use crate::node::Value;
use crate::value::Length;
use litchi_core::Position;
use litchi_doc::{DateTime, LegacyFormField, LegacyFormFieldKind, Revision};
use std::borrow::Cow;
use std::sync::Arc;

#[derive(Debug)]
pub(crate) struct Picture {
    pub(super) cp: u32,
    pub(super) image: litchi_doc::Image,
    /// `None` when the picture's payload cannot be read; the anchor is
    /// still listed so sibling addresses stay stable.
    extension: Option<&'static str>,
    pub(super) alt: Option<String>,
    pub(super) crop: [i32; 4],
    pub(super) extent: Option<(i32, i32)>,
    /// The object's program identifier when the picture is the cached
    /// preview in an `EMBED` or `LINK` field result.
    pub(super) prog_id: Option<String>,
}

/// The program identifier of the `EMBED` or `LINK` field whose result holds
/// `cp`, from its instruction (` EMBED Excel.Chart.8 `).
fn object_prog_id(objects: &[litchi_doc::FieldText], cp: u32) -> Option<String> {
    objects
        .iter()
        .filter(|field| {
            field
                .field
                .result_range()
                .is_some_and(|(start, end)| start <= cp && cp < end)
        })
        .max_by_key(|field| field.field.start_cp)
        .map(|field| {
            field
                .instruction
                .split_whitespace()
                .nth(1)
                .unwrap_or_default()
                .to_owned()
        })
}

pub(super) fn pictures<'f>(
    parent: &Node<'f>,
    paragraph: &litchi_doc::Paragraph,
) -> Result<Vec<Node<'f>>> {
    let doc = parent.doc.reader()?;
    let mut nodes = Vec::new();
    let mut objects: Option<Vec<litchi_doc::FieldText>> = None;
    for run in paragraph.runs()? {
        let Some(range) = run.cp_range() else {
            continue;
        };
        let text = run.text()?;
        if !text.contains(['\x01', '\x08']) {
            continue;
        }
        for (index, unit) in text.encode_utf16().enumerate() {
            let Some(cp) = u32::try_from(index)
                .ok()
                .and_then(|offset| range.start().checked_add(offset))
            else {
                continue;
            };
            let images = match unit {
                1 => run.image().copied().into_iter().collect(),
                8 => doc.floating_images_at(cp)?,
                _ => continue,
            };
            for image in images {
                // An anchor whose picture block cannot be decoded (for
                // example a drawn-object placeholder in a SHAPE field result)
                // reads without a payload instead of failing the query.
                let extension = doc.image_data(&image).ok().map(|file| file.extension());
                let (alt, crop) = match (image.drawing_shape_id(), doc.data_stream()) {
                    (None, Some(data)) => image.inline_attributes(data).unwrap_or_default(),
                    _ => (doc.image_description(&image).ok().flatten(), [0; 4]),
                };
                let extent = match image.drawing_shape_id() {
                    Some(id) => doc
                        .shape_positions()
                        .iter()
                        .find(|a| a.spa.shape_id == id && a.cp == cp)
                        .map(|a| (a.spa.width(), a.spa.height())),
                    None => doc
                        .data_stream()
                        .and_then(|data| {
                            litchi_doc::image::PictureFields::try_parse(
                                data,
                                image.pic_offset() as usize,
                            )
                        })
                        .map(|p| {
                            (
                                i32::from(p.dxa_goal) * i32::from(p.mx) / 1000,
                                i32::from(p.dya_goal) * i32::from(p.my) / 1000,
                            )
                        }),
                };
                let objects = match &mut objects {
                    Some(objects) => objects,
                    None => objects.insert(
                        super::marks::fields(parent.doc)?
                            .into_iter()
                            .filter(|field| {
                                matches!(
                                    field.field.field_type,
                                    litchi_doc::FieldType::EmbeddedObject
                                        | litchi_doc::FieldType::Link
                                )
                            })
                            .collect(),
                    ),
                };
                let prog_id = object_prog_id(objects, cp);
                let picture = Picture {
                    cp,
                    prog_id,
                    image,
                    extension,
                    alt,
                    crop,
                    extent,
                };
                nodes.push(parent.child(
                    Kind::Picture,
                    Item::Picture(Arc::new(picture)),
                    Position::new(nodes.len()),
                ));
            }
        }
    }
    Ok(nodes)
}

/// A thousandth of a percent is finer than one OfficeArt crop unit.
pub(crate) fn crop_text(crop: [i32; 4]) -> String {
    crop.map(|edge| {
        // Prefer hundredths when they round to the very same 16.16 edge.
        // For instance both 10% and 10.001% encode as 6554.
        let scaled = i64::from(edge) * 100_000;
        let n = (scaled + scaled.signum() * 32768) / 65536;
        let short = (n + n.signum() * 5) / 10 * 10;
        let exact = if (scaled - short * 65536).abs() < 50_000 {
            short
        } else {
            n
        };
        (exact as f64 / 1000.0).to_string()
    })
    .join(",")
}

pub(super) fn picture_value(pic: &Picture, index: usize) -> Option<Value<'_>> {
    match index {
        0 => pic.extent.map(|v| Value::Length(Length::from_twips(v.0))),
        1 => pic.extent.map(|v| Value::Length(Length::from_twips(v.1))),
        2 => pic.alt.as_deref().map(|s| Value::Text(Cow::Borrowed(s))),
        3 => pic.extension.map(|v| Value::Text(Cow::Borrowed(v))),
        4 => Some(Value::Bool(pic.image.drawing_shape_id().is_some())),
        5 => Some(Value::Int(i64::from(pic.cp))),
        8 if pic.crop != [0; 4] => Some(Value::Text(Cow::Owned(crop_text(pic.crop)))),
        7 => pic
            .prog_id
            .as_deref()
            .map(|s| Value::Text(Cow::Borrowed(s))),
        _ => None,
    }
}

pub(super) fn form_kind(field: &LegacyFormField) -> &'static str {
    match field.kind() {
        LegacyFormFieldKind::Text => "text",
        LegacyFormFieldKind::CheckBox => "checkbox",
        LegacyFormFieldKind::DropDown => "dropdown",
    }
}

pub(super) fn form_value(form: &LegacyFormField, index: usize) -> Option<Value<'_>> {
    use litchi_doc::parts::form_fields::CheckBoxState;
    match index {
        0 => Some(Value::Text(Cow::Borrowed(form_kind(form)))),
        1 => Some(Value::Text(Cow::Borrowed(form.form_data()?.name()))),
        2 => form.cached_result().map(|v| Value::Text(Cow::Borrowed(v))),
        3 => match form.form_data()?.checkbox_state()? {
            CheckBoxState::Checked => Some(Value::Bool(true)),
            CheckBoxState::Unchecked => Some(Value::Bool(false)),
            // `iRes` 25: the check box shows its default state (`wDef`).
            CheckBoxState::Undefined => form.form_data()?.is_checked_by_default().map(Value::Bool),
        },
        4 => Some(Value::Int(i64::from(form.field().start_cp))),
        5 => Some(Value::Int(i64::from(form.field().end_cp))),
        7 => Some(Value::Bool(form.form_data().is_some())),
        _ => None,
    }
}

pub(crate) fn date(time: DateTime) -> String {
    format!(
        "{:04}-{:02}-{:02}T{:02}:{:02}:00",
        time.year, time.month, time.day, time.hour, time.minute
    )
}

pub(super) fn revision_kind(revision: &Revision) -> &'static str {
    use litchi_doc::tracked_revision::RevisionKind as R;
    match revision.kind {
        R::Insertion => "ins",
        R::Deletion => "del",
        R::MoveFrom => "moveFrom",
        R::MoveTo => "moveTo",
        R::CharacterFormatting | R::ParagraphFormatting | R::TableRowFormatting => "format",
    }
}

pub(super) fn revision_value<'a>(
    doc: &'a super::Doc,
    revision: &'a Revision,
    index: usize,
) -> Option<Value<'a>> {
    match index {
        0 => Some(Value::Text(Cow::Borrowed(revision_kind(revision)))),
        1 => Some(Value::Text(Cow::Borrowed(&revision.author))),
        2 => revision
            .timestamp
            .map(|time| Value::Text(Cow::Owned(date(time)))),
        3 => Some(Value::Int(i64::from(revision.start_cp))),
        4 => Some(Value::Int(i64::from(revision.end_cp))),
        5 => revision.move_pair_id.map(|id| Value::Int(i64::from(id))),
        7 => Some(Value::Text(litchi_doc::parts::text::display_text_breaks(
            doc.parsed().revision_text(revision),
        ))),
        _ => None,
    }
}

pub(super) fn source(src: &str, maximum: usize) -> Result<Vec<u8>> {
    use base64::Engine as _;
    let bound = |observed| -> Result<()> {
        if observed > maximum {
            return Err(crate::transaction::Error::Limit {
                kind: crate::transaction::LimitKind::StagedBytes,
                maximum,
                observed,
            }
            .into());
        }
        Ok(())
    };
    if let Some(uri) = src.strip_prefix("data:") {
        let (_, payload) = uri
            .split_once(',')
            .filter(|(h, _)| h.ends_with(";base64"))
            .ok_or_else(|| {
                crate::Error::new(
                    crate::Code::InvalidValue,
                    "expected a base64 picture data URI",
                )
            })?;
        bound(
            (payload.len() / 4).saturating_mul(3).saturating_sub(
                payload
                    .bytes()
                    .rev()
                    .take(2)
                    .take_while(|b| *b == b'=')
                    .count(),
            ),
        )?;
        let data = base64::engine::general_purpose::STANDARD
            .decode(payload)
            .map_err(|_| {
                crate::Error::new(crate::Code::InvalidValue, "invalid base64 picture data")
            })?;
        bound(data.len())?;
        return Ok(data);
    }
    crate::format::picture_bytes(src, maximum, bound)
}

impl Node<'_> {
    /// Count markers in an omitted story or table, including nested
    /// cells, without reading picture payloads or decoding OfficeArt.
    pub(crate) fn inline_picture_count(&self) -> usize {
        if self.doc.parsed().data_stream().is_none_or(<[u8]>::is_empty) {
            return 0;
        }
        let count = |paragraphs: &[litchi_doc::Paragraph]| {
            paragraphs
                .iter()
                .flat_map(|p| p.iter_runs())
                .filter(|r| r.has_image())
                .map(|r| r.text().map_or(0, |s| s.matches('\u{1}').count()))
                .sum::<usize>()
        };
        match self.item() {
            Item::Story { story, .. } => count(story.paragraphs()),
            Item::Table(table) => {
                let mut n = 0;
                for row in table.iter_rows() {
                    if let Ok(cells) = row.cells() {
                        for cell in cells.iter() {
                            n += count(cell.paragraphs_including_nested());
                        }
                    }
                }
                n
            },
            _ => 0,
        }
    }

    pub(crate) fn content(&self) -> Result<Option<crate::extract::Content>> {
        use crate::extract::damaged;
        let Item::Picture(pic) = &self.item else {
            return Ok(None);
        };
        let file = self.doc.reader()?.image_data(&pic.image).map_err(damaged)?;
        Ok(Some(crate::extract::Content::legacy_picture(
            file.file_data().map_err(damaged)?.into_owned(),
            file.name(),
            file.extension(),
        )?))
    }
}
