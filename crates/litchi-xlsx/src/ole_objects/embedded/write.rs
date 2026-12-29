//! Changes to an attachment and the frames sharing its shape id.
use super::{
    add_object, drop_orphans, free_name, legacy_drawing, markup, objects, parsed, refused,
    remove_object, rt, target, vml_shapes,
};
use crate::error::{Error, Result, invalid};
use crate::ole_objects::OleObjectAnchor;
use crate::part_edit::{Staged, WorksheetLayout, exclusively_owned};
use crate::sheet::settings::Commit;
use litchi_core::edit::RefusalKind;
use litchi_ooxml_common::embedded::ObjectContent;
use litchi_opc::{BlobPart, OpcPackage, PackURI};
use litchi_sheet::Rect;

/// Changes to an existing attachment, or the initial properties on insertion.
#[derive(Debug, Default)]
pub struct Change {
    /// File to store and its default ProgID.
    pub content: Option<(ObjectContent, String)>,
    /// Override the file's default ProgID.
    pub program: Option<String>,
    /// Rectangle of worksheet cells to cover.
    pub anchor: Option<Rect>,
    /// Image bytes, media type and extension on creation.
    pub preview: Option<(Vec<u8>, &'static str, &'static str)>,
}

pub(super) fn unsupported(key: &'static str, reason: &'static str) -> Error {
    refused(RefusalKind::UnsupportedContent, key, reason)
}

impl crate::Package {
    /// Append an attachment or change one by shape id. An absent change removes the object.
    /// The second result gives the zero-based position of an appended object.
    ///
    /// # Errors
    /// Returns an error for malformed objects, unsupported drawing layouts and protected sheets.
    pub fn edit_attachment(
        &self,
        sheet: usize,
        shape: Option<u32>,
        change: Option<Change>,
        options: crate::EditOptions,
    ) -> Result<(Commit, Option<usize>)> {
        let mut staged = Staged::new_with_options(self, "edit_attachment", options)?;
        let worksheet = staged.worksheet(sheet)?;
        let xml = staged.blob(&worksheet)?;
        let layout = WorksheetLayout::scan(xml)?;
        if layout.strict {
            return Err(unsupported(
                "ole",
                "editing embedded objects requires a Transitional worksheet",
            ));
        }
        if layout.child("sheetProtection").is_some()
            && crate::sheet_protection::details(xml)?.protected
        {
            return Err(unsupported("ole", "the worksheet is protected"));
        }
        if shape.is_none() || change.as_ref().is_none_or(|c| c.anchor.is_some()) {
            for name in ["drawing", "legacyDrawing"] {
                if let Some(id) = layout.child(name).and_then(|c| c.relationship_id.as_ref()) {
                    let part = target(staged.opc(), &worksheet, id)?.ok_or_else(|| {
                        unsupported(
                            "anchor",
                            "the worksheet drawing relationship is missing or external",
                        )
                    })?;
                    if staged.opc().part_metadata(&part).is_none() {
                        return Err(unsupported(
                            "anchor",
                            if name == "legacyDrawing" {
                                "the VML drawing part is missing"
                            } else {
                                "the DrawingML part is missing"
                            },
                        ));
                    }
                    if !exclusively_owned(staged.opc(), [&part])? {
                        return Err(unsupported("anchor", "the drawing has another owner"));
                    }
                }
            }
        }
        crate::signature_policy::ensure_unsigned(staged.opc())?;
        let mut added = None;
        staged.update(|opc| {
            let Some(change) = change else {
                return remove_object(
                    opc,
                    &worksheet,
                    shape.ok_or_else(|| invalid("missing shape id"))?,
                );
            };
            let Change {
                content,
                mut program,
                anchor,
                preview,
            } = change;
            if let Some((file, _)) = &content
                && !file.is_valid()
            {
                return Err(invalid("invalid embedded part"));
            }
            if let Some(p) = program
                .as_deref()
                .or_else(|| content.as_ref().map(|(_, id)| id.as_str()))
                && !valid_program(p)
            {
                return Err(invalid("invalid embedded program id"));
            }
            if let Some((_, mime, ext)) = &preview
                && (!mime.starts_with("image/")
                    || !ObjectContent::accepts_content_type(mime)
                    || !ObjectContent::accepts_extension(ext))
            {
                return Err(invalid("invalid preview part"));
            }
            if let Some(id) = shape {
                if preview.is_some() {
                    return Err(unsupported(
                        "preview",
                        "a preview can only be supplied on insertion",
                    ));
                }
                let (current, _) = parsed(opc.get_part(&worksheet)?.blob(), &layout, id)?;
                if let Some((file, default)) = content {
                    let rid = &current.relationship_id;
                    let links = opc.get_part(&worksheet)?.rels();
                    let old = super::read::part(
                        litchi_spreadsheet_drawing::chart::replay::Package::Eager(opc),
                        links,
                        rid,
                        false,
                    )?
                    .ok_or_else(|| {
                        unsupported("src", "the embedded payload could not be resolved")
                    })?;
                    if current.link.is_some() {
                        return Err(unsupported(
                            "src",
                            "a linked object has no replaceable embedded file",
                        ));
                    }
                    if opc.get_part(&old.name)?.blob() != file.bytes()
                        || links
                            .get(rid)
                            .is_none_or(|r| r.reltype() != relationship(&file))
                        || old.content_type != file.content_type()
                    {
                        let new = store(opc, &file)?;
                        let rels = opc.get_part_mut(&worksheet)?.rels_mut();
                        rels.remove(rid);
                        rels.add_relationship(
                            relationship(&file).to_owned(),
                            new.relative_ref(worksheet.base_uri()),
                            rid.clone(),
                            false,
                        );
                        drop_orphans(opc, [old.name]);
                        program.get_or_insert(default);
                    }
                }
                let old = current.properties.as_ref().map(|p| &p.anchor);
                let moved = match anchor {
                    Some(area) => position(opc, &worksheet, id, &layout, area, old)?,
                    None => None,
                };
                if program.is_some() || moved.is_some() {
                    let xml = opc.get_part(&worksheet)?.blob();
                    let entries = super::collection(xml, &layout)?
                        .ok_or_else(|| invalid("missing object list"))?;
                    let span = entries
                        .entry(id)
                        .ok_or_else(|| invalid("missing object entry"))?
                        .span
                        .clone();
                    let fragment = &xml[span.clone()];
                    let mut edits = Vec::new();
                    if let Some(p) = program {
                        edits = markup::program_edits(fragment, id, &p)?;
                    }
                    if let Some(frame) = moved {
                        edits.extend(markers(fragment, &frame)?);
                    }
                    if !edits.is_empty() {
                        let mut out = xml.to_vec();
                        out.splice(span, markup::splice(fragment, edits));
                        opc.get_part_mut(&worksheet)?.set_blob(out);
                    }
                }
            } else {
                let (file, default) = content.ok_or_else(|| invalid("missing embedded file"))?;
                let area = anchor.ok_or_else(|| invalid("missing anchor"))?;
                let frame = markup::Grid::read(opc.get_part(&worksheet)?.blob(), 0)?.area(area)?;
                let preview = preview.unwrap_or_else(|| {
                    (
                        litchi_ooxml_common::embedded::PLACEHOLDER.to_vec(),
                        "image/png",
                        "png",
                    )
                });
                let (_, index) = add_object(
                    opc,
                    &worksheet,
                    sheet,
                    frame,
                    program.as_deref().unwrap_or(&default),
                    &file,
                    preview,
                )?;
                added = Some(index);
            }
            Ok(())
        })?;
        Ok((Commit::new(staged.commit()?), added))
    }
}

pub(super) fn relationship(file: &ObjectContent) -> &'static str {
    if file.is_package() {
        rt::PACKAGE
    } else {
        rt::OLE_OBJECT
    }
}

pub(super) fn store(opc: &mut OpcPackage, file: &ObjectContent) -> Result<PackURI> {
    let name = free_name(
        opc,
        &format!("/xl/embeddings/{}", file.stem()),
        &format!(".{}", file.extension()),
    )?;
    opc.add_part(Box::new(BlobPart::new(
        name.clone(),
        file.content_type().to_owned(),
        file.bytes().to_vec(),
    )));
    Ok(name)
}

/// The cells covered by the two markers, including partial cells.
#[must_use]
pub fn bounds(a: &OleObjectAnchor) -> Option<Rect> {
    Rect::at(
        a.from.row,
        a.from.column,
        a.to.row.checked_add(u32::from(a.to.row_offset > 0))?,
        a.to.column.checked_add(u32::from(a.to.column_offset > 0))?,
    )
    .ok()
}

/// ProgIDs allowed in worksheet markup.
#[must_use]
pub fn valid_program(p: &str) -> bool {
    litchi_ooxml_common::embedded::is_prog_id(p) && p.len() < 39 && !p.contains(['-', '_'])
}

fn markers(
    fragment: &[u8],
    anchor: &markup::Anchor,
) -> Result<Vec<(std::ops::Range<usize>, String)>> {
    let mut edits = markup::marker_edits(fragment, b"from", &anchor.from)?;
    edits.extend(markup::marker_edits(fragment, b"to", &anchor.to)?);
    if edits.len() != 8 {
        return Err(unsupported(
            "anchor",
            "the object anchor needs both markers and all their coordinates",
        ));
    }
    Ok(edits)
}

fn position(
    opc: &mut OpcPackage,
    sheet: &PackURI,
    id: u32,
    layout: &WorksheetLayout,
    area: Rect,
    old: Option<&OleObjectAnchor>,
) -> Result<Option<markup::Anchor>> {
    let (_, name) = legacy_drawing(opc, sheet, layout)?
        .ok_or_else(|| unsupported("anchor", "the worksheet has no VML drawing"))?;
    let xml = opc.get_part(&name)?.blob();
    let (span, _) = vml_shapes(opc, xml)?
        .into_iter()
        .find(|(_, shape)| *shape == Some(id))
        .ok_or_else(|| unsupported("anchor", "the VML drawing has no matching object shape"))?;
    let shape = &xml[span.clone()];
    let legacy = super::vml_anchor(shape)
        .ok_or_else(|| unsupported("anchor", "the VML shape has no readable anchor"))?;
    let original = old.unwrap_or(&legacy);
    let same = bounds(original) == Some(area);
    let mut frame = markup::Grid::read(opc.get_part(sheet)?.blob(), 0)?.area(area)?;
    if same {
        frame.anchor = markup::Anchor {
            from: original.from,
            to: original.to,
        };
    }
    if !same || bounds(&legacy) != Some(area) {
        let mut out = xml.to_vec();
        out.splice(span, markup::resize_vml_shape(shape, &frame, true));
        opc.get_part_mut(&name)?.set_blob(out);
    }
    if let Some(drawing) = objects::drawing_of(opc.get_part(sheet)?.rels())? {
        let xml = opc.get_part(&drawing)?.blob();
        if let Some(span) = markup::scan_drawing(xml, Some(&format!("_x0000_s{id}")))?.object {
            let fragment = &xml[span.clone()];
            let edits = markers(fragment, &frame.anchor)?;
            let mut out = xml.to_vec();
            out.splice(span, markup::splice(fragment, edits));
            if out != xml {
                opc.get_part_mut(&drawing)?.set_blob(out);
            }
        }
    }
    Ok((old.is_some() && !same).then_some(frame.anchor))
}
