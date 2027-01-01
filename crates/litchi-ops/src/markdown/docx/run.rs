//! Project a DOCX run into ordered Markdown text, graphics, notes and fields.

use super::{
    FieldMark, FieldScan, NoteKey, PackageContext, Result, RunPiece, RunProjection, field_mark,
    invariant, object_preview, package_image, resolved_image, unrepresentable,
};

pub(super) fn project_run<'p>(
    run: &litchi_docx::Run,
    package: &PackageContext<'p, '_>,
    fields: &mut Option<FieldScan<'p>>,
    run_index: usize,
    omitted: &mut bool,
) -> Result<RunProjection<'p>> {
    let contents = run.contents()?;
    // Ordinary text is read with its formatting by the writer. It has
    // neither field marks nor breaks that need a separate text buffer.
    if matches!(contents.as_slice(), [] | [litchi_docx::RunContent::Text(_)]) {
        return Ok(RunProjection::Ordinary);
    }
    let mut marks = Vec::new();
    // How many shown items the run holds so far, to place its field marks
    // among them.
    let mut shown_items = 0usize;
    let mut has_object = false;
    #[cfg(feature = "markdown-equations")]
    let mut has_equation = false;
    #[cfg(not(feature = "markdown-equations"))]
    let has_equation = false;
    let mut note = None;
    let mut has_visible_text = false;
    let mut has_omml = false;
    // The run's text piece by piece, kept only when the run needs it.
    let mut pieces = vec![RunPiece::Text(String::new())];
    let mut needs_pieces = false;
    let push_text = |pieces: &mut Vec<RunPiece<'p>>, text: &str| match pieces.last_mut() {
        Some(RunPiece::Text(current)) => current.push_str(text),
        _ => pieces.push(RunPiece::Text(text.to_owned())),
    };

    for content in contents {
        let shows = match &content {
            litchi_docx::RunContent::Text(text) => !text.is_empty(),
            litchi_docx::RunContent::FootnoteMark | litchi_docx::RunContent::EndnoteMark => false,
            litchi_docx::RunContent::Unknown(child) => !matches!(
                run_child(child.xml_bytes()),
                RunChild::Silent | RunChild::Field(_)
            ),
            _ => true,
        };
        if shows {
            shown_items += 1;
        }
        match content {
            litchi_docx::RunContent::Text(text) => {
                has_visible_text |= !text.is_empty();
                push_text(&mut pieces, &text);
            },
            litchi_docx::RunContent::Tab => {
                has_visible_text = true;
                push_text(&mut pieces, "\t");
            },
            litchi_docx::RunContent::CarriageReturn => {
                has_visible_text = true;
                push_text(&mut pieces, "\n");
            },
            litchi_docx::RunContent::NoBreakHyphen => {
                has_visible_text = true;
                push_text(&mut pieces, "\u{2011}");
            },
            litchi_docx::RunContent::SoftHyphen => {
                has_visible_text = true;
                push_text(&mut pieces, "\u{ad}");
            },
            litchi_docx::RunContent::Break(run_break) => {
                has_visible_text = true;
                if matches!(
                    run_break.break_type,
                    litchi_docx::RunBreakType::TextWrapping
                ) {
                    push_text(&mut pieces, "\n");
                } else {
                    // A page or column break ends the Markdown paragraph;
                    // the text after it starts a new one.
                    needs_pieces = true;
                    pieces.push(RunPiece::ParagraphBreak);
                }
            },
            litchi_docx::RunContent::Image(image) => {
                has_object = true;
                pieces.push(RunPiece::Image(Box::new(
                    if package.images.export.is_some() {
                        resolved_image(&image, package)
                    } else {
                        package_image(&image, package)?
                    },
                )));
            },
            litchi_docx::RunContent::EmbeddedObject(object) => {
                has_object = true;
                #[cfg(feature = "markdown-equations")]
                if package.images.export.is_some()
                    && object
                        .prog_id()
                        .is_some_and(litchi_docx::object::is_equation_prog_id)
                {
                    has_equation = true;
                    pieces.push(RunPiece::Pending(object));
                    continue;
                }
                pieces.push(RunPiece::Image(Box::new(object_preview(&object, package))));
            },
            // A note's own mark: the definition's label stands for it.
            litchi_docx::RunContent::FootnoteMark | litchi_docx::RunContent::EndnoteMark => {},
            litchi_docx::RunContent::FootnoteReference(id) => {
                set_note(&mut note, NoteKey::Footnote(id))?;
            },
            litchi_docx::RunContent::EndnoteReference(id) => {
                set_note(&mut note, NoteKey::Endnote(id))?;
            },
            litchi_docx::RunContent::Unknown(child) if child.legacy_picture()?.is_some() => {
                let picture = child
                    .legacy_picture()?
                    .ok_or_else(|| invariant("a DOCX VML picture was not read twice alike"))?;
                if picture.has_text() {
                    return Err(unrepresentable(
                        "Markdown export cannot place the text of a DOCX VML text box or WordArt",
                    ));
                }
                // A shape with no picture and no text (a line, a filled
                // rectangle) shows no content Markdown can hold.
                for image in picture.images() {
                    has_object = true;
                    pieces.push(RunPiece::Image(Box::new(resolved_image(image, package))));
                }
            },
            litchi_docx::RunContent::Unknown(child) => match run_child(child.xml_bytes()) {
                RunChild::Silent => {},
                RunChild::Field(mark) => {
                    if matches!(mark, FieldMark::End) {
                        pieces.push(RunPiece::FieldEnd);
                    }
                    marks.push((shown_items, mark));
                },
                RunChild::Shown(text) => {
                    has_visible_text = true;
                    needs_pieces = true;
                    push_text(&mut pieces, &text);
                },
                RunChild::Unmodeled => {
                    if let Some(image) = chart_preview(child.xml_bytes(), package) {
                        has_object = true;
                        pieces.push(RunPiece::Image(Box::new(
                            if package.images.export.is_some() {
                                resolved_image(&image, package)
                            } else {
                                package_image(&image, package)?
                            },
                        )));
                        continue;
                    }
                    if let Some(text) = child.shape_text()? {
                        needs_pieces = true;
                        if text.is_empty() {
                            *omitted = true;
                            let count = &package.images.warnings.skipped_shapes;
                            count.set(count.get() + 1);
                        } else {
                            has_visible_text = true;
                            pieces.push(RunPiece::ParagraphBreak);
                            pieces.push(RunPiece::Text(text));
                            pieces.push(RunPiece::ParagraphBreak);
                        }
                        continue;
                    }
                    let Some(omml) = run.omml_equation()?.filter(|_| !has_omml) else {
                        return Err(unrepresentable(
                            "Markdown export cannot preserve an unmodeled DOCX run child",
                        ));
                    };
                    has_omml = true;
                    pieces.push(RunPiece::Omml(omml));
                },
            },
            _ => {
                return Err(unrepresentable(
                    "Markdown export cannot preserve a future DOCX run child",
                ));
            },
        }
    }

    if has_object
        && (has_visible_text || note.is_some())
        && package.images.export.is_some_and(|e| e.omit_empty)
    {
        pieces.retain(|p| !matches!(p, RunPiece::Image(image) if image.is_placeholder()));
        has_object = has_equation || pieces.iter().any(|p| matches!(p, RunPiece::Image(_)));
    }
    if ((has_object && !has_equation) || note.is_some()) && has_visible_text {
        return Err(unrepresentable(
            "Markdown export cannot preserve interleaved DOCX text and embedded semantics in one run",
        ));
    }
    if (has_object || has_omml) && note.is_some() {
        return Err(unrepresentable(
            "Markdown export cannot combine a DOCX note reference and image in one run",
        ));
    }
    if !marks.is_empty() {
        let fields = fields.get_or_insert_with(FieldScan::default);
        fields.shown.insert(run_index, shown_items);
        if pieces
            .iter()
            .any(|piece| matches!(piece, RunPiece::FieldEnd))
        {
            fields.ends.insert(run_index, pieces.clone());
        }
        fields
            .marks
            .extend(marks.into_iter().map(|(at, mark)| (run_index, at, mark)));
    }
    pieces.retain(|piece| !matches!(piece, RunPiece::FieldEnd));
    if let Some(note) = note {
        Ok(RunProjection::Note(note))
    } else if needs_pieces || has_omml || has_object {
        pieces.retain(|piece| !matches!(piece, RunPiece::Text(text) if text.is_empty()));
        Ok(RunProjection::Pieces(pieces))
    } else {
        Ok(RunProjection::Ordinary)
    }
}

/// What a run child the typed model does not cover shows.
enum RunChild {
    /// Nothing: deleted text and instructions, the last rendered page
    /// break, comment anchors and the page number block.
    Silent,
    /// Text: a symbol's character or a positional tab.
    Shown(String),
    /// A complex field's mark or instruction text.
    Field(FieldMark),
    /// Something Markdown cannot place.
    Unmodeled,
}

/// Classify the run child `xml` by its WordprocessingML local name.
fn run_child(xml: &[u8]) -> RunChild {
    let Some(name) = element_name(xml) else {
        return RunChild::Unmodeled;
    };
    let local = name.rsplit(|byte| *byte == b':').next().unwrap_or(name);
    match local {
        b"fldChar" | b"instrText" => field_mark(xml).map_or(RunChild::Silent, RunChild::Field),
        b"delInstrText"
        | b"delText"
        | b"lastRenderedPageBreak"
        | b"commentReference"
        | b"annotationRef"
        | b"pgNum" => RunChild::Silent,
        b"ptab" => RunChild::Shown("\t".to_owned()),
        b"sym" => symbol(xml).map_or(RunChild::Unmodeled, |character| {
            RunChild::Shown(character.to_string())
        }),
        _ => RunChild::Unmodeled,
    }
}

/// The picture Office stores beside a waterfall, treemap or similar chart.
/// The visible document holds the chart only, so look in the original part.
fn chart_preview(
    drawing: &[u8],
    package: &PackageContext<'_, '_>,
) -> Option<litchi_docx::image::InlineImage> {
    use quick_xml::events::Event;
    memchr::memmem::find(drawing, b"/chartex")?;
    let mut reader = quick_xml::Reader::from_reader(drawing);
    let id = loop {
        match reader.read_event().ok()? {
            Event::Start(tag) | Event::Empty(tag) if tag.local_name().as_ref() == b"chart" => {
                let id = tag
                    .attributes()
                    .flatten()
                    .find(|a| a.key.local_name().as_ref() == b"id")?;
                break std::str::from_utf8(&id.value).ok()?.to_owned();
            },
            Event::Eof => return None,
            _ => {},
        }
    };
    let part = package.opc.main_document_part().ok()?;
    let found = litchi_drawingml::chart::chartex::frame::preview(part.blob(), &id)?;
    Some(litchi_docx::image::InlineImage::new(
        found.relationship,
        0,
        0,
        found.description,
        found.name,
    ))
}

/// The qualified name of the element `xml` starts with.
fn element_name(xml: &[u8]) -> Option<&[u8]> {
    let start = xml.iter().position(|byte| *byte == b'<')? + 1;
    let rest = xml.get(start..)?;
    let end = rest
        .iter()
        .position(|byte| byte.is_ascii_whitespace() || matches!(byte, b'/' | b'>'))
        .unwrap_or(rest.len());
    (end > 0).then(|| &rest[..end])
}

/// The character of a `w:sym` element ([ECMA-376] 17.3.3.30): its `w:char`
/// code in its symbol font. A code in `F000`-`F0FF` is the private-use
/// form Word stores for a symbol-font character.
fn symbol(xml: &[u8]) -> Option<char> {
    let text = std::str::from_utf8(xml).ok()?;
    let at = text.find(":char=").or_else(|| text.find(" char="))?;
    let rest = &text[at..];
    let quote_at = rest.find(['"', '\''])?;
    let quote = rest[quote_at..].chars().next()?;
    let value = &rest[quote_at + 1..];
    let value = &value[..value.find(quote)?];
    char::from_u32(u32::from_str_radix(value, 16).ok()?)
}

fn set_note(slot: &mut Option<NoteKey>, key: NoteKey) -> Result<()> {
    if slot.replace(key).is_some() {
        return Err(unrepresentable(
            "Markdown export cannot preserve multiple DOCX note references in one run",
        ));
    }
    Ok(())
}
