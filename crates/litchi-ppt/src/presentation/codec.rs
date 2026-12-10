use crate::consts::RecordType;
use crate::header_footer::HeaderFooterDisplayText;
use crate::package::Result;
use crate::records::Record;
use crate::slide::Slide;

/// Collect text boxes from a shared `OfficeArt` shape tree without owning the
/// `OfficeArt` model in this format-specific crate.
pub(super) fn drawing_textboxes(
    data: &[u8],
    source_limits: crate::SourceLimits,
) -> Result<Vec<litchi_odraw::Record<'_>>> {
    fn collect<'data>(
        shape: &litchi_odraw::shape::Shape<'data>,
        records: &mut Vec<litchi_odraw::Record<'data>>,
    ) -> Result<()> {
        if let Some(textbox) = crate::odraw::textbox(shape)? {
            records.push(textbox);
        }
        for child in shape.children() {
            collect(child, records)?;
        }
        Ok(())
    }

    let shapes = crate::odraw::parse(data, &crate::odraw::limits_for_source(source_limits))?;
    let mut records = Vec::new();
    for shape in &shapes {
        collect(shape, &mut records)?;
    }
    Ok(records)
}

pub(super) fn placeholder_display_from_record(
    record: &Record,
    source_limits: crate::SourceLimits,
) -> Result<Option<HeaderFooterDisplayText>> {
    // The header/footer display-text projection re-parses drawings whose
    // text-style and shape repairs (see `crate::leniency`) are enumerated by
    // `Presentation::collect_tolerance_report`: slide drawings through each
    // slide's shapes, main-master drawings through
    // `record_drawing_repairs`. They are not recorded a second time here.
    let Some(shapes) = drawing_shapes(
        record,
        source_limits,
        &mut crate::leniency::ToleranceReport::default(),
    )?
    else {
        return Ok(None);
    };
    placeholder_display_from_shapes(&shapes)
}

/// Parse the shapes of `record`'s `PPDrawing`, recording every text-style
/// and shape repair into `report`. `None` when the record has no drawing.
///
/// No slide-list text is resolved: the header, footer, and date
/// placeholders this projection reads hold their text inline, and main
/// masters have no slide-list text.
fn drawing_shapes(
    record: &Record,
    source_limits: crate::SourceLimits,
    report: &mut crate::leniency::ToleranceReport,
) -> Result<Option<Vec<crate::shapes::ShapeEnum<'static>>>> {
    let Some(drawing) = record.find_child(RecordType::PPDrawing) else {
        return Ok(None);
    };
    let drawing = crate::odraw::parse_drawing(
        &drawing.data,
        &crate::odraw::limits_for_source(source_limits),
    )?;
    report.append(drawing.tolerance_report());
    let parsed = drawing.into_shapes();
    let mut shapes = Vec::with_capacity(parsed.len());
    for (index, shape) in parsed.iter().enumerate() {
        if let Some(converted) =
            Slide::<'static>::convert_odraw_to_shape_enum(shape, index, &[], source_limits, report)?
        {
            shapes.push(converted);
        }
    }
    Ok(Some(shapes))
}

/// Record the text-style and shape repairs of `record`'s drawing (a main
/// master) into `report`.
pub(super) fn record_drawing_repairs(
    record: &Record,
    source_limits: crate::SourceLimits,
    report: &mut crate::leniency::ToleranceReport,
) -> Result<()> {
    drawing_shapes(record, source_limits, report).map(|_| ())
}

/// Record OfficeArt repairs for the other master drawings without decoding
/// their placeholder text. Ordinary slides and notes pages have their own reports.
pub(super) fn record_other_master_properties(
    record: &Record,
    limits: crate::SourceLimits,
    report: &mut crate::ToleranceReport,
) -> Result<()> {
    let master = match record.record_type {
        RecordType::Handout => true,
        RecordType::Slide => record.find_child(RecordType::SlideAtom).is_some_and(|a| {
            a.data.get(..4)
                == Some(&(crate::writer::spec::SlideLayoutType::MasterTitle as u32).to_le_bytes())
        }),
        RecordType::Notes => {
            record
                .find_child(RecordType::NotesAtom)
                .is_some_and(|a| match &a.data[..] {
                    [a, b, c, d, e, f, ..] => {
                        crate::master_layout::validation::is_notes_master_atom(
                            u32::from_le_bytes([*a, *b, *c, *d]),
                            u16::from_le_bytes([*e, *f]),
                        )
                    },
                    _ => false,
                })
        },
        _ => false,
    };
    if master && let Some(drawing) = record.find_child(RecordType::PPDrawing) {
        let decoded =
            crate::odraw::parse_drawing(&drawing.data, &crate::odraw::limits_for_source(limits))?;
        report.append(decoded.tolerance_report());
    }
    Ok(())
}

pub(super) fn placeholder_display_from_shapes(
    shapes: &[crate::shapes::ShapeEnum<'static>],
) -> Result<Option<HeaderFooterDisplayText>> {
    use crate::shapes::PlaceholderType;

    let mut display = HeaderFooterDisplayText::default();
    for shape in shapes {
        let Some(placeholder) = shape.as_placeholder() else {
            continue;
        };
        let placeholder_type = placeholder.placeholder_type();
        let target = if placeholder_type == PlaceholderType::DateAndTime {
            &mut display.user_date
        } else if placeholder_type == PlaceholderType::Header {
            &mut display.header
        } else if placeholder_type == PlaceholderType::Footer {
            &mut display.footer
        } else {
            continue;
        };
        if target.is_some() {
            continue;
        }
        let text = shape.text()?;
        if !text.is_empty() && text != "*" {
            *target = Some(text);
        }
    }
    if display == HeaderFooterDisplayText::default() {
        Ok(None)
    } else {
        Ok(Some(display))
    }
}

#[cfg(test)]
mod drawing_repair_tests {
    use super::*;
    #[test]
    fn the_other_master_kinds_report_their_own_drawing_repeats() {
        fn wire(kind: RecordType, vi: u16, data: &[u8]) -> Vec<u8> {
            let mut out = vi.to_le_bytes().to_vec();
            out.extend(kind.as_u16().to_le_bytes());
            out.extend((data.len() as u32).to_le_bytes());
            out.extend(data);
            out
        }
        let drawing = wire(
            RecordType::PPDrawing,
            15,
            include_bytes!("../../../../test-data/ole/officeart/repeated-fill.bin"),
        );
        for (kind, mut children) in [
            (RecordType::Handout, Vec::new()),
            (RecordType::Notes, wire(RecordType::NotesAtom, 1, &[0; 8])),
            (
                RecordType::Slide,
                wire(RecordType::SlideAtom, 2, &2u32.to_le_bytes()),
            ),
        ] {
            children.extend(&drawing);
            let bytes = wire(kind, 15, &children);
            let (record, _) = Record::parse(&bytes, 0, &Default::default()).unwrap();
            let mut report = crate::ToleranceReport::default();
            record_other_master_properties(&record, Default::default(), &mut report).unwrap();
            assert_eq!(report.defects().len(), 1, "{kind:?}");
            assert_eq!(report.defects()[0].location.shape_id, Some(1026));
        }
    }

    #[test]
    fn master_repeats_report_the_shape_and_property() {
        let drawing = include_bytes!("../../../../test-data/ole/officeart/repeated-fill.bin");
        let mut child = vec![15, 0, 12, 4];
        child.extend((drawing.len() as u32).to_le_bytes());
        child.extend(drawing);
        let mut master = vec![15, 0, 0xf8, 3];
        master.extend((child.len() as u32).to_le_bytes());
        master.extend(child);
        let (record, _) = Record::parse(&master, 0, &Default::default()).unwrap();
        let mut report = crate::ToleranceReport::default();
        record_drawing_repairs(&record, Default::default(), &mut report).unwrap();
        let d = report.defects();
        assert_eq!(d.len(), 1);
        assert_eq!(
            d[0].defect,
            crate::Defect::Shape(crate::ShapeDefect::DuplicateProperty)
        );
        assert_eq!((d[0].location.shape_id, d[0].context), (Some(1026), 0x181));
    }
}
