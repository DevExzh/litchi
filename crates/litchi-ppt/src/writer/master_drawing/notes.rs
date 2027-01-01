//! A notes master and its first page use the same thumbnail and body rectangles.
use super::{MasterPPDrawingBuilder, PlaceholderKind as Kind, ShapeFlags, escher_prop, escher_rt};
use crate::writer::{
    escher::build_client_textbox_formatted_with_interactions,
    text_format::{Paragraph, TextAlign, TextRun},
};
use crate::{DocumentAtom, RecordType as T, package::Result, record_wire as wire};

/// PowerPoint stores six numbered slots on the master and numbers the
/// thumbnail and body independently on the page.
pub(crate) fn drawing(
    document: &DocumentAtom,
    drawing_id: u32,
    base: u32,
    text: Option<&str>,
    number: Option<(i32, i32, i32, i32)>,
) -> Result<Vec<u8>> {
    let (w, h) = (document.notes_size.width, document.notes_size.height);
    let slide = document.slide_size;
    let height = h * 27 / 80;
    let width = (height * slide.width / slide.height).min(w * 4 / 5);
    let image = ((w - width) / 2, h / 8, (w + width) / 2, h / 8 + height);
    let body = (w / 10, h * 77 / 160, w * 9 / 10, h * 7 / 8);
    let edge = h / 20 + 1;
    let side = w * 13 / 30;
    let master = [
        (Kind::MasterHeader, 2, (0, 0, side, edge)),
        (Kind::MasterDate, 0, (w - side - 1, 0, w - 1, edge)),
        (Kind::MasterNotesSlideImage, 0, image),
        (Kind::MasterNotesBody, 2, body),
        (Kind::MasterFooter, 2, (0, h - edge, side, h)),
        (
            Kind::MasterSlideNumber,
            2,
            (w - side - 1, h - edge, w - 1, h),
        ),
    ];
    let page = [
        (Kind::NotesSlideImage, 0, image),
        (Kind::NotesBody, 0, body),
        (Kind::MasterSlideNumber, 2, number.unwrap_or_default()),
    ];
    let slots = if text.is_some() {
        &page[..2 + usize::from(number.is_some())]
    } else {
        &master[..]
    };
    // The drawing identity and the shape cluster can differ in a saved deck.
    let mut shape = MasterPPDrawingBuilder::with_drawing_id(base >> 10);
    shape.build_group_patriarch();
    let mut group = std::mem::take(&mut shape.data);
    for (position, &(kind, size, (x, y, right, bottom))) in (0u32..).zip(slots) {
        shape.data.clear();
        let page_number = kind == Kind::MasterSlideNumber && text.is_some();
        shape.build_escher_sp(
            if page_number { 202 } else { 1 },
            base + 2 + position,
            (ShapeFlags::HAVE_ANCHOR | ShapeFlags::HAVE_SPT).bits(),
        );
        shape.build_escher_opt(
            2,
            &[
                (escher_prop::NO_FILL_HIT_TEST, 0x0011_0001),
                (escher_prop::LINE_STYLE_BOOL, 0x0009_0001),
            ],
        );
        shape.build_client_anchor(x, y, right, bottom);
        if page_number {
            // On a notes page PowerPoint uses a round-trip header/footer
            // placeholder. Only the master has an OEPlaceholderAtom.
            shape.build_client_data(9);
            shape.write_ppt_header(T::RoundTripHFPlaceholder12Atom as u16, 1);
            shape.data.push(kind as u8);
        } else {
            shape.build_client_data(16);
            shape.build_oe_placeholder(position, kind, size);
        }
        // A second field on the generated master makes PowerPoint
        // display the number twice on legacy pages.
        if page_number {
            let line =
                Paragraph::with_runs(vec![TextRun::new("*").size(12)]).align(TextAlign::Right);
            let text = build_client_textbox_formatted_with_interactions(&[line], 4, &[])?;
            let mut records = wire::payload(&text)?.to_vec();
            records.extend(wire::encode(
                T::SlideNumberMCAtom as u16,
                0,
                0,
                &0_u32.to_le_bytes(),
            )?);
            shape.data.extend(wire::rebuild(&text, &records)?);
        }
        if kind == Kind::NotesBody
            && let Some(value) = text
        {
            shape
                .data
                .extend(build_client_textbox_formatted_with_interactions(
                    &[Paragraph::new(value)],
                    2,
                    &[],
                )?);
        }
        group.extend(wire::encode(escher_rt::SP_CONTAINER, 15, 0, &shape.data)?);
    }
    shape.data.clear();
    shape.build_background_sp_container();
    let count = slots.len() as u32 + 2;
    let fields = [count, base + count - 1].map(u32::to_le_bytes).concat();
    let dg = wire::encode(escher_rt::DG, 0, drawing_id as u16, &fields)?;
    let shapes = wire::encode(escher_rt::SPGR_CONTAINER, 15, 0, &group)?;
    let drawing = wire::container(escher_rt::DG_CONTAINER, 0, &[dg, shapes, shape.data])?;
    wire::encode(T::PPDrawing as u16, 15, 0, &drawing)
}

/// Match the slide number box on an existing notes master. A new notes
/// master uses PowerPoint's default box at the lower right.
pub(crate) fn number_box(
    document: &DocumentAtom,
    master: Option<&crate::Record>,
    limits: crate::SourceLimits,
) -> Result<Option<(i32, i32, i32, i32)>> {
    use crate::odraw::{self, ShapeExt as _};
    let Some(master) = master else {
        let (w, h) = (document.notes_size.width, document.notes_size.height);
        return Ok(Some((w - w * 13 / 30 - 1, h - h / 20 - 1, w - 1, h)));
    };
    let Some(drawing) = master.find_child(T::PPDrawing) else {
        return Ok(None);
    };
    for shape in odraw::parse(&drawing.data, &odraw::limits_for_source(limits))? {
        if shape
            .placeholder()?
            .is_some_and(|p| p.kind == Kind::MasterSlideNumber)
        {
            // For a file last saved before PowerPoint 2007, PowerPoint copies
            // the field of the master onto every page itself. A second field
            // would show the number twice.
            if master
                .find_child(T::RoundTripNotesMasterTextStyles12Atom)
                .is_none()
                && shape.text()?.is_some_and(|text| !text.is_empty())
            {
                return Ok(None);
            }
            return Ok(odraw::anchor(&shape)?.map(|a| (a.left(), a.top(), a.right(), a.bottom())));
        }
    }
    Ok(None)
}
