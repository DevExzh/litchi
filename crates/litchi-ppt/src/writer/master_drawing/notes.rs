//! A notes master and its first page use the same thumbnail and body rectangles.
use super::{MasterPPDrawingBuilder, PlaceholderKind as Kind, ShapeFlags, escher_prop, escher_rt};
use crate::writer::{
    escher::build_client_textbox_formatted_with_interactions, text_format::Paragraph,
};
use crate::{DocumentAtom, RecordType as T, package::Result, record_wire as wire};

/// PowerPoint stores six numbered slots on the master and numbers the
/// thumbnail and body independently on the page.
pub(crate) fn drawing(
    document: &DocumentAtom,
    drawing_id: u32,
    base: u32,
    text: Option<&str>,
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
    ];
    let slots = if text.is_some() {
        &page[..]
    } else {
        &master[..]
    };
    // The drawing identity and the shape cluster can differ in a saved deck.
    let mut shape = MasterPPDrawingBuilder::with_drawing_id(base >> 10);
    shape.build_group_patriarch();
    let mut group = std::mem::take(&mut shape.data);
    for (position, &(kind, size, (x, y, right, bottom))) in (0u32..).zip(slots) {
        shape.data.clear();
        shape.build_escher_sp(
            1,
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
        shape.build_client_data(16);
        shape.build_oe_placeholder(position, kind, size);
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
