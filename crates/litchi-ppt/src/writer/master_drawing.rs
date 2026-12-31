//! Master slide PPDrawing builder (MS-ODRAW/MS-PPT)
//!
//! Programmatically constructs the MainMaster PPDrawing record structure
//! including all placeholder shapes and their properties.

pub(crate) mod notes;

// =============================================================================
// PPT Record Types
// =============================================================================

/// PPT record types used in `PPDrawing`
pub mod ppt_record_type {
    /// `PPDrawing` container
    pub const PPDRAWING: u16 = 0x040C;
    /// `OEPlaceholderAtom` (MS-PPT 2.9.39)
    pub const OE_PLACEHOLDER_ATOM: u16 = 0x0BC3;
    /// `RoundTripProgIdCString`
    pub const ROUND_TRIP_PROGID: u16 = 0x0F9F;
    /// `RoundTripTextSpecAtom`
    pub const ROUND_TRIP_TEXT_SPEC: u16 = 0x0FA8;
    /// `RoundTripStyleTextPropAtom`
    pub const ROUND_TRIP_STYLE_TEXT_PROP: u16 = 0x0FA2;
    /// `RoundTripHFPlaceholder`
    pub const ROUND_TRIP_HF_PLACEHOLDER: u16 = 0x0FAA;
}

use super::escher::{ShapeFlags, record_type as escher_rt};
use crate::PlaceholderKind;

// Shape flags are imported from super::escher::ShapeFlags

// =============================================================================
// Escher Property IDs (MS-ODRAW 2.3.1)
// =============================================================================

/// Escher property IDs
pub mod escher_prop {
    pub const LOCK_AGGR: u16 = 0x007F;
    pub const TEXT_ID: u16 = 0x0080;
    pub const ANCHOR_TEXT: u16 = 0x0087;
    pub const FILL_COLOR: u16 = 0x0181;
    pub const FILL_BACK_COLOR: u16 = 0x0183;
    pub const FILL_RECT_RIGHT: u16 = 0x0193;
    pub const FILL_RECT_BOTTOM: u16 = 0x0194;
    pub const NO_FILL_HIT_TEST: u16 = 0x01BF;
    pub const LINE_COLOR: u16 = 0x01C0;
    pub const LINE_NO_DRAW_DASH: u16 = 0x01FF; // lineStyleBooleanProperties
    pub const LINE_STYLE_BOOL: u16 = 0x01FF;
    pub const SHADOW_COLOR: u16 = 0x0201;
    pub const BW_MODE: u16 = 0x0304; // blackAndWhiteMode
    pub const BACKGROUND_SHAPE: u16 = 0x033F;
    /// Property value is a BLIP identifier (`OfficeArtFOPTEOPID.fBid`).
    pub const BLIP_ID_FLAG: u16 = 0x4000;
    /// Property data follows the property table (`OfficeArtFOPTEOPID.fComplex`).
    pub const COMPLEX_FLAG: u16 = 0x8000;
}

// =============================================================================
// Drawing Counts and IDs
// =============================================================================

/// Drawing structure constants
pub mod drawing_counts {
    pub const MASTER_DRAWING_ID: u32 = 1;
    pub const MASTER_SHAPE_COUNT: u32 = 7; // 1 group + 5 placeholders + 1 background
    pub const MASTER_BASE_SPID: u32 = 0x0400;
    pub const MASTER_BG_SPID: u32 = 0x0401; // Background shape ID (group + 1)
    /// spidCur - next available shape ID (base + `shape_count`)
    pub const MASTER_SPID_CUR: u32 = 0x0407; // 0x0400 + 7 = 1031
}

// =============================================================================
// Placeholder Text
// =============================================================================

/// Master placeholder text content
pub mod placeholder_text {
    pub const TITLE: &[u8] = b"Click to edit Master title style";
    pub const BODY: &[u8] =
        b"Click to edit Master text styles\rSecond level\rThird level\rFourth level\rFifth level";
}

// =============================================================================
// Client Anchor positions (in master units)
// =============================================================================

/// Placeholder anchor positions
pub mod anchor {
    /// Title and body rectangles in logical left, top, right, bottom order.
    pub const TITLE: (i32, i32, i32, i32) = (288, 173, 5472, 893);
    pub const BODY: (i32, i32, i32, i32) = (288, 1008, 5472, 3859);
    /// Date placeholder
    pub const DATE: (i32, i32, i32, i32) = (0x00AD, 0x0F80, 0x0CAD, 0x1020);
    /// Footer placeholder
    pub const FOOTER: (i32, i32, i32, i32) = (0x0E4D, 0x0F80, 0x1575, 0x1020);
    /// Slide number placeholder
    pub const SLIDE_NUMBER: (i32, i32, i32, i32) = (0x15F5, 0x0F80, 0x1775, 0x1020);
}

// =============================================================================
// MasterPPDrawingBuilder
// =============================================================================

/// Builder for the master slide `PPDrawing` record
pub struct MasterPPDrawingBuilder {
    data: Vec<u8>,
    extra_content: Vec<MasterContent>,
    drawing_id: u32,
}

/// One visible decoration authored on a legacy master, retaining its z-order.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum MasterContent {
    /// A visible text decoration.
    Text(MasterTextBox),
    /// A visible picture decoration.
    Picture(MasterPicture),
}

/// A typed visible text decoration authored on one legacy master.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct MasterTextBox {
    /// Left edge in PPT master units.
    pub left: i32,
    /// Top edge in PPT master units.
    pub top: i32,
    /// Right edge in PPT master units.
    pub right: i32,
    /// Bottom edge in PPT master units.
    pub bottom: i32,
    /// Visible text.
    pub text: String,
}

/// A typed image decoration authored on a legacy master.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct MasterPicture {
    /// Left edge in PPT master units.
    pub left: i32,
    /// Top edge in PPT master units.
    pub top: i32,
    /// Right edge in PPT master units.
    pub right: i32,
    /// Bottom edge in PPT master units.
    pub bottom: i32,
    /// One-based BLIP identifier from the presentation picture store.
    pub blip_id: u32,
}

impl MasterPPDrawingBuilder {
    #[must_use]
    pub fn new() -> Self {
        Self::with_drawing_id(drawing_counts::MASTER_DRAWING_ID)
    }

    /// Create a master drawing builder for one file-level drawing cluster.
    #[must_use]
    pub fn with_drawing_id(drawing_id: u32) -> Self {
        Self {
            data: Vec::with_capacity(1300),
            extra_content: Vec::new(),
            drawing_id: drawing_id.max(1),
        }
    }

    /// Add a visible text decoration to this master.
    pub fn add_text_box(&mut self, value: MasterTextBox) {
        self.extra_content.push(MasterContent::Text(value));
    }

    /// Add a picture decoration to this master.
    pub fn add_picture(&mut self, value: MasterPicture) {
        self.extra_content.push(MasterContent::Picture(value));
    }

    fn spid(&self, offset: u32) -> u32 {
        self.drawing_id.saturating_mul(1024).saturating_add(offset)
    }

    /// Write an Escher header
    fn write_escher_header(&mut self, version: u8, instance: u16, rec_type: u16, length: u32) {
        let ver_inst = u16::from(version) | ((instance & 0x0FFF) << 4);
        self.data.extend_from_slice(&ver_inst.to_le_bytes());
        self.data.extend_from_slice(&rec_type.to_le_bytes());
        self.data.extend_from_slice(&length.to_le_bytes());
    }

    /// Write a PPT record header
    fn write_ppt_header(&mut self, rec_type: u16, length: u32) {
        // PPT records use version=0, instance=0
        self.data.extend_from_slice(&[0x00, 0x00]);
        self.data.extend_from_slice(&rec_type.to_le_bytes());
        self.data.extend_from_slice(&length.to_le_bytes());
    }

    /// Build `EscherDg` record (drawing info)
    fn build_escher_dg(&mut self, shape_count: u32, last_spid: u32) {
        self.write_escher_header(0x10, 0, escher_rt::DG, 8);
        self.data.extend_from_slice(&shape_count.to_le_bytes());
        self.data.extend_from_slice(&last_spid.to_le_bytes());
    }

    /// Build `EscherSpgr` record (shape group coordinates)
    fn build_escher_spgr(&mut self) {
        self.write_escher_header(0x01, 0, escher_rt::SPGR, 16);
        // Bounding rect: left, top, right, bottom (all zeros for patriarch)
        self.data.extend_from_slice(&[0u8; 16]);
    }

    /// Build `EscherSp` record (shape)
    fn build_escher_sp(&mut self, instance: u16, spid: u32, flags: u32) {
        self.write_escher_header(0x02, instance, escher_rt::SP, 8);
        self.data.extend_from_slice(&spid.to_le_bytes());
        self.data.extend_from_slice(&flags.to_le_bytes());
    }

    /// Build `EscherOpt` record with properties
    fn build_escher_opt(&mut self, instance: u16, props: &[(u16, u32)]) {
        let length = (props.len() * 6) as u32;
        self.write_escher_header(0x03, instance, escher_rt::OPT, length);
        for &(prop_id, value) in props {
            self.data.extend_from_slice(&prop_id.to_le_bytes());
            self.data.extend_from_slice(&value.to_le_bytes());
        }
    }

    /// Build `ClientAnchor` record
    fn build_client_anchor(&mut self, left: i32, top: i32, right: i32, bottom: i32) {
        if let (Ok(left), Ok(top), Ok(right), Ok(bottom)) = (
            i16::try_from(left),
            i16::try_from(top),
            i16::try_from(right),
            i16::try_from(bottom),
        ) {
            self.write_escher_header(0x00, 0, escher_rt::CLIENT_ANCHOR, 8);
            self.data.extend_from_slice(&top.to_le_bytes());
            self.data.extend_from_slice(&left.to_le_bytes());
            self.data.extend_from_slice(&right.to_le_bytes());
            self.data.extend_from_slice(&bottom.to_le_bytes());
        } else {
            // The 16-byte form is left first, as `PowerPoint` writes it.
            self.write_escher_header(0x00, 0, escher_rt::CLIENT_ANCHOR, 16);
            self.data.extend_from_slice(&left.to_le_bytes());
            self.data.extend_from_slice(&top.to_le_bytes());
            self.data.extend_from_slice(&right.to_le_bytes());
            self.data.extend_from_slice(&bottom.to_le_bytes());
        }
    }

    /// Build `ClientData` record (empty wrapper)
    fn build_client_data(&mut self, content_len: u32) {
        self.write_escher_header(0x0F, 0, escher_rt::CLIENT_DATA, content_len);
    }

    fn build_client_textbox(&mut self, text: &str) {
        let start = self.data.len();
        self.write_escher_header(0x0F, 0, 0xF00D, 0);
        self.write_ppt_header(crate::writer::records::record_type::TEXT_HEADER_ATOM, 4);
        self.data.extend_from_slice(&4u32.to_le_bytes());
        let text_units = if text.is_ascii() {
            self.write_ppt_header(
                crate::writer::records::record_type::TEXT_BYTES_ATOM,
                text.len() as u32,
            );
            self.data.extend_from_slice(text.as_bytes());
            text.len() as u32
        } else {
            let units = text.encode_utf16().count() as u32;
            self.write_ppt_header(
                crate::writer::records::record_type::TEXT_CHARS_ATOM,
                units * 2,
            );
            for unit in text.encode_utf16() {
                self.data.extend_from_slice(&unit.to_le_bytes());
            }
            units
        };
        let char_count = text_units.saturating_add(1);
        self.write_ppt_header(
            crate::writer::records::record_type::STYLE_TEXT_PROP_ATOM,
            18,
        );
        self.data.extend_from_slice(&char_count.to_le_bytes());
        self.data.extend_from_slice(&0u16.to_le_bytes());
        self.data.extend_from_slice(&0u32.to_le_bytes());
        self.data.extend_from_slice(&char_count.to_le_bytes());
        self.data.extend_from_slice(&0u32.to_le_bytes());
        let content_len = (self.data.len() - start - 8) as u32;
        self.data[start + 4..start + 8].copy_from_slice(&content_len.to_le_bytes());
    }

    fn build_picture_container(&mut self, picture: MasterPicture, id: u32) {
        let start = self.data.len();
        self.write_escher_header(0x0F, 0, escher_rt::SP_CONTAINER, 0);
        let content_start = self.data.len();
        self.build_escher_sp(
            75,
            id,
            (ShapeFlags::HAVE_ANCHOR | ShapeFlags::HAVE_SPT).bits(),
        );
        self.build_escher_opt(
            4,
            &[
                (0x007F, 0x0080_0080),
                (0x4104, picture.blip_id),
                (escher_prop::NO_FILL_HIT_TEST, 0x0012_0012),
                (escher_prop::LINE_STYLE_BOOL, 0x0008_0000),
            ],
        );
        self.build_client_anchor(picture.left, picture.top, picture.right, picture.bottom);
        self.build_client_data(0);
        let len = (self.data.len() - content_start) as u32;
        self.data[start + 4..start + 8].copy_from_slice(&len.to_le_bytes());
    }

    /// Build `OEPlaceholderAtom`
    fn build_oe_placeholder(&mut self, position: u32, kind: PlaceholderKind, size: u8) {
        self.write_ppt_header(ppt_record_type::OE_PLACEHOLDER_ATOM, 8);
        self.data.extend_from_slice(&position.to_le_bytes());
        self.data.push(kind as u8);
        self.data.push(size);
        self.data.extend_from_slice(&[0x00, 0x00]); // unused
    }

    /// Build `RoundTrip` text records for a placeholder
    fn build_roundtrip_text(&mut self, text: &[u8], text_spec_value: u8, style_level_count: u32) {
        // RoundTripProgIdCString (empty)
        self.write_ppt_header(ppt_record_type::ROUND_TRIP_PROGID, 4);
        self.data.extend_from_slice(&[0x00, 0x00, 0x00, 0x00]);

        // RoundTripTextSpecAtom with text
        let text_len = text.len() as u32;
        let padded_len = (text_len + 1 + 1) & !1; // +1 for null, align to 2
        self.write_ppt_header(ppt_record_type::ROUND_TRIP_TEXT_SPEC, padded_len);
        self.data.extend_from_slice(text);
        self.data.push(0x00); // null terminator
        if (text_len + 1) & 1 != 0 {
            self.data.push(0x00); // padding
        }

        // RoundTripStyleTextPropAtom
        let style_len = 6 + style_level_count * 6;
        self.write_ppt_header(ppt_record_type::ROUND_TRIP_STYLE_TEXT_PROP, style_len);
        // Character count
        self.data.extend_from_slice(&(text_len + 1).to_le_bytes());
        self.data.push(0x00);
        self.data.push(0x00);
        // Style runs
        for i in 0..style_level_count {
            if i == style_level_count - 1 {
                self.data.extend_from_slice(&(text_len + 1).to_le_bytes());
            } else {
                self.data.extend_from_slice(&0u32.to_le_bytes());
            }
            self.data.push(text_spec_value);
            self.data.push(0x00);
        }
    }

    /// Build the group patriarch `SpContainer`
    fn build_group_patriarch(&mut self) -> usize {
        let start = self.data.len();
        // SpContainer header (will be patched)
        self.write_escher_header(0x0F, 0, escher_rt::SP_CONTAINER, 0);
        let content_start = self.data.len();

        self.build_escher_spgr();
        self.build_escher_sp(
            0,
            self.spid(0),
            (ShapeFlags::GROUP | ShapeFlags::PATRIARCH).bits(),
        );

        // Patch container length
        let content_len = (self.data.len() - content_start) as u32;
        let len_bytes = content_len.to_le_bytes();
        self.data[start + 4..start + 8].copy_from_slice(&len_bytes);
        start
    }

    /// Build background `SpContainer` (outside `SpgrContainer`, per POI)
    fn build_background_sp_container(&mut self) {
        let start = self.data.len();
        // SpContainer header (will be patched)
        self.write_escher_header(0x0F, 0, escher_rt::SP_CONTAINER, 0);
        let content_start = self.data.len();

        // Background Sp record: rectangle shape type, BACKGROUND | HAVE_SPT flags
        self.build_escher_sp(
            1, // RECTANGLE shape type
            self.spid(1),
            (ShapeFlags::BACKGROUND | ShapeFlags::HAVE_SPT).bits(),
        );

        // Background EscherOpt properties (per POI PPDrawing.create())
        let bg_props = [
            (escher_prop::FILL_COLOR, 0x0800_0000),        // fillColor
            (escher_prop::FILL_BACK_COLOR, 0x0800_0005),   // fillBackColor
            (escher_prop::FILL_RECT_RIGHT, 0x0099_A040),   // fillRectRight (10064960)
            (escher_prop::FILL_RECT_BOTTOM, 0x0076_BE60),  // fillRectBottom (7782016)
            (escher_prop::NO_FILL_HIT_TEST, 0x0012_0012),  // noFillHitTest
            (escher_prop::LINE_NO_DRAW_DASH, 0x0008_0000), // lineNoDrawDash
            (escher_prop::BW_MODE, 0x0000_0009),           // bwMode
            (escher_prop::BACKGROUND_SHAPE, 0x0001_0001),  // fBackground
        ];
        self.build_escher_opt(bg_props.len() as u16, &bg_props);

        // Patch container length
        let content_len = (self.data.len() - content_start) as u32;
        let len_bytes = content_len.to_le_bytes();
        self.data[start + 4..start + 8].copy_from_slice(&len_bytes);
    }

    /// Build a placeholder `SpContainer`
    fn build_placeholder_container(
        &mut self,
        spid: u32,
        anchor: (i32, i32, i32, i32),
        kind: PlaceholderKind,
        ph_position: u32,
        text: Option<&[u8]>,
        opt_props: &[(u16, u32)],
        write_textbox: bool,
    ) -> usize {
        let start = self.data.len();
        // SpContainer header (will be patched)
        self.write_escher_header(0x0F, 0, escher_rt::SP_CONTAINER, 0);
        let content_start = self.data.len();

        // EscherSp - TextBox shape (0xCA = 202)
        let shape_type = 0x00CA; // TextBox
        self.build_escher_sp(
            shape_type,
            spid,
            (ShapeFlags::HAVE_ANCHOR | ShapeFlags::HAVE_SPT).bits(),
        );

        // EscherOpt with properties
        self.build_escher_opt(opt_props.len() as u16, opt_props);

        // ClientAnchor
        self.build_client_anchor(anchor.0, anchor.1, anchor.2, anchor.3);

        // ClientData with nested records
        let client_data_start = self.data.len();
        self.build_client_data(0); // length will be patched
        let client_content_start = self.data.len();

        // OEPlaceholderAtom
        self.build_oe_placeholder(ph_position, kind, 0x01);

        // RoundTrip records if text provided
        if let Some(t) = text {
            let level_count = if kind == PlaceholderKind::MasterBody {
                5
            } else {
                1
            };
            self.build_roundtrip_text(t, 0x21, level_count);
        }

        // Patch ClientData length
        let client_content_len = (self.data.len() - client_content_start) as u32;
        let client_len_bytes = client_content_len.to_le_bytes();
        self.data[client_data_start + 4..client_data_start + 8].copy_from_slice(&client_len_bytes);

        if write_textbox && let Some(t) = text {
            self.build_client_textbox(&String::from_utf8_lossy(t));
        }

        // Patch SpContainer length
        let content_len = (self.data.len() - content_start) as u32;
        let container_len_bytes = content_len.to_le_bytes();
        self.data[start + 4..start + 8].copy_from_slice(&container_len_bytes);
        start
    }

    /// Build the complete master `PPDrawing`
    #[must_use]
    pub fn build(self) -> Vec<u8> {
        self.build_drawing(None)
    }

    fn build_drawing(mut self, native: Option<(u32, &[u8])>) -> Vec<u8> {
        let content_count = u32::try_from(self.extra_content.len()).unwrap_or(u32::MAX);
        let base_count = native.map_or(drawing_counts::MASTER_SHAPE_COUNT, |(count, _)| count + 2);
        let shape_count = base_count.saturating_add(content_count);
        let spid_cur = self.spid(shape_count);

        // PPDrawing record header (will be patched)
        self.write_escher_header(0x0F, 0, ppt_record_type::PPDRAWING, 0);
        let ppdrawing_start = self.data.len();

        // DgContainer (will be patched)
        self.write_escher_header(0x0F, 0, escher_rt::DG_CONTAINER, 0);
        let dg_container_start = self.data.len();

        // EscherDg
        self.build_escher_dg(shape_count, spid_cur);

        // SpgrContainer (will be patched)
        self.write_escher_header(0x0F, 0, escher_rt::SPGR_CONTAINER, 0);
        let spgr_container_start = self.data.len();

        // Group patriarch
        self.build_group_patriarch();

        // Date/Footer/SlideNumber placeholders (simpler, no text)
        let simple_props = [
            (escher_prop::LOCK_AGGR, 0x0001_0005),
            (escher_prop::TEXT_ID, 0x067C_9784),
            (escher_prop::FILL_COLOR, 0x0800_0004),
            (escher_prop::FILL_BACK_COLOR, 0x0800_0000),
            (escher_prop::NO_FILL_HIT_TEST, 0x0011_0001),
            (escher_prop::LINE_COLOR, 0x0800_0001),
            (escher_prop::LINE_STYLE_BOOL, 0x0009_0001),
            (escher_prop::SHADOW_COLOR, 0x0800_0002),
        ];

        if let Some((_, bytes)) = native {
            self.data.extend_from_slice(bytes);
        } else {
            // Title placeholder properties
            let title_props = [
                (escher_prop::LOCK_AGGR, 0x0001_0005),
                (escher_prop::TEXT_ID, 0x067C_94EC),
                (escher_prop::ANCHOR_TEXT, 0x0001_0000),
                (escher_prop::FILL_COLOR, 0x0800_0004),
                (escher_prop::FILL_BACK_COLOR, 0x0800_0000),
                (escher_prop::NO_FILL_HIT_TEST, 0x0011_0001),
                (escher_prop::LINE_COLOR, 0x0800_0001),
                (escher_prop::LINE_STYLE_BOOL, 0x0009_0001),
                (escher_prop::SHADOW_COLOR, 0x0800_0002),
            ];

            // Title placeholder
            self.build_placeholder_container(
                self.spid(2),
                anchor::TITLE,
                PlaceholderKind::MasterTitle,
                0,
                Some(placeholder_text::TITLE),
                &title_props,
                false,
            );

            // Body placeholder properties (similar but different lock value)
            let body_props = [
                (escher_prop::LOCK_AGGR, 0x0001_0005),
                (escher_prop::TEXT_ID, 0x067C_9784),
                (escher_prop::FILL_COLOR, 0x0800_0004),
                (escher_prop::FILL_BACK_COLOR, 0x0800_0000),
                (escher_prop::NO_FILL_HIT_TEST, 0x0011_0001),
                (escher_prop::LINE_COLOR, 0x0800_0001),
                (escher_prop::LINE_STYLE_BOOL, 0x0009_0001),
                (escher_prop::SHADOW_COLOR, 0x0800_0002),
            ];

            // Body placeholder
            self.build_placeholder_container(
                self.spid(3),
                anchor::BODY,
                PlaceholderKind::MasterBody,
                1,
                Some(placeholder_text::BODY),
                &body_props,
                false,
            );

            self.build_placeholder_container(
                self.spid(4),
                anchor::DATE,
                PlaceholderKind::MasterDate,
                2,
                None,
                &simple_props,
                false,
            );
        }
        let custom_props = [
            (escher_prop::FILL_COLOR, 0x0800_0004),
            (escher_prop::FILL_BACK_COLOR, 0x0800_0000),
            (escher_prop::NO_FILL_HIT_TEST, 0x0011_0001),
            (escher_prop::LINE_COLOR, 0x0800_0001),
            (escher_prop::LINE_STYLE_BOOL, 0x0009_0001),
        ];
        let extra_content = std::mem::take(&mut self.extra_content);
        for (index, content) in extra_content.iter().enumerate() {
            let offset = base_count.saturating_add(u32::try_from(index).unwrap_or(u32::MAX));
            match content {
                MasterContent::Text(text) => {
                    self.build_placeholder_container(
                        self.spid(offset),
                        (text.left, text.top, text.right, text.bottom),
                        PlaceholderKind::MasterFooter,
                        index as u32,
                        Some(text.text.as_bytes()),
                        &custom_props,
                        true,
                    );
                },
                MasterContent::Picture(picture) => {
                    self.build_picture_container(*picture, self.spid(offset));
                },
            }
        }
        if native.is_none() {
            self.build_placeholder_container(
                self.spid(5),
                anchor::FOOTER,
                PlaceholderKind::MasterFooter,
                3,
                None,
                &simple_props,
                false,
            );
            self.build_placeholder_container(
                self.spid(6),
                anchor::SLIDE_NUMBER,
                PlaceholderKind::MasterSlideNumber,
                4,
                None,
                &simple_props,
                false,
            );
        }

        // Patch SpgrContainer length
        let spgr_len = (self.data.len() - spgr_container_start) as u32;
        let spgr_len_bytes = spgr_len.to_le_bytes();
        self.data[spgr_container_start - 4..spgr_container_start].copy_from_slice(&spgr_len_bytes);

        // Background SpContainer (outside SpgrContainer, per POI PPDrawing.create())
        self.build_background_sp_container();

        // Patch DgContainer length
        let dg_len = (self.data.len() - dg_container_start) as u32;
        let dg_len_bytes = dg_len.to_le_bytes();
        self.data[dg_container_start - 4..dg_container_start].copy_from_slice(&dg_len_bytes);

        // Patch PPDrawing length
        let ppdrawing_len = (self.data.len() - ppdrawing_start) as u32;
        let ppdrawing_len_bytes = ppdrawing_len.to_le_bytes();
        self.data[ppdrawing_start - 4..ppdrawing_start].copy_from_slice(&ppdrawing_len_bytes);

        self.data
    }
}

impl Default for MasterPPDrawingBuilder {
    fn default() -> Self {
        Self::new()
    }
}

/// Build the master `PPDrawing` bytes programmatically
#[must_use]
pub fn build_master_ppdrawing() -> Vec<u8> {
    MasterPPDrawingBuilder::new().build()
}

/// Build a master drawing with typed visible text decorations.
#[must_use]
pub fn build_master_ppdrawing_with_text(text: &[MasterTextBox]) -> Vec<u8> {
    let mut builder = MasterPPDrawingBuilder::new();
    for value in text {
        builder.add_text_box(value.clone());
    }
    builder.build()
}

/// Build a master drawing with typed visible text and picture decorations.
#[must_use]
pub fn build_master_ppdrawing_with_content(
    text: &[MasterTextBox],
    pictures: &[MasterPicture],
) -> Vec<u8> {
    let mut content = Vec::with_capacity(text.len().saturating_add(pictures.len()));
    content.extend(text.iter().cloned().map(MasterContent::Text));
    content.extend(pictures.iter().copied().map(MasterContent::Picture));
    build_master_ppdrawing_with_ordered_content(drawing_counts::MASTER_DRAWING_ID, &content)
}

/// Build a master drawing with decorations in their authored z-order.
#[must_use]
pub fn build_master_ppdrawing_with_ordered_content(
    drawing_id: u32,
    content: &[MasterContent],
) -> Vec<u8> {
    let mut builder = MasterPPDrawingBuilder::with_drawing_id(drawing_id);
    builder.extra_content.extend_from_slice(content);
    builder.build()
}

pub(crate) fn build_authored_master(
    drawing_id: u32,
    content: &[MasterContent],
    shapes: &[super::escher::UserShapeData],
) -> std::io::Result<Vec<u8>> {
    let mut bytes = Vec::new();
    for (spid, shape) in ((drawing_id << 10) + 2..).zip(shapes) {
        super::escher::append_user_shape_container(&mut bytes, spid, shape)?;
    }
    let mut builder = MasterPPDrawingBuilder::with_drawing_id(drawing_id);
    builder.extra_content.extend_from_slice(content);
    Ok(builder.build_drawing(Some((
        u32::try_from(shapes.len()).map_err(std::io::Error::other)?,
        &bytes,
    ))))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn master_placeholder_bounds() {
        let drawing = build_master_ppdrawing();
        let shapes = crate::odraw::parse(&drawing[8..], &Default::default()).unwrap();
        let bounds: Vec<_> = shapes
            .iter()
            .filter_map(|s| {
                let a = crate::odraw::anchor(s).unwrap()?;
                Some((a.left(), a.top(), a.right(), a.bottom()))
            })
            .collect();
        assert_eq!(
            bounds,
            [
                (288, 173, 5472, 893),
                (288, 1008, 5472, 3859),
                (173, 3968, 3245, 4128),
                (3661, 3968, 5493, 4128),
                (5621, 3968, 6005, 4128),
            ]
        );
        assert!(bounds[0].3 < bounds[1].1);
    }

    #[test]
    fn test_master_ppdrawing_structure() {
        assert_eq!(escher_prop::FILL_RECT_RIGHT, 0x0193);
        assert_eq!(escher_prop::FILL_RECT_BOTTOM, 0x0194);
        assert_eq!(escher_prop::BACKGROUND_SHAPE, 0x033F);
        assert_eq!(escher_prop::BLIP_ID_FLAG, 0x4000);
        assert_eq!(escher_prop::COMPLEX_FLAG, 0x8000);
        let built = build_master_ppdrawing();
        // Verify structure starts correctly
        assert!(built.len() > 100, "Built PPDrawing should be substantial");
        // PPDrawing record type at bytes 2-3
        assert_eq!(&built[2..4], &[0x0C, 0x04]); // 0x040C
        // DgContainer at bytes 10-11
        assert_eq!(&built[10..12], &[0x02, 0xF0]); // 0xF002

        let expected_properties = [
            (0x0181u16, 0x0800_0000u32),
            (0x0183, 0x0800_0005),
            (0x0193, 0x0099_A040),
            (0x0194, 0x0076_BE60),
            (0x01BF, 0x0012_0012),
            (0x01FF, 0x0008_0000),
            (0x0304, 0x0000_0009),
            (0x033F, 0x0001_0001),
        ];
        let mut expected_bytes = Vec::new();
        for (id, value) in expected_properties {
            expected_bytes.extend_from_slice(&id.to_le_bytes());
            expected_bytes.extend_from_slice(&value.to_le_bytes());
        }
        assert!(
            built
                .windows(expected_bytes.len())
                .any(|window| window == expected_bytes),
            "master background must contain the exact OfficeArt property table"
        );
    }

    #[test]
    fn ordered_master_content_uses_distinct_ids_and_signed_anchors() {
        let mut content = Vec::new();
        for index in 0..20u32 {
            if index % 3 == 1 {
                content.push(MasterContent::Picture(MasterPicture {
                    left: 100 + index as i32,
                    top: 200,
                    right: 600 + index as i32,
                    bottom: 700,
                    blip_id: index + 1,
                }));
            } else {
                content.push(MasterContent::Text(MasterTextBox {
                    left: if index == 0 {
                        -60000
                    } else {
                        100 + index as i32
                    },
                    top: 200,
                    right: 900 + index as i32,
                    bottom: 500,
                    text: format!("decoration {index}"),
                }));
            }
        }
        let built = build_master_ppdrawing_with_ordered_content(2, &content);
        let mut ids = Vec::new();
        for offset in built.windows(8).enumerate().filter_map(|(offset, bytes)| {
            (u16::from_le_bytes(bytes[0..2].try_into().unwrap()) & 0x000F == 0x0002
                && bytes[2..4] == [0x0A, 0xF0]
                && bytes[4..8] == [0x08, 0x00, 0x00, 0x00])
            .then_some(offset + 8)
        }) {
            ids.push(u32::from_le_bytes(
                built[offset..offset + 4].try_into().unwrap(),
            ));
        }
        let full_anchors = built
            .windows(8)
            .filter(|bytes| {
                bytes[0..4] == [0x00, 0x00, 0x10, 0xF0] && bytes[4..8] == [0x10, 0x00, 0x00, 0x00]
            })
            .count();
        assert_eq!(ids.len(), 7 + content.len());
        assert_eq!(
            ids.iter().collect::<std::collections::HashSet<_>>().len(),
            ids.len()
        );
        assert!(ids.contains(&2048));
        assert!(ids.contains(&(2048 + 26)));
        assert!(full_anchors >= 1);
    }
}
