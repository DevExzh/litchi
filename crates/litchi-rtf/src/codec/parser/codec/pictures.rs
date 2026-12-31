use super::{
    ControlWord, Cow, Destination, MAX_GROUP_NESTING_DEPTH, MAX_PICTURE_DATA_BYTES,
    ParsedBodyStoryEvent, Parser, Token, control_symbol_text,
};

const HEX_SPACE: u8 = 16;
const HEX_VALUES: [u8; 256] = {
    let mut values = [u8::MAX; 256];
    let mut slots = values.as_mut_slice();
    let mut byte = 0_u8;
    while let Some((slot, rest)) = slots.split_first_mut() {
        *slot = match byte {
            b'0'..=b'9' => byte - b'0',
            b'A'..=b'F' => byte - b'A' + 10,
            b'a'..=b'f' => byte - b'a' + 10,
            b if b.is_ascii_whitespace() => HEX_SPACE,
            _ => u8::MAX,
        };
        slots = rest;
        byte = byte.wrapping_add(1);
    }
    values
};

fn invalid_picture_hex() -> crate::Error {
    crate::Error::MalformedDocument("RTF picture contains a non-hexadecimal character".to_owned())
}

fn hex_value(byte: u8) -> u8 {
    HEX_VALUES
        .get(usize::from(byte))
        .copied()
        .unwrap_or(u8::MAX)
}

impl<'a> Parser<'a> {
    pub(super) fn anchor_cell_picture(&mut self, index: usize) -> crate::Result<()> {
        let state = self.current_state()?;
        let level = state.table_nesting_level;
        let in_table = state.in_table;
        if level < 2 && !in_table {
            return Ok(());
        }
        // A picture can be the first item in a nested cell. With no
        // matching row, keep the existing unplaced-picture fallback.
        let cell = if level >= 2 {
            self.nested_table_builders.get_mut(usize::from(level - 2))
        } else {
            None
        };
        let (drawings, position, before) = if let Some(cell) = cell {
            (
                &mut cell.cell_drawings,
                cell.cell_text.len(),
                cell.cell_story_events.len(),
            )
        } else {
            (
                &mut self.current_cell_drawings,
                self.current_cell_text.len(),
                self.current_cell_story_events.len(),
            )
        };
        drawings
            .pictures
            .push(crate::CellStoryReference { index, position });
        if let Some(p) = self.text_provenance.placements.as_deref_mut() {
            // After a nested row the table is still buffered until the
            // parent's next text or cell mark emits its table event.
            let before =
                before + usize::from(self.nested_table_builders.len() >= usize::from(level.max(1)));
            p.cells
                .push((index, before, self.text_provenance.equations.len(), level));
        }
        Ok(())
    }

    /// Parse picture/image content.
    pub(super) fn parse_body_picture_compatibility(
        &mut self,
        kind: crate::PictureCompatibilityKind,
        starred: bool,
    ) -> crate::Result<()> {
        if self.current_state()?.destination != Destination::DocumentBody {
            return Err(crate::Error::MalformedDocument(
                "RTF picture-compatibility wrapper must occur in document body text".to_string(),
            ));
        }
        if self.picture_compatibility_records.len() >= crate::MAX_PICTURE_COMPATIBILITY_RECORDS {
            return Err(crate::Error::LimitExceeded {
                resource: "RTF picture-compatibility records",
                observed: self.picture_compatibility_records.len().saturating_add(1),
                limit: crate::MAX_PICTURE_COMPATIBILITY_RECORDS,
            });
        }
        let wrapper_start = self.pos;
        let picture_index = self.pictures.len();
        let Some(token) = self.parse_wrapped_picture(starred)? else {
            // Word writes a `\nonshppict` picture without data when the
            // `\shppict` beside it holds the same blip. Retain the empty
            // wrapper as inert syntax.
            self.pos = wrapper_start;
            let offset = self.token_offset(wrapper_start.saturating_sub(1));
            self.preserve_unknown_destination()?;
            self.tolerance.record(
                crate::leniency::DestinationDefect::EmptyPictureCompatibility,
                offset,
            );
            return Ok(());
        };
        if self
            .picture_compatibility_records
            .last()
            .is_some_and(|record| record.position > self.body_text_len)
        {
            return Err(crate::Error::MalformedDocument(
                "RTF picture-compatibility wrappers are out of body order".to_string(),
            ));
        }
        let state = self.current_state()?;
        if !state.in_table && state.table_nesting_level < 2 {
            self.text_provenance
                .push_picture(picture_index, self.body_text_len, token, Some(kind));
        }
        self.anchor_cell_picture(picture_index)?;
        // Only adjacent sibling groups form a pair. Two cells, or the
        // sides of a field, can share a body offset.
        if kind == crate::PictureCompatibilityKind::ShapePicture {
            self.shape_picture_end = Some(self.pos);
        } else if let Some(end) = self.shape_picture_end.take()
            && self.adjacent_picture(end, wrapper_start.saturating_sub(1))
            && let Some(shape) = self.picture_compatibility_records.last()
            && shape.position == self.body_text_len
            && shape.picture_index + 1 == picture_index
        {
            self.text_provenance
                .pair_pictures(&self.pictures, shape.picture_index, picture_index);
        }
        let index = self.picture_compatibility_records.len();
        self.picture_compatibility_records
            .push(crate::PictureCompatibilityRecord {
                position: self.body_text_len,
                kind,
                picture_index,
            });
        self.body_story_events.push(ParsedBodyStoryEvent::Resolved(
            crate::BodyStoryEvent::PictureCompatibility(index),
        ));
        Ok(())
    }

    /// Read one compatibility wrapper, returning its pict token when nonempty.
    pub(super) fn parse_wrapped_picture(&mut self, starred: bool) -> crate::Result<Option<usize>> {
        self.pos += if starred { 2 } else { 1 };
        while let Some(Token::Text(text)) = self.tokens.get(self.pos) {
            if !text.chars().all(char::is_whitespace) {
                return Err(crate::Error::MalformedDocument(
                    "RTF picture-compatibility wrapper contains text outside pict".to_string(),
                ));
            }
            self.pos += 1;
        }
        if !matches!(
            self.tokens.get(self.pos..self.pos + 2),
            Some([Token::OpenBrace, Token::Control(ControlWord::Picture)])
        ) {
            return Err(crate::Error::MalformedDocument(
                "RTF picture-compatibility wrapper must contain exactly one pict destination"
                    .to_string(),
            ));
        }
        self.pos += 1;
        let token = self.pos;
        let picture_index = self.pictures.len();
        self.parse_picture()?;
        if self.pictures.len() != picture_index + 1 {
            return Ok(None);
        }
        if !matches!(self.tokens.get(self.pos), Some(Token::CloseBrace)) {
            return Err(crate::Error::MalformedDocument(
                "RTF picture-compatibility pict destination is not closed".to_string(),
            ));
        }
        self.pos += 1;
        while let Some(Token::Text(text)) = self.tokens.get(self.pos) {
            if !text.chars().all(char::is_whitespace) {
                return Err(crate::Error::MalformedDocument(
                    "RTF picture-compatibility wrapper contains trailing text".to_string(),
                ));
            }
            self.pos += 1;
        }
        if !matches!(self.tokens.get(self.pos), Some(Token::CloseBrace)) {
            return Err(crate::Error::MalformedDocument(
                "RTF picture-compatibility wrapper must contain exactly one pict destination"
                    .to_string(),
            ));
        }
        self.pos += 1;
        Ok(Some(token))
    }

    /// Parse picture/image content.
    ///
    /// Pictures in RTF have the format:
    /// {\pict\emfblip\picw<width>\pich<height>...<hex data>}
    pub(super) fn parse_picture(&mut self) -> crate::Result<()> {
        if self.pictures.len() >= crate::picture::MAX_PICTURES {
            return Err(crate::Error::LimitExceeded {
                resource: "RTF pictures",
                observed: self.pictures.len().saturating_add(1),
                limit: crate::picture::MAX_PICTURES,
            });
        }
        let shape_properties = self.scan_picture_shape_properties()?;
        self.pos += 1; // Skip \pict

        let mut image_type = super::super::super::picture::ImageType::Unknown;
        let mut metafile_mode = None;
        let mut width = None;
        let mut height = None;
        let mut goal_width = None;
        let mut goal_height = None;
        let mut scale_x = None;
        let mut scale_y = None;
        let mut scaled = false;
        let mut crop = crate::PictureCrop::default();
        let mut bitmap = crate::PictureBitmapMetadata::default();
        let mut blip_tag = None;
        let mut blip_upi = None;
        let mut blip_uid = None;
        let mut identity_stage = 0u8;
        let mut data_started = false;
        let mut data = Vec::new();
        let mut high_nibble = None;

        // Parse picture properties and data
        while let Some(token) = self.tokens.get(self.pos) {
            match token {
                Token::CloseBrace => {
                    break;
                },
                Token::Control(control) => {
                    self.pos += 1;
                    match control {
                        ControlWord::Emfblip => {
                            image_type = super::super::super::picture::ImageType::Emf;
                        },
                        ControlWord::Pngblip => {
                            image_type = super::super::super::picture::ImageType::Png;
                        },
                        ControlWord::Jpegblip => {
                            image_type = super::super::super::picture::ImageType::Jpeg;
                        },
                        ControlWord::Macpict => {
                            image_type = super::super::super::picture::ImageType::Pict;
                        },
                        ControlWord::Wmetafile(mode) => {
                            metafile_mode = Some(*mode);
                            image_type = super::super::super::picture::ImageType::Wmf;
                        },
                        ControlWord::Pmmetafile(_) => {
                            metafile_mode = None;
                            image_type = super::super::super::picture::ImageType::Wmf;
                        },
                        ControlWord::Dibitmap(_) => {
                            image_type = super::super::super::picture::ImageType::Dib;
                        },
                        ControlWord::Wbitmap(_) => {
                            image_type = super::super::super::picture::ImageType::Dib;
                            bitmap.windows_bitmap = true;
                        },
                        ControlWord::PictureWidth(w) => width = Some(*w),
                        ControlWord::PictureHeight(h) => height = Some(*h),
                        ControlWord::PictureGoalWidth(w) => goal_width = Some(*w),
                        ControlWord::PictureGoalHeight(h) => goal_height = Some(*h),
                        ControlWord::PictureScaleX(s) => scale_x = Some(*s),
                        ControlWord::PictureScaleY(s) => scale_y = Some(*s),
                        ControlWord::PictureScaled(parameter) => {
                            if data_started || scaled || parameter.is_some() {
                                return Err(crate::Error::MalformedDocument(
                                    "RTF picscaled is duplicated, parameterized, or late"
                                        .to_string(),
                                ));
                            }
                            scaled = true;
                        },
                        ControlWord::PictureBitmap(parameter) => {
                            if data_started || bitmap.bitmap_source || parameter.is_some() {
                                return Err(crate::Error::MalformedDocument(
                                    "RTF picbmp is duplicated, parameterized, or late".to_string(),
                                ));
                            }
                            bitmap.bitmap_source = true;
                        },
                        ControlWord::PictureBitsPerPixel(value) => {
                            if data_started || bitmap.bits_per_pixel.is_some() {
                                return Err(crate::Error::MalformedDocument(
                                    "RTF picbpp is duplicated or late".to_string(),
                                ));
                            }
                            bitmap.bits_per_pixel =
                                Some(Self::positive_picture_u16(*value, "picbpp")?);
                        },
                        ControlWord::WindowsBitmapBitsPerPixel(value) => {
                            if data_started || bitmap.windows_bits_per_pixel.is_some() {
                                return Err(crate::Error::MalformedDocument(
                                    "RTF wbmbitspixel is duplicated or late".to_string(),
                                ));
                            }
                            bitmap.windows_bits_per_pixel =
                                Some(Self::positive_picture_u16(*value, "wbmbitspixel")?);
                        },
                        ControlWord::WindowsBitmapPlanes(value) => {
                            if data_started || bitmap.planes.is_some() {
                                return Err(crate::Error::MalformedDocument(
                                    "RTF wbmplanes is duplicated or late".to_string(),
                                ));
                            }
                            bitmap.planes = Some(Self::positive_picture_u16(*value, "wbmplanes")?);
                        },
                        ControlWord::WindowsBitmapWidthBytes(value) => {
                            if data_started || bitmap.width_bytes.is_some() {
                                return Err(crate::Error::MalformedDocument(
                                    "RTF wbmwidthbytes is duplicated or late".to_string(),
                                ));
                            }
                            let value = value.ok_or_else(|| {
                                crate::Error::MalformedDocument(
                                    "RTF wbmwidthbytes requires a parameter".to_string(),
                                )
                            })?;
                            bitmap.width_bytes = Some(
                                u32::try_from(value)
                                    .ok()
                                    .filter(|value| *value != 0)
                                    .ok_or_else(|| {
                                        crate::Error::MalformedDocument(
                                            "RTF wbmwidthbytes must be positive".to_string(),
                                        )
                                    })?,
                            );
                        },
                        ControlWord::PictureCropLeft(value) => Self::set_picture_crop(
                            &mut crop.left,
                            *value,
                            data_started,
                            "piccropl",
                        )?,
                        ControlWord::PictureCropRight(value) => Self::set_picture_crop(
                            &mut crop.right,
                            *value,
                            data_started,
                            "piccropr",
                        )?,
                        ControlWord::PictureCropTop(value) => {
                            Self::set_picture_crop(
                                &mut crop.top,
                                *value,
                                data_started,
                                "piccropt",
                            )?;
                        },
                        ControlWord::PictureCropBottom(value) => Self::set_picture_crop(
                            &mut crop.bottom,
                            *value,
                            data_started,
                            "piccropb",
                        )?,
                        ControlWord::BlipTag(value) => {
                            if data_started || blip_tag.is_some() || identity_stage > 1 {
                                return Err(crate::Error::MalformedDocument(
                                    "RTF bliptag is duplicated, late, or out of order".to_string(),
                                ));
                            }
                            blip_tag = Some(*value);
                            identity_stage = 1;
                        },
                        ControlWord::BlipUnitsPerInch(value) => {
                            if data_started || blip_upi.is_some() || identity_stage > 2 {
                                return Err(crate::Error::MalformedDocument(
                                    "RTF blipupi is duplicated, late, or out of order".to_string(),
                                ));
                            }
                            // Word writes negative `\blipupiN` values;
                            // LibreOffice does not read the control at all.
                            // A value outside 1..=65535 is ignored.
                            match u16::try_from(*value) {
                                Ok(value) if value != 0 => blip_upi = Some(value),
                                _ => {
                                    let offset = self.token_offset(self.pos);
                                    self.tolerance.record(
                                        crate::leniency::ParameterDefect::OutOfRangeValue,
                                        offset,
                                    );
                                },
                            }
                            identity_stage = 2;
                        },
                        ControlWord::BlipUid => {
                            return Err(crate::Error::MalformedDocument(
                                "RTF blipuid destination must be starred and grouped".to_string(),
                            ));
                        },
                        _ => self.mark_unknown_syntax()?,
                    }
                },
                Token::Text(text) => {
                    data_started |= Self::decode_picture_hex(text, &mut data, &mut high_nibble)?;
                    self.pos += 1;
                },
                Token::Binary(bytes) => {
                    data_started = true;
                    if high_nibble.is_some() {
                        return Err(crate::Error::MalformedDocument(
                            "RTF picture binary payload splits a hexadecimal byte".to_string(),
                        ));
                    }
                    Self::reserve_picture_payload(&mut data, bytes.len())?;
                    data.extend_from_slice(bytes);
                    self.pos += 1;
                },
                Token::OpenBrace => {
                    if matches!(
                        self.tokens.get(self.pos..self.pos + 3),
                        Some([
                            Token::OpenBrace,
                            Token::Control(ControlWord::IgnorableDestination),
                            Token::Control(ControlWord::BlipUid),
                        ])
                    ) {
                        if data_started || blip_uid.is_some() {
                            return Err(crate::Error::MalformedDocument(
                                "RTF blipuid is duplicated or occurs after picture data"
                                    .to_string(),
                            ));
                        }
                        blip_uid = Some(self.parse_picture_uid()?);
                        identity_stage = 3;
                    } else if matches!(
                        self.tokens.get(self.pos..self.pos + 2),
                        Some([Token::OpenBrace, Token::Control(ControlWord::BlipUid)])
                    ) {
                        return Err(crate::Error::MalformedDocument(
                            "RTF blipuid destination must be starred".to_string(),
                        ));
                    } else {
                        self.mark_unknown_syntax()?;
                        self.skip_group()?;
                    }
                },
            }
        }

        if high_nibble.is_some() {
            return Err(crate::Error::MalformedDocument(
                "RTF picture contains an odd number of hexadecimal digits".to_string(),
            ));
        }

        if data.is_empty() {
            // Keep an explicit content-free marker instead of silently
            // dropping an empty picture destination from the model.
            self.mark_unknown_syntax()?;
        } else {
            // If type not specified, try to detect from data
            if image_type == super::super::super::picture::ImageType::Unknown {
                image_type = super::super::super::picture::detect_image_type(&data);
            }

            // Allocate in arena and create picture
            let data_alloc = self.arena.alloc_slice_copy(&data);
            let mut picture =
                super::super::super::picture::Picture::new(image_type, Cow::Borrowed(data_alloc));
            picture.metafile_mode = metafile_mode;
            picture.width = width;
            picture.height = height;
            picture.goal_width = goal_width;
            picture.goal_height = goal_height;
            picture.scale_x = scale_x;
            picture.scale_y = scale_y;
            picture.scaled = scaled;
            picture.crop = crop;
            picture.bitmap = bitmap;
            if blip_tag.is_some() || blip_upi.is_some() || blip_uid.is_some() {
                let identity = super::super::super::picture::PictureIdentity {
                    tag: blip_tag,
                    units_per_inch: blip_upi,
                    uid: blip_uid.map(|uid| Cow::Borrowed(self.arena.alloc_slice_copy(&uid))),
                };
                identity.validate()?;
                picture.identity = Some(identity);
            }

            picture.shape_properties = shape_properties;
            picture.validate()?;
            self.pictures.push(picture);
        }

        Ok(())
    }

    fn decode_picture_hex(
        text: &str,
        data: &mut Vec<u8>,
        high_nibble: &mut Option<u8>,
    ) -> crate::Result<bool> {
        // Account for the complete token before decoding it. The payload limit
        // also takes precedence over a malformed digit later in the same token.
        let digits = text
            .bytes()
            .filter(|byte| !byte.is_ascii_whitespace())
            .count();
        Self::reserve_picture_payload(data, (digits + usize::from(high_nibble.is_some())) / 2)?;

        let mut bytes = text.trim_ascii().as_bytes();
        let contiguous = digits == bytes.len();
        // Finish a byte split across tokens before pairing adjacent digits.
        if let (Some(high), [low, rest @ ..]) = (*high_nibble, bytes) {
            let low = hex_value(*low);
            if low > 15 {
                return Err(invalid_picture_hex());
            }
            data.push((high << 4) | low);
            *high_nibble = None;
            bytes = rest;
        }

        if contiguous {
            let (pairs, tail) = bytes.as_chunks::<2>();
            Self::decode_picture_pairs(pairs, data)?;
            bytes = tail;
        } else {
            // Run lengths can vary within a single token. Skip whitespace
            // only where a pair encounters it, without scanning runs twice.
            while let [first, second, rest @ ..] = bytes {
                let high = hex_value(*first);
                let low = hex_value(*second);
                if high | low <= 15 {
                    data.push((high << 4) | low);
                    bytes = rest;
                } else if high == HEX_SPACE {
                    bytes = bytes.trim_ascii_start();
                } else if low == HEX_SPACE && high <= 15 {
                    // An odd run ends halfway through this byte.
                    let [next, tail @ ..] = rest.trim_ascii_start() else {
                        return Err(invalid_picture_hex());
                    };
                    let low = hex_value(*next);
                    if low > 15 {
                        return Err(invalid_picture_hex());
                    }
                    data.push((high << 4) | low);
                    bytes = tail;
                } else {
                    return Err(invalid_picture_hex());
                }
            }
        }
        if let [last] = bytes {
            let high = hex_value(*last);
            if high > 15 {
                return Err(invalid_picture_hex());
            }
            *high_nibble = Some(high);
        }
        Ok(digits != 0)
    }

    // Isolate the bulk loop so the compiler can unroll it independently
    // of the whitespace and nibble handling in decode_picture_hex.
    #[inline(never)]
    fn decode_picture_pairs(pairs: &[[u8; 2]], data: &mut Vec<u8>) -> crate::Result<()> {
        // One validity branch per chunk, independent of the mix of digits
        // and letters in the encoded image.
        for chunk in pairs.chunks(32) {
            let mut flags = 0;
            data.extend(chunk.iter().map(|&[hi, lo]| {
                let high = hex_value(hi);
                let low = hex_value(lo);
                flags |= high | low;
                (high << 4) | low
            }));
            if flags > 15 {
                return Err(invalid_picture_hex());
            }
        }
        Ok(())
    }

    fn reserve_picture_payload(data: &mut Vec<u8>, additional: usize) -> crate::Result<()> {
        Self::reserve_picture_payload_with_limit(
            data,
            additional,
            MAX_PICTURE_DATA_BYTES,
            "RTF picture data",
        )
    }

    fn reserve_picture_payload_with_limit(
        data: &mut Vec<u8>,
        additional: usize,
        limit: usize,
        resource: &'static str,
    ) -> crate::Result<()> {
        let remaining = limit.saturating_sub(data.len());
        if additional > remaining {
            return Err(crate::Error::LimitExceeded {
                resource,
                observed: data.len().saturating_add(additional),
                limit,
            });
        }
        data.try_reserve_exact(additional)
            .map_err(|_err| crate::Error::AllocationFailed {
                resource,
                requested: data.len().saturating_add(additional),
            })?;
        Ok(())
    }

    pub(super) fn positive_picture_u16(value: Option<i32>, name: &str) -> crate::Result<u16> {
        value
            .and_then(|value| u16::try_from(value).ok())
            .filter(|value| *value != 0)
            .ok_or_else(|| {
                crate::Error::MalformedDocument(format!(
                    "RTF {name} must have a positive 16-bit parameter"
                ))
            })
    }

    pub(super) fn set_picture_crop(
        slot: &mut Option<i32>,
        value: Option<i32>,
        data_started: bool,
        name: &str,
    ) -> crate::Result<()> {
        if data_started || slot.is_some() {
            return Err(crate::Error::MalformedDocument(format!(
                "RTF {name} is duplicated or occurs after picture data"
            )));
        }
        *slot = Some(value.ok_or_else(|| {
            crate::Error::MalformedDocument(format!("RTF {name} requires a parameter"))
        })?);
        Ok(())
    }

    pub(super) fn scan_picture_shape_properties(
        &mut self,
    ) -> crate::Result<Option<crate::PictureShapeProperties<'a>>> {
        let original_pos = self.pos;
        let result = self.scan_picture_shape_properties_inner();
        self.pos = original_pos;
        result
    }

    pub(super) fn scan_picture_shape_properties_inner(
        &mut self,
    ) -> crate::Result<Option<crate::PictureShapeProperties<'a>>> {
        let mut index = self.pos + 1;
        let mut depth = 0usize;
        let mut properties = None;
        let mut saw_picture_content = false;
        while index < self.tokens.len() {
            match self.tokens.get(index) {
                Some(Token::OpenBrace) if depth == 0 => {
                    let starred = matches!(
                        self.tokens.get(index + 1),
                        Some(Token::Control(ControlWord::IgnorableDestination))
                    );
                    let control_index = index + if starred { 2 } else { 1 };
                    if matches!(
                        self.tokens.get(control_index),
                        Some(Token::Control(ControlWord::PictureProperties(_)))
                    ) {
                        if !starred {
                            return Err(crate::Error::MalformedDocument(
                                "RTF picprop destination must be starred".to_string(),
                            ));
                        }
                        if properties.is_some() {
                            return Err(crate::Error::MalformedDocument(
                                "RTF picture contains multiple picprop destinations".to_string(),
                            ));
                        }
                        if saw_picture_content {
                            return Err(crate::Error::MalformedDocument(
                                "RTF picprop must precede picture payload data".to_string(),
                            ));
                        }
                        self.pos = index;
                        properties = Some(self.parse_picture_shape_properties()?);
                        index = self.pos;
                        continue;
                    }
                    depth = 1;
                    index += 1;
                },
                Some(Token::OpenBrace) => {
                    if depth >= MAX_GROUP_NESTING_DEPTH {
                        return Err(crate::Error::LimitExceeded {
                            resource: "RTF picture group nesting depth",
                            observed: depth.saturating_add(1),
                            limit: MAX_GROUP_NESTING_DEPTH,
                        });
                    }
                    depth += 1;
                    index += 1;
                },
                Some(Token::CloseBrace) if depth == 0 => break,
                Some(Token::CloseBrace) => {
                    depth -= 1;
                    index += 1;
                },
                Some(Token::Control(ControlWord::PictureProperties(_))) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF picprop destination must be a direct child group of pict".to_string(),
                    ));
                },
                Some(Token::Text(value))
                    if value.bytes().all(|byte| byte.is_ascii_whitespace()) =>
                {
                    index += 1;
                },
                Some(Token::Text(_) | Token::Binary(_)) => {
                    if depth == 0 {
                        saw_picture_content = true;
                    }
                    index += 1;
                },
                Some(_) => {
                    index += 1;
                },
                None => return Err(crate::Error::UnexpectedEof),
            }
        }
        // An empty destination still counts for duplicate and ordering checks.
        let properties = properties.filter(|p| p.shape_id.is_some() || !p.properties.is_empty());
        if let Some(properties) = &properties {
            properties.validate()?;
        }
        Ok(properties)
    }

    pub(super) fn parse_picture_shape_properties(
        &mut self,
    ) -> crate::Result<crate::PictureShapeProperties<'a>> {
        if !matches!(self.tokens.get(self.pos), Some(Token::OpenBrace))
            || !matches!(
                self.tokens.get(self.pos + 1),
                Some(Token::Control(ControlWord::IgnorableDestination))
            )
        {
            return Err(crate::Error::MalformedDocument(
                "invalid RTF picprop destination".to_string(),
            ));
        }
        match self.tokens.get(self.pos + 2) {
            Some(Token::Control(ControlWord::PictureProperties(None))) => self.pos += 3,
            Some(Token::Control(ControlWord::PictureProperties(Some(_)))) => {
                return Err(crate::Error::MalformedDocument(
                    "RTF picprop destination must not have a parameter".to_string(),
                ));
            },
            _ => {
                return Err(crate::Error::MalformedDocument(
                    "invalid RTF picprop destination".to_string(),
                ));
            },
        }

        let mut result = crate::PictureShapeProperties::default();
        while self.pos < self.tokens.len() {
            match self.tokens.get(self.pos) {
                Some(Token::Text(value))
                    if value.bytes().all(|byte| byte.is_ascii_whitespace()) =>
                {
                    self.pos += 1;
                },
                Some(Token::Control(ControlWord::PictureShapeId(Some(value)))) => {
                    if result.shape_id.replace(*value).is_some() || !result.properties.is_empty() {
                        return Err(crate::Error::MalformedDocument(
                            "RTF shplid must occur at most once before picture properties"
                                .to_string(),
                        ));
                    }
                    self.pos += 1;
                },
                Some(Token::Control(ControlWord::PictureShapeId(None))) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF shplid requires a parameter".to_string(),
                    ));
                },
                Some(Token::OpenBrace)
                    if matches!(
                        self.tokens.get(self.pos + 1),
                        Some(Token::Control(ControlWord::ShapeProperty))
                    ) =>
                {
                    if result.properties.len() >= crate::MAX_PICTURE_SHAPE_PROPERTIES {
                        return Err(crate::Error::LimitExceeded {
                            resource: "RTF picture shape properties",
                            observed: result.properties.len().saturating_add(1),
                            limit: crate::MAX_PICTURE_SHAPE_PROPERTIES,
                        });
                    }
                    result.properties.push(self.parse_picture_shape_property()?);
                },
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    return Ok(result);
                },
                Some(_) => {
                    return Err(crate::Error::MalformedDocument(
                        "invalid content or ordering in RTF picprop destination".to_string(),
                    ));
                },
                None => return Err(crate::Error::UnexpectedEof),
            }
        }
        Err(crate::Error::UnexpectedEof)
    }

    pub(super) fn parse_picture_shape_property(
        &mut self,
    ) -> crate::Result<crate::ShapeProperty<'a>> {
        self.pos += 2; // opening brace and \sp
        self.skip_picture_property_whitespace();
        let name = self.parse_picture_property_text(ControlWord::ShapePropertyName, "sn")?;
        self.skip_picture_property_whitespace();
        let (value, binary_value) = self.parse_picture_property_value()?;
        self.skip_picture_property_whitespace();
        let theme_value = if matches!(
            self.tokens.get(self.pos..self.pos + 3),
            Some([
                Token::OpenBrace,
                Token::Control(ControlWord::IgnorableDestination),
                Token::Control(ControlWord::ShapeThemeValue(_)),
            ])
        ) {
            let value = self.parse_shape_theme_value()?;
            self.skip_picture_property_whitespace();
            Some(value)
        } else {
            None
        };
        if !matches!(self.tokens.get(self.pos), Some(Token::CloseBrace)) {
            return Err(crate::Error::MalformedDocument(
                "RTF picture sp must contain one sn, one sv, and at most one trailing hsv"
                    .to_string(),
            ));
        }
        self.pos += 1;
        Ok(crate::ShapeProperty {
            name: Cow::Borrowed(self.arena.alloc_str(&name)),
            value: Cow::Borrowed(self.arena.alloc_str(&value)),
            binary_value: binary_value.map(Cow::Owned),
            theme_value,
            hyperlink: None,
        })
    }

    pub(super) fn parse_picture_property_value(
        &mut self,
    ) -> crate::Result<(String, Option<Vec<u8>>)> {
        if !matches!(self.tokens.get(self.pos), Some(Token::OpenBrace))
            || !matches!(
                self.tokens.get(self.pos + 1),
                Some(Token::Control(ControlWord::ShapePropertyValue))
            )
        {
            return Err(crate::Error::MalformedDocument(
                "RTF picture sp requires an unstarred sv destination".to_string(),
            ));
        }
        self.pos += 2;
        let mut text = String::new();
        let mut binary_value = None;
        loop {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    if binary_value.is_some() && !text.trim().is_empty() {
                        return Err(crate::Error::MalformedDocument(
                            "RTF picture property cannot mix scalar and binary values".to_string(),
                        ));
                    }
                    return Ok((text.trim().to_string(), binary_value));
                },
                Some(Token::OpenBrace)
                    if matches!(
                        self.tokens.get(self.pos + 1),
                        Some(Token::Control(ControlWord::IgnorableDestination))
                    ) && matches!(
                        self.tokens.get(self.pos + 2),
                        Some(Token::Control(ControlWord::ShapeBinaryValue(_)))
                    ) =>
                {
                    if binary_value.is_some() || !text.trim().is_empty() {
                        return Err(crate::Error::MalformedDocument(
                            "RTF svb must be the only picture property value".to_string(),
                        ));
                    }
                    binary_value = Some(self.parse_shape_binary_value()?);
                },
                Some(Token::OpenBrace) => {
                    return Err(crate::Error::MalformedDocument(
                        "nested groups are not allowed in RTF picture sv".to_string(),
                    ));
                },
                Some(Token::Control(ControlWord::Unicode(code))) if binary_value.is_none() => {
                    text.push_str(&self.parse_destination_unicode_sequence(*code)?);
                },
                Some(Token::Control(control))
                    if binary_value.is_none() && control_symbol_text(control).is_some() =>
                {
                    text.push_str(control_symbol_text(control).unwrap_or_default());
                    self.pos += 1;
                },
                Some(Token::Text(value)) => {
                    text.push_str(&self.decode_transport_text(value)?);
                    self.pos += 1;
                },
                Some(_) => {
                    return Err(crate::Error::MalformedDocument(
                        "active controls are not allowed in RTF picture sv".to_string(),
                    ));
                },
                None => return Err(crate::Error::UnexpectedEof),
            }
        }
    }

    /// Parse the `\hl` shape-hyperlink group inside a shape property.
    ///
    /// Expects `self.pos` at the group's opening brace and consumes tokens
    /// through its closing brace. The `\hlloc`, `\hlsrc`, and `\hlfr` string
    /// groups may appear in any order (RTF "Hyperlink Property for Shapes").
    pub(super) fn parse_shape_hyperlink_destination(
        &mut self,
    ) -> crate::Result<crate::ShapeHyperlink<'a>> {
        self.pos += 2; // opening brace and hl control
        let mut hyperlink = crate::ShapeHyperlink::default();
        loop {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    break;
                },
                Some(Token::OpenBrace) => {
                    let slot = match self.tokens.get(self.pos + 1) {
                        Some(Token::Control(ControlWord::ShapeHyperlinkLocation)) => {
                            &mut hyperlink.location
                        },
                        Some(Token::Control(ControlWord::ShapeHyperlinkSource)) => {
                            &mut hyperlink.source
                        },
                        Some(Token::Control(ControlWord::ShapeHyperlinkFriendlyName)) => {
                            &mut hyperlink.friendly_name
                        },
                        _ => {
                            return Err(crate::Error::MalformedDocument(
                                "RTF hl may contain only hlloc, hlsrc, and hlfr destinations"
                                    .to_string(),
                            ));
                        },
                    };
                    if slot.is_some() {
                        return Err(crate::Error::MalformedDocument(
                            "duplicate RTF shape-hyperlink string destination".to_string(),
                        ));
                    }
                    *slot = Some(self.parse_shape_hyperlink_string()?);
                },
                Some(Token::Text(text)) if text.trim().is_empty() => {
                    self.pos += 1;
                },
                _ => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF hl contains ungrouped, binary, or active data".to_string(),
                    ));
                },
            }
        }
        hyperlink.validate()?;
        Ok(hyperlink)
    }

    /// Parse one `\hlloc`/`\hlsrc`/`\hlfr` string destination group;
    /// `self.pos` is at its opening brace.
    pub(super) fn parse_shape_hyperlink_string(&mut self) -> crate::Result<Cow<'a, str>> {
        self.pos += 2; // opening brace and destination control
        let mut value = String::new();
        let mut unicode_skip = self.current_state()?.unicode_skip.max(0).cast_unsigned() as usize;
        let mut fallback_skip = 0usize;
        loop {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    break;
                },
                None => return Err(crate::Error::UnexpectedEof),
                _ => {
                    if !self.consume_destination_text_token(
                        &mut value,
                        &mut unicode_skip,
                        &mut fallback_skip,
                        "shape-hyperlink string",
                    )? {
                        return Err(crate::Error::MalformedDocument(
                            "RTF shape-hyperlink string destination contains grouped, binary, or active data"
                                .to_string(),
                        ));
                    }
                    if value.len() > crate::shape::MAX_SHAPE_HYPERLINK_BYTES {
                        return Err(crate::Error::LimitExceeded {
                            resource: "RTF shape-hyperlink string bytes",
                            observed: value.len(),
                            limit: crate::shape::MAX_SHAPE_HYPERLINK_BYTES,
                        });
                    }
                },
            }
        }
        Ok(Cow::Owned(value.trim_end_matches(['\r', '\n']).to_string()))
    }

    pub(super) fn skip_picture_property_whitespace(&mut self) {
        while matches!(
            self.tokens.get(self.pos),
            Some(Token::Text(value)) if value.bytes().all(|byte| byte.is_ascii_whitespace())
        ) {
            self.pos += 1;
        }
    }

    pub(super) fn parse_picture_property_text(
        &mut self,
        expected: ControlWord<'_>,
        name: &str,
    ) -> crate::Result<String> {
        if !matches!(self.tokens.get(self.pos), Some(Token::OpenBrace))
            || self.tokens.get(self.pos + 1) != Some(&Token::Control(expected))
        {
            return Err(crate::Error::MalformedDocument(format!(
                "RTF picture sp requires an unstarred {name} destination"
            )));
        }
        self.pos += 2;
        let mut text = String::new();
        loop {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    return Ok(text.trim().to_string());
                },
                Some(Token::OpenBrace) => {
                    return Err(crate::Error::MalformedDocument(format!(
                        "nested groups are not allowed in RTF picture {name}"
                    )));
                },
                Some(Token::Control(ControlWord::Unicode(code))) => {
                    text.push_str(&self.parse_destination_unicode_sequence(*code)?);
                },
                Some(Token::Control(control)) if control_symbol_text(control).is_some() => {
                    text.push_str(control_symbol_text(control).unwrap_or_default());
                    self.pos += 1;
                },
                Some(Token::Text(value)) => {
                    text.push_str(&self.decode_transport_text(value)?);
                    self.pos += 1;
                },
                Some(_) => {
                    return Err(crate::Error::MalformedDocument(format!(
                        "active controls are not allowed in RTF picture {name}"
                    )));
                },
                None => return Err(crate::Error::UnexpectedEof),
            }
        }
    }

    pub(super) fn parse_picture_uid(&mut self) -> crate::Result<Vec<u8>> {
        self.pos += 3; // opening brace, ignorable marker, and blipuid
        let mut bytes = Vec::with_capacity(16);
        let mut high_nibble = None;
        loop {
            match self.tokens.get(self.pos) {
                Some(Token::CloseBrace) => {
                    self.pos += 1;
                    if high_nibble.is_some() {
                        return Err(crate::Error::MalformedDocument(
                            "RTF blipuid contains an odd number of hexadecimal digits".to_string(),
                        ));
                    }
                    if !bytes.is_empty() && bytes.len() != 16 {
                        return Err(crate::Error::MalformedDocument(
                            "RTF blipuid must contain exactly 16 bytes or be empty".to_string(),
                        ));
                    }
                    return Ok(bytes);
                },
                Some(Token::Text(text)) => {
                    for byte in text.bytes().filter(|byte| !byte.is_ascii_whitespace()) {
                        let nibble = Self::hex_nibble(byte).ok_or_else(|| {
                            crate::Error::MalformedDocument(
                                "RTF blipuid contains a non-hexadecimal character".to_string(),
                            )
                        })?;
                        if let Some(high) = high_nibble.take() {
                            bytes.push((high << 4) | nibble);
                            if bytes.len() > 16 {
                                return Err(crate::Error::MalformedDocument(
                                    "RTF blipuid exceeds 16 bytes".to_string(),
                                ));
                            }
                        } else {
                            high_nibble = Some(nibble);
                        }
                    }
                    self.pos += 1;
                },
                Some(Token::OpenBrace | Token::Control(_) | Token::Binary(_)) => {
                    return Err(crate::Error::MalformedDocument(
                        "RTF blipuid contains active, nested, or binary content".to_string(),
                    ));
                },
                None => return Err(crate::Error::UnexpectedEof),
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::Parser;

    #[test]
    fn picture_hex_matches_all_byte_values_across_chunk_and_token_boundaries() {
        use std::fmt::Write as _;

        let expected: Vec<_> = (0..=255_u8).collect();
        let mut hex = String::new();
        for &byte in &expected {
            write!(hex, "{:X}{:x}", byte >> 4, byte & 15).unwrap();
        }
        let mut data = Vec::new();
        let mut high = None;
        for chunk in hex.as_bytes().chunks(67) {
            let token = std::str::from_utf8(chunk).unwrap();
            assert!(Parser::decode_picture_hex(token, &mut data, &mut high).unwrap());
            assert!(!Parser::decode_picture_hex(" \r\n\t", &mut data, &mut high).unwrap());
        }
        assert_eq!(high, None);
        assert_eq!(data, expected);
        let package =
            crate::Package::parse(&format!(r"{{\rtf1{{\pict\pngblip\picw1\pich1 {hex}}}}}"))
                .unwrap();
        assert_eq!(package.pictures()[0].data(), expected);
        for offset in [0, 1, 62, 63, 64, 65, hex.len() - 1] {
            let mut bad = hex.clone();
            bad.replace_range(offset..offset + 1, "g");
            assert!(matches!(
                Parser::decode_picture_hex(&bad, &mut Vec::new(), &mut None),
                Err(crate::Error::MalformedDocument(_))
            ));
        }
    }

    #[test]
    fn contiguous_and_spaced_hex_share_nibbles_and_validation() {
        let mut high = None;
        let mut data = Vec::new();
        for token in [" A ", "", "\r\n", "bCd", "  E  F0  1 ", "ff "] {
            Parser::decode_picture_hex(token, &mut data, &mut high).unwrap();
        }
        assert_eq!(data, [0xab, 0xcd, 0xef, 0x01, 0xff]);
        assert_eq!(high, None);
        for token in [" 00xz ", "00 xz", "\r\n00x\n"] {
            assert!(matches!(
                Parser::decode_picture_hex(token, &mut Vec::new(), &mut None),
                Err(crate::Error::MalformedDocument(_))
            ));
        }
    }

    #[test]
    fn sparse_picture_separators_keep_nibble_pairs_and_validate_each_block() {
        for width in [16, 17, 31, 32, 63, 64, 65, 127, 128] {
            let digits = "ab".repeat(width);
            let (first, last) = digits.split_at(width);
            for separator in [" ", "\n", "\t", "\r\n"] {
                let mut data = Vec::new();
                let mut high = None;
                let text = format!("{first}{separator}{last}");
                Parser::decode_picture_hex(&text, &mut data, &mut high).unwrap();
                assert_eq!(data, vec![0xab; width]);
                assert_eq!(high, None);
            }
            for bad in ["\0", "\u{b}", "X", "é"] {
                let text = format!("{first}{bad} {last}");
                assert!(matches!(
                    Parser::decode_picture_hex(&text, &mut Vec::new(), &mut None),
                    Err(crate::Error::MalformedDocument(_))
                ));
            }
        }
    }

    #[test]
    fn uneven_hex_runs_keep_pairs_across_whitespace_and_token_boundaries() {
        let expected: Vec<_> = (0..=255_u8).cycle().take(1024).collect();
        let hex: String = expected.iter().map(|b| format!("{b:02X}")).collect();
        for widths in [[24, 8], [14, 18], [8, 2], [3, 5], [1, 63], [30, 30]] {
            let mut text = String::new();
            let mut rest = hex.as_str();
            for width in widths.into_iter().cycle() {
                let (part, tail) = rest.split_at(width.min(rest.len()));
                text.push_str(part);
                if tail.is_empty() {
                    break;
                }
                text.push_str(" \t\r\n");
                rest = tail;
            }
            for size in [text.len(), 31, 127] {
                let mut data = Vec::new();
                let mut high = None;
                for token in text.as_bytes().chunks(size) {
                    Parser::decode_picture_hex(
                        std::str::from_utf8(token).unwrap(),
                        &mut data,
                        &mut high,
                    )
                    .unwrap();
                }
                assert_eq!(data, expected);
                assert_eq!(high, None);
            }
        }
        for malformed in ["f  G", "1G 23", "a \t\u{b}0", "xx 00", "0 1 2 !"] {
            assert!(matches!(
                Parser::decode_picture_hex(malformed, &mut Vec::new(), &mut None),
                Err(crate::Error::MalformedDocument(_))
            ));
        }
    }

    #[test]
    fn short_hex_runs_preserve_bytes_carries_and_invalid_digits() {
        let expected: Vec<_> = (0..=255_u8).cycle().take(4096).collect();
        let hex: String = expected.iter().map(|b| format!("{b:02x}")).collect();
        for width in [1, 2, 3, 8, 31, 64, 127] {
            let spaced = hex
                .as_bytes()
                .chunks(width)
                .map(|part| std::str::from_utf8(part).unwrap())
                .collect::<Vec<_>>()
                .join(" \t\r\n");
            let mut data = Vec::new();
            let mut high = None;
            for token in spaced.as_bytes().chunks(257) {
                Parser::decode_picture_hex(
                    std::str::from_utf8(token).unwrap(),
                    &mut data,
                    &mut high,
                )
                .unwrap();
            }
            assert_eq!(data, expected);
            assert_eq!(high, None);
        }
        for bad in ["0q 01", "00 q1", "00 0q", "00 q", "0\u{b} 00"] {
            assert!(matches!(
                Parser::decode_picture_hex(bad, &mut Vec::new(), &mut None),
                Err(crate::Error::MalformedDocument(_))
            ));
        }
    }

    #[test]
    fn picture_payload_capacity_rejects_one_over_before_reserving() {
        let mut data = vec![0_u8, 1_u8];
        assert!(Parser::reserve_picture_payload_with_limit(&mut data, 0, 2, "picture").is_ok());
        assert!(Parser::reserve_picture_payload_with_limit(&mut data, 1, 2, "picture").is_err());
    }
}
