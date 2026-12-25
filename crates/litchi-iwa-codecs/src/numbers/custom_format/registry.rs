use super::{
    ARCHIVE_CONDITIONS_FIELD, Budget, CustomConditionSnapshot, CustomFormatSnapshot,
    CustomFormatWrite, DecodeError, LIST_CUSTOM_FORMATS_FIELD, LIST_UUIDS_FIELD, Uuid, decode_uuid,
    next_raw_field, scan_condition, scan_custom_format,
};

/// A source-borrowed custom-format registry entry.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct CustomFormatListEntry<'source> {
    uuid: Uuid,
    custom_format: CustomFormatSnapshot<'source>,
}

impl<'source> CustomFormatListEntry<'source> {
    #[must_use]
    pub const fn uuid(self) -> Uuid {
        self.uuid
    }

    #[must_use]
    pub const fn custom_format(self) -> CustomFormatSnapshot<'source> {
        self.custom_format
    }

    #[must_use]
    pub const fn format(self) -> CustomFormatSnapshot<'source> {
        self.custom_format
    }
}

/// A source-borrowed custom-format registry.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct CustomFormatListSnapshot<'source> {
    pub(super) source: &'source [u8],
    pub(super) uuid_count: usize,
    pub(super) format_count: usize,
}

impl<'source> CustomFormatListSnapshot<'source> {
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }

    #[must_use]
    pub const fn uuid_count(self) -> usize {
        self.uuid_count
    }

    #[must_use]
    pub const fn custom_format_count(self) -> usize {
        self.format_count
    }

    #[must_use]
    pub const fn format_count(self) -> usize {
        self.format_count
    }

    /// Iterate UUIDs in native wire order without materialising a vector.
    #[must_use]
    pub fn uuids(self) -> UuidIter<'source> {
        UuidIter {
            source: self.source,
            cursor: 0,
        }
    }

    /// Iterate custom archives in native wire order without materialising a
    /// vector.
    #[must_use]
    pub fn custom_formats(self) -> CustomFormatIter<'source> {
        CustomFormatIter {
            source: self.source,
            cursor: 0,
        }
    }

    /// Compatibility spelling for [`Self::custom_formats`].
    #[must_use]
    pub fn formats(self) -> CustomFormatIter<'source> {
        self.custom_formats()
    }

    /// Iterate UUID/archive pairs by advancing two borrowed source routers.
    #[must_use]
    pub fn entries(self) -> CustomFormatListEntryIter<'source> {
        CustomFormatListEntryIter {
            uuids: self.uuids(),
            formats: self.custom_formats(),
        }
    }
}

/// A borrowed list writer.  The two slices must have equal length.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct CustomFormatListWrite<'source, 'items> {
    pub(super) uuids: &'items [Uuid],
    pub(super) custom_formats: &'items [CustomFormatWrite<'source, 'items>],
}

impl<'source, 'items> CustomFormatListWrite<'source, 'items> {
    /// Construct a list writer from parallel UUID/archive slices.
    #[must_use]
    pub const fn new(
        uuids: &'items [Uuid],
        custom_formats: &'items [CustomFormatWrite<'source, 'items>],
    ) -> Self {
        Self {
            uuids,
            custom_formats,
        }
    }

    #[must_use]
    pub const fn uuids(self) -> &'items [Uuid] {
        self.uuids
    }

    #[must_use]
    pub const fn custom_formats(self) -> &'items [CustomFormatWrite<'source, 'items>] {
        self.custom_formats
    }
}

/// Iterator over source-borrowed UUIDs.
#[derive(Debug, Clone, Copy)]
pub struct UuidIter<'source> {
    source: &'source [u8],
    cursor: usize,
}

impl<'source> Iterator for UuidIter<'source> {
    type Item = Result<Uuid, DecodeError>;

    fn next(&mut self) -> Option<Self::Item> {
        loop {
            if self.cursor == self.source.len() {
                return None;
            }
            let field = match next_raw_field(self.source, &mut self.cursor) {
                Ok(Some(field)) => field,
                Ok(None) => return None,
                Err(error) => return Some(Err(error)),
            };
            if field.number == LIST_UUIDS_FIELD {
                let Some(payload) = field.payload else {
                    return Some(Err(DecodeError::invalid()));
                };
                return Some(decode_uuid(payload));
            }
        }
    }
}

/// Iterator over source-borrowed custom archives.
#[derive(Debug, Clone, Copy)]
pub struct CustomFormatIter<'source> {
    source: &'source [u8],
    cursor: usize,
}

impl<'source> Iterator for CustomFormatIter<'source> {
    type Item = Result<CustomFormatSnapshot<'source>, DecodeError>;

    fn next(&mut self) -> Option<Self::Item> {
        loop {
            if self.cursor == self.source.len() {
                return None;
            }
            let field = match next_raw_field(self.source, &mut self.cursor) {
                Ok(Some(field)) => field,
                Ok(None) => return None,
                Err(error) => return Some(Err(error)),
            };
            if field.number == LIST_CUSTOM_FORMATS_FIELD {
                let Some(payload) = field.payload else {
                    return Some(Err(DecodeError::invalid()));
                };
                let mut budget = Budget::for_iterator(payload);
                return Some(scan_custom_format(payload, 0, 0, &mut budget));
            }
        }
    }
}

/// Iterator over source-borrowed conditions.
#[derive(Debug, Clone, Copy)]
pub struct CustomConditionIter<'source> {
    pub(super) source: &'source [u8],
    pub(super) cursor: usize,
    pub(super) expected_format_type: u32,
}

impl<'source> Iterator for CustomConditionIter<'source> {
    type Item = Result<CustomConditionSnapshot<'source>, DecodeError>;

    fn next(&mut self) -> Option<Self::Item> {
        loop {
            if self.cursor == self.source.len() {
                return None;
            }
            let field = match next_raw_field(self.source, &mut self.cursor) {
                Ok(Some(field)) => field,
                Ok(None) => return None,
                Err(error) => return Some(Err(error)),
            };
            if field.number == ARCHIVE_CONDITIONS_FIELD {
                let Some(payload) = field.payload else {
                    return Some(Err(DecodeError::invalid()));
                };
                let mut budget = Budget::for_iterator(payload);
                return Some(scan_condition(
                    payload,
                    0,
                    0,
                    self.expected_format_type,
                    &mut budget,
                ));
            }
        }
    }
}

/// Iterator over parallel UUID/archive entries.
#[derive(Debug, Clone, Copy)]
pub struct CustomFormatListEntryIter<'source> {
    uuids: UuidIter<'source>,
    formats: CustomFormatIter<'source>,
}

impl<'source> Iterator for CustomFormatListEntryIter<'source> {
    type Item = Result<CustomFormatListEntry<'source>, DecodeError>;

    fn next(&mut self) -> Option<Self::Item> {
        match (self.uuids.next(), self.formats.next()) {
            (None, None) => None,
            (Some(Ok(uuid)), Some(Ok(custom_format))) => Some(Ok(CustomFormatListEntry {
                uuid,
                custom_format,
            })),
            (Some(Err(error)), _) | (_, Some(Err(error))) => Some(Err(error)),
            _ => Some(Err(DecodeError::invalid())),
        }
    }
}

// ---------------------------------------------------------------------------
// Strict bounded scanners and Buffa parity
// ---------------------------------------------------------------------------

pub(super) fn list_uuid_payloads<'source>(source: &'source [u8]) -> UuidPayloadIter<'source> {
    UuidPayloadIter { source, cursor: 0 }
}

pub(super) fn list_format_payloads<'source>(source: &'source [u8]) -> FormatPayloadIter<'source> {
    FormatPayloadIter { source, cursor: 0 }
}

#[derive(Debug, Clone, Copy)]
pub(super) struct UuidPayloadIter<'source> {
    source: &'source [u8],
    cursor: usize,
}

impl<'source> Iterator for UuidPayloadIter<'source> {
    type Item = Result<&'source [u8], DecodeError>;

    fn next(&mut self) -> Option<Self::Item> {
        loop {
            let field = match next_raw_field(self.source, &mut self.cursor) {
                Ok(Some(field)) => field,
                Ok(None) => return None,
                Err(error) => return Some(Err(error)),
            };
            if field.number == LIST_UUIDS_FIELD {
                if field.wire != 2 {
                    return Some(Err(DecodeError::invalid()));
                }
                return Some(field.payload.ok_or_else(DecodeError::invalid));
            }
        }
    }
}

#[derive(Debug, Clone, Copy)]
pub(super) struct FormatPayloadIter<'source> {
    source: &'source [u8],
    cursor: usize,
}

impl<'source> Iterator for FormatPayloadIter<'source> {
    type Item = Result<&'source [u8], DecodeError>;

    fn next(&mut self) -> Option<Self::Item> {
        loop {
            let field = match next_raw_field(self.source, &mut self.cursor) {
                Ok(Some(field)) => field,
                Ok(None) => return None,
                Err(error) => return Some(Err(error)),
            };
            if field.number == LIST_CUSTOM_FORMATS_FIELD {
                if field.wire != 2 {
                    return Some(Err(DecodeError::invalid()));
                }
                return Some(field.payload.ok_or_else(DecodeError::invalid));
            }
        }
    }
}
