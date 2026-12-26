//! Workbook privacy, object display and protection flags.
//!
//! `BrtWbProp` holds the first two and `BrtBookProtection` the locks
//! ([MS-XLSB] 2.4.868 and 2.4.311).

use crate::package::error::Result;
use crate::raw::{Kind, Limits, Records, kind};

/// How a workbook displays shapes and embedded objects.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ShowObjects {
    /// Display each object.
    All,
    /// Display a placeholder for each object.
    Placeholders,
    /// Hide all objects.
    None,
}

/// Workbook flags. Read values are absent when the workbook has no record
/// for them. Absent fields of an edit leave the stored value alone.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct Flags {
    /// Remove personal information when Excel saves the workbook.
    pub filter_privacy: Option<bool>,
    /// Visibility of shapes and embedded objects.
    pub show_objects: Option<ShowObjects>,
    /// Restrict changes to the sheet catalog.
    pub lock_structure: Option<bool>,
    /// Restrict changes to the workbook windows.
    pub lock_windows: Option<bool>,
}

const FILTER_PRIVACY: u32 = 1 << 3;
const DISPLAY_SHIFT: u32 = 13;
const DISPLAY: u32 = 3 << DISPLAY_SHIFT;

impl Flags {
    pub(super) fn read(&mut self, kind: Kind, payload: &[u8]) {
        if kind == kind::WORKBOOK_PROP
            && let Some(bytes) = payload.first_chunk()
        {
            let flags = u32::from_le_bytes(*bytes);
            self.filter_privacy = Some(flags & FILTER_PRIVACY != 0);
            self.show_objects = match (flags & DISPLAY) >> DISPLAY_SHIFT {
                0 => Some(ShowObjects::All),
                1 => Some(ShowObjects::Placeholders),
                2 => Some(ShowObjects::None),
                _ => None,
            };
        } else if kind == kind::BOOK_PROTECTION
            && let Some(flags) = payload.get(4)
        {
            self.lock_structure = Some(flags & 1 != 0);
            self.lock_windows = Some(flags & 2 != 0);
        }
    }

    fn properties(self, mut flags: u32) -> u32 {
        if let Some(on) = self.filter_privacy {
            flags = (flags & !FILTER_PRIVACY) | if on { FILTER_PRIVACY } else { 0 };
        }
        if let Some(show) = self.show_objects {
            flags = (flags & !DISPLAY) | ((show as u32) << DISPLAY_SHIFT);
        }
        flags
    }

    fn locks(self, mut flags: u8) -> u8 {
        for (bit, lock) in [(1, self.lock_structure), (2, self.lock_windows)] {
            if let Some(on) = lock {
                flags = (flags & !bit) | if on { bit } else { 0 };
            }
        }
        flags
    }

    /// The workbook stream with these flags. A record is added only for a
    /// value that differs from its default.
    pub(crate) fn write(self, data: &[u8], limits: Limits) -> Result<Vec<u8>> {
        use crate::package::PackageError;
        let truncated = |_| PackageError::InvalidFormat("truncated workbook flags");
        let mut out = data.to_vec();
        let mut properties_at = None;
        let mut protection_at = None;
        let (mut properties, mut protection) = (false, false);
        let mut records = Records::new(data, limits);
        while let Some(record) = records.step() {
            let record = record?;
            let end = records.offset();
            let start = end - record.payload().len();
            match record.kind() {
                // [MS-XLSB] 2.1.7.61: version, sharing, properties,
                // protection, views and sheets, in this order.
                kind::BEGIN_BOOK | kind::FILE_VERSION | kind::FILE_SHARING => {
                    properties_at = Some(end);
                },
                kind::WORKBOOK_PROP => {
                    properties = true;
                    let bytes = out[start..end]
                        .first_chunk_mut()
                        .ok_or(())
                        .map_err(truncated)?;
                    *bytes = self.properties(u32::from_le_bytes(*bytes)).to_le_bytes();
                },
                kind::BEGIN_BOOK_VIEWS | kind::BEGIN_BUNDLE_SHS => {
                    protection_at.get_or_insert(record.offset());
                },
                // The verifier fields in front of the flags stay as they are.
                kind if kind == kind::BOOK_PROTECTION || kind == kind::BOOK_PROTECTION_ISO => {
                    let at = if kind == kind::BOOK_PROTECTION_ISO {
                        8
                    } else {
                        protection = true;
                        4
                    };
                    let flags = out[start..end].get_mut(at).ok_or(()).map_err(truncated)?;
                    *flags = self.locks(*flags);
                },
                _ => {},
            }
        }
        let missing = || PackageError::InvalidFormat("the workbook has no sheet list");
        // The later record first, so that the earlier offset stays valid.
        let locks = self.locks(0);
        if !protection && locks != 0 {
            let at = protection_at.ok_or_else(missing)?;
            let record = crate::part_edit::record_with_limits(
                kind::BOOK_PROTECTION,
                &[0, 0, 0, 0, locks, 0],
                limits,
            )?;
            out.splice(at..at, record);
        }
        let flags = self.properties(0);
        if !properties && flags != 0 {
            let at = properties_at.ok_or_else(missing)?;
            let mut payload = [0; 12];
            payload[..4].copy_from_slice(&flags.to_le_bytes());
            let record =
                crate::part_edit::record_with_limits(kind::WORKBOOK_PROP, &payload, limits)?;
            out.splice(at..at, record);
        }
        Ok(out)
    }
}
