//! Word-family files stored without a compound file.
//!
//! Word releases before Word 6.0 wrote a document as one flat file: the
//! FIB at offset 0, then the text and every table, all addressed by file
//! offset. That is the layout of a compound file's `WordDocument` stream,
//! so [`crate::Package`] reads such a file through an in-memory compound
//! file whose only stream, `WordDocument`, holds the file's bytes. The
//! package publishes the original bytes, never that image.
//!
//! Each flat format is one [`Kind`]: a header recogniser here and a
//! lowering arm in the document reader.

use litchi_cfb::{OleFile, OleFileLimits, OleWriter};
use std::io::Cursor;

use crate::package::{Error, Result, SourceLimitKind, SourceLimits};

/// The bytes a recogniser reads: through `fcMac` of the FIB.
pub(crate) const HEADER_LEN: usize = 0x20;

/// A flat Word-family format.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(crate) enum Kind {
    /// Word for Windows 2.0: `wIdent` 0xA5DB, `nFib` 0x2D.
    Word2,
    /// Word for Macintosh 4/5: big-endian `wIdent` 0xFE37, `nFib` 0x23.
    MacWord,
}

impl Kind {
    /// The release that writes this format.
    pub(crate) const fn version(self) -> crate::word6::Version {
        match self {
            Self::Word2 => crate::word6::Version::Word2,
            Self::MacWord => crate::word6::Version::MacWord,
        }
    }
}

/// The smallest Word for Windows 2.0 FIB: the text cannot start before it,
/// as LibreOffice requires.
const WORD2_FIB_LEN: u32 = 0x146;

/// The flat format whose FIB `header` begins, if any. Only the first
/// [`HEADER_LEN`] bytes are read.
pub(crate) fn recognise(header: &[u8]) -> Option<Kind> {
    let header = header.get(..HEADER_LEN)?;
    let word = |at: usize| u16::from_le_bytes([header[at], header[at + 1]]);
    let long = |at: usize| {
        u32::from_le_bytes([header[at], header[at + 1], header[at + 2], header[at + 3]])
    };
    let big = |at: usize| {
        u32::from_be_bytes([header[at], header[at + 1], header[at + 2], header[at + 3]])
    };
    // `fcMin` and `fcMac` bound the text, which follows the FIB, and
    // `cbMac`, the meaningful length, ends after it.
    let text = long(0x18)..=long(0x1C);
    let mac_text = big(0x14)..=big(0x18);
    match (word(0), word(2)) {
        (0xA5DB, 0x002D) if *text.start() >= WORD2_FIB_LEN && !text.is_empty() => Some(Kind::Word2),
        (0x37FE, 0x2300)
            if *mac_text.start() >= 0x100
                && !mac_text.is_empty()
                && big(0x1C) >= *mac_text.end() =>
        {
            Some(Kind::MacWord)
        },
        _ => None,
    }
}

/// The typed refusal of a flat file by a reader of compound files.
pub(crate) fn compound_file_refusal(kind: Kind) -> Error {
    Error::UnsupportedLegacyDocument {
        nfib: match kind {
            Kind::Word2 => 0x002D,
            Kind::MacWord => 0x0023,
        },
        kind: match kind {
            Kind::Word2 => {
                "Word for Windows 2.0 files, which have no compound file, read as compound files"
            },
            Kind::MacWord => {
                "Word for Macintosh 4/5 files, which have no compound file, read as compound files"
            },
        },
    }
}

/// The compound file holding `bytes` as its `WordDocument` stream, opened.
///
/// The image is charged against the aggregate limit before it is built: it
/// holds a second copy of the file, plus at most one allocation sector per
/// 128 data sectors and the header and directory sectors.
pub(crate) fn image(bytes: &[u8], limits: SourceLimits) -> Result<OleFile<Cursor<Vec<u8>>>> {
    let sectors = bytes.len().div_ceil(512);
    let bound = sectors
        .saturating_add(sectors.div_ceil(128))
        .saturating_add(8)
        .saturating_mul(512)
        // The stream copy the writer holds while it lays the image out.
        .saturating_add(bytes.len());
    let maximum = limits.max_aggregate_bytes();
    if bound > maximum {
        return Err(Error::Limit {
            kind: SourceLimitKind::AggregateBytes,
            observed: u64::try_from(bound).unwrap_or(u64::MAX),
            maximum: u64::try_from(maximum).unwrap_or(u64::MAX),
        });
    }
    let mut stream = Vec::new();
    stream
        .try_reserve_exact(bytes.len())
        .map_err(|source| Error::Allocation {
            resource: "flat Word file image",
            source,
        })?;
    stream.extend_from_slice(bytes);
    let mut writer = OleWriter::new();
    writer.create_stream_owned(&["WordDocument"], stream)?;
    let mut image = Cursor::new(Vec::new());
    writer.write_to(&mut image)?;
    drop(writer);
    let image = image.into_inner();
    let length = u64::try_from(image.len()).unwrap_or(u64::MAX);
    Ok(OleFile::open(
        Cursor::new(image),
        OleFileLimits::new(length)?,
    )?)
}

/// Lower the flat file `bytes` of `kind` into the Word 97 representation.
///
/// # Errors
///
/// Returns the errors of the format's reader: [`Error::Corrupted`] for a
/// FIB or piece table that cannot be read, [`Error::PasswordRequired`] or
/// [`Error::UnsupportedEncryption`] for an encrypted document, and
/// [`Error::Limit`] or [`Error::Allocation`] beyond `limits`.
pub(crate) fn lower(
    kind: Kind,
    bytes: &[u8],
    has_password: bool,
    limits: SourceLimits,
) -> Result<crate::word6::Lowered> {
    match kind {
        Kind::Word2 => crate::word6::lower_word2(bytes, has_password, limits),
        Kind::MacWord => crate::word6::lower_mac_word(bytes, has_password, limits),
    }
}

/// Whether `header` begins with the FIB of a Word-family file stored without
/// a compound file, such as a Word for Windows 2.0 or Word for Macintosh 4/5
/// document.
///
/// Only the first 32 bytes are read; a shorter `header` is not recognised.
/// [`crate::Package`] reads such a file read-only; see
/// [`crate::Package::is_flat_file`].
#[must_use]
pub fn is_flat_word_file(header: &[u8]) -> bool {
    recognise(header).is_some()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn header(ident: u16, nfib: u16, fc_min: u32, fc_mac: u32) -> Vec<u8> {
        let mut header = vec![0; HEADER_LEN];
        header[0..2].copy_from_slice(&ident.to_le_bytes());
        header[2..4].copy_from_slice(&nfib.to_le_bytes());
        header[0x18..0x1C].copy_from_slice(&fc_min.to_le_bytes());
        header[0x1C..0x20].copy_from_slice(&fc_mac.to_le_bytes());
        header
    }

    #[test]
    fn a_word2_fib_is_recognised_from_its_header() {
        assert_eq!(
            recognise(&header(0xA5DB, 0x2D, 0x180, 0x200)),
            Some(Kind::Word2)
        );
        // Text inside the smallest FIB is a broken offset.
        assert_eq!(recognise(&header(0xA5DB, 0x2D, 0x145, 0x200)), None);
        // Another release, a text range that ends before it starts, and a
        // short header are not.
        assert_eq!(recognise(&header(0xA5DC, 0x65, 0x300, 0x400)), None);
        assert_eq!(recognise(&header(0xA5DB, 0x2D, 0x200, 0x180)), None);
        assert_eq!(recognise(&header(0xA5DB, 0x2D, 0x180, 0x200)[..0x1F]), None);
    }

    #[test]
    fn the_image_is_charged_before_it_is_built() {
        let bytes = vec![0; 64 * 1024];
        let limits = SourceLimits::builder()
            .max_aggregate_bytes(100 * 1024)
            .unwrap()
            .build()
            .unwrap();
        assert!(matches!(
            image(&bytes, limits),
            Err(Error::Limit {
                kind: SourceLimitKind::AggregateBytes,
                ..
            })
        ));
        let mut ole = image(&bytes, SourceLimits::default()).unwrap();
        assert_eq!(ole.open_stream(&["WordDocument"]).unwrap(), bytes);
    }
}
