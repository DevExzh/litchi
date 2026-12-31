//! MS-PPT §2.8.3 `PowerPoint` 2002 animation hash atom.

use crate::consts::RecordType;
use crate::package::{Error, Result};
use crate::records::Record;

const HEADER_LEN: usize = 8;
const PAYLOAD_LEN: usize = 4;
const RECORD_LEN: usize = HEADER_LEN + PAYLOAD_LEN;

/// Resource limit for parsing a `HashCode10Atom` record.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Hash10Limits {
    /// Maximum accepted complete record size.
    pub max_record_bytes: usize,
}

impl Default for Hash10Limits {
    fn default() -> Self {
        Self {
            max_record_bytes: RECORD_LEN,
        }
    }
}

/// Exact MS-PPT §2.8.3 `HashCode10Atom` value.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct Hash10 {
    hash: u32,
}

/// The lookup table in [MS-PPT] 2.8.3. Each 15-bit result is the seed
/// for the next step, including the next table entry.
static RANDOM: std::sync::LazyLock<Vec<[u32; 256]>> = std::sync::LazyLock::new(|| {
    let mut seed = 1_u32;
    let mut table = vec![[0; 256]; 256];
    for row in &mut table {
        for value in row {
            let bytes = std::array::from_fn(|_| {
                seed = (seed.wrapping_mul(0x343fd).wrapping_add(0x269ec3) >> 16) & 0x7fff;
                seed as u8
            });
            *value = u32::from_le_bytes(bytes);
        }
    }
    table
});

impl Hash10 {
    /// Compute the hash of the legacy animations on a slide. A mismatched
    /// stored hash means that its extended timing tree may be stale.
    ///
    /// # Errors
    ///
    /// Returns an error if a legacy animation cannot be encoded.
    pub fn from_animations(animations: &[crate::animation::ShapeAnimation]) -> Result<Self> {
        let mut hash = Self::default();
        for animation in animations {
            hash.include(animation.shape_id, &animation.animation)?;
        }
        Ok(hash)
    }

    /// Include a shape's effective legacy animation. PowerPoint hashes the
    /// participating build and media shapes, using the atom payload with
    /// unused bytes cleared and without the record header.
    pub(crate) fn include(
        &mut self,
        shape_id: u32,
        info: &crate::animation::AnimationInfo,
    ) -> Result<()> {
        let atom = crate::animation::writer::effective_legacy_atom(info);
        if atom.build_type == crate::animation::LegacyAnimationBuild::NoBuild
            && !(atom.play || atom.has_sound || atom.stop_sound)
        {
            return Ok(());
        }
        let record = crate::animation::writer::write_animation_info_atom(&atom)?;
        self.include_bytes(shape_id, &record[HEADER_LEN..]);
        Ok(())
    }

    // Office counts click-to-play media too, using a zero-filled atom
    // when the frame has no legacy animation.
    pub(crate) fn media(
        id: u32,
        atom: Option<&crate::animation::LegacyAnimationAtom>,
    ) -> Result<u32> {
        let mut hash = Self::default();
        if let Some(atom) = atom {
            let record = crate::animation::write_animation_info_atom(atom)?;
            hash.include_bytes(id, &record[HEADER_LEN..]);
        } else {
            hash.include_bytes(id, &[0; 28]);
        }
        Ok(hash.hash())
    }

    fn include_bytes(&mut self, shape_id: u32, payload: &[u8]) {
        for (index, &byte) in payload.iter().enumerate() {
            let row = (shape_id as u8).wrapping_mul((index + 1) as u8);
            self.hash ^= RANDOM[usize::from(row)][usize::from(byte)];
        }
    }

    /// Construct an inert animation hash value.
    #[must_use]
    pub const fn new(hash: u32) -> Self {
        Self { hash }
    }

    /// Raw hash value stored by the producing application.
    #[must_use]
    pub const fn hash(self) -> u32 {
        self.hash
    }

    /// Parse from the generic `PowerPoint` record model.
    ///
    /// # Errors
    ///
    /// Returns an error if the record type, header fields, or payload length
    /// do not match the fixed `HashCode10Atom` layout.
    pub fn parse_record(record: &Record) -> Result<Self> {
        if record.record_type != RecordType::HashCode10Atom
            || record.record_type_raw != RecordType::HashCode10Atom.as_u16()
        {
            return corrupted("HashCode10Atom has an invalid record type");
        }
        if record.version != 0 {
            return corrupted("HashCode10Atom recVer must be zero");
        }
        if record.instance != 0 {
            return corrupted("HashCode10Atom recInstance must be zero");
        }
        if record.data_length != PAYLOAD_LEN as u32 || record.data.len() != PAYLOAD_LEN {
            return corrupted("HashCode10Atom recLen must be four bytes");
        }
        if !record.children.is_empty() {
            return corrupted("HashCode10Atom must not contain child records");
        }
        Ok(Self::new(u32::from_le_bytes([
            record.data[0],
            record.data[1],
            record.data[2],
            record.data[3],
        ])))
    }

    /// Parse one exact complete record.
    ///
    /// # Errors
    ///
    /// Returns an error if the input cannot be read or is malformed.
    pub fn parse_bytes(bytes: &[u8]) -> Result<Self> {
        Self::parse_bytes_with_limits(bytes, Hash10Limits::default())
    }

    /// Parse one exact complete record with a caller-supplied input bound.
    ///
    /// # Errors
    ///
    /// Returns an error if the input cannot be read or is malformed.
    pub(crate) fn parse_bytes_with_limits(bytes: &[u8], limits: Hash10Limits) -> Result<Self> {
        if bytes.len() > limits.max_record_bytes {
            return corrupted("HashCode10Atom exceeds the configured record size limit");
        }
        if bytes.len() != RECORD_LEN {
            return corrupted(format!(
                "HashCode10Atom record must be exactly {RECORD_LEN} bytes, got {}",
                bytes.len()
            ));
        }
        let (record, consumed) = Record::parse_strict(bytes, 0)?;
        if consumed != bytes.len() {
            return corrupted("HashCode10Atom has trailing bytes");
        }
        Self::parse_record(&record)
    }

    /// Exact four-byte payload.
    #[must_use]
    pub const fn to_payload(self) -> [u8; PAYLOAD_LEN] {
        self.hash.to_le_bytes()
    }

    /// Serialize the complete normative record.
    #[must_use]
    pub fn to_bytes(self) -> Vec<u8> {
        let mut bytes = Vec::with_capacity(RECORD_LEN);
        bytes.extend_from_slice(&0u16.to_le_bytes());
        bytes.extend_from_slice(&RecordType::HashCode10Atom.as_u16().to_le_bytes());
        bytes.extend_from_slice(&(PAYLOAD_LEN as u32).to_le_bytes());
        bytes.extend_from_slice(&self.to_payload());
        bytes
    }

    /// Convert to the generic `PowerPoint` record representation.
    #[must_use]
    pub fn to_record(self) -> Record {
        Record {
            record_type: RecordType::HashCode10Atom,
            record_type_raw: RecordType::HashCode10Atom.as_u16(),
            version: 0,
            instance: 0,
            data_length: PAYLOAD_LEN as u32,
            data: self.to_payload().into(),
            children: Vec::new(),
        }
    }
}

fn corrupted<T>(message: impl Into<String>) -> Result<T> {
    Err(Error::Corrupted(message.into()))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::animation::SlideAnimationExtension;

    #[test]
    fn click_to_play_counts_the_whole_empty_animation_atom() {
        // PowerPoint saved this hash for both a linked AVI and a WAV
        // with shape IDs 3075 and 4099 respectively.
        for id in [3075, 4099] {
            assert_eq!(Hash10::media(id, None).unwrap(), 2_874_687_848);
        }
    }

    #[test]
    fn recomputes_hashes_saved_by_powerpoint() {
        let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
        let mut nonzero = 0;
        for name in [
            "microsoft-office/powerpoint/powerpoint-master-motion.ppt",
            "microsoft-office/powerpoint/powerpoint-text-table.ppt",
            "microsoft-office/powerpoint/powerpoint-media-objects.ppt",
            "poi/test-data/slideshow/45543.ppt",
            "poi/test-data/slideshow/sound.ppt",
            "poi/test-data/slideshow/bug61881.ppt",
        ] {
            let bytes = std::fs::read(root.join(name)).unwrap();
            let package = crate::Package::from_bytes(&bytes).unwrap();
            let presentation = package.presentation().unwrap();
            for slide in presentation.slides().unwrap() {
                let Some(stored) = slide
                    .animation_extension()
                    .unwrap()
                    .and_then(|e| e.animation_hash_atom())
                else {
                    continue;
                };
                let mut expected = Hash10::default();
                for shape in slide.animations().unwrap() {
                    expected.include(shape.shape_id, &shape.animation).unwrap();
                }
                assert_eq!(expected, stored, "{name} slide {}", slide.slide_number());
                nonzero += usize::from(stored.hash() != 0);
            }
        }
        assert!(nonzero >= 5);
    }

    #[test]
    fn exact_round_trip_and_extension_accessors_cover_all_hash_bits() {
        for hash in [0, 1, 0x8000_0000, u32::MAX] {
            let atom = Hash10::new(hash);
            let bytes = atom.to_bytes();
            assert_eq!(Hash10::parse_bytes(&bytes).unwrap(), atom);
            assert_eq!(Hash10::parse_record(&atom.to_record()).unwrap(), atom);

            let mut extension = SlideAnimationExtension::default();
            extension.set_animation_hash_atom(Some(atom));
            assert_eq!(extension.animation_hash, Some(hash));
            assert_eq!(extension.animation_hash_atom(), Some(atom));
            extension.set_animation_hash_atom(None);
            assert_eq!(extension.animation_hash_atom(), None);
        }
    }

    #[test]
    fn rejects_every_invalid_header_field_and_declared_length() {
        let valid = Hash10::new(0x1234_5678).to_bytes();
        for (index, replacement) in [(0usize, 1u8), (1, 1), (2, 1), (3, 1)] {
            let mut bad = valid.clone();
            bad[index] = replacement;
            assert!(Hash10::parse_bytes(&bad).is_err());
        }
        for declared in [0u32, 3, 5, u32::MAX] {
            let mut bad = valid.clone();
            bad[4..8].copy_from_slice(&declared.to_le_bytes());
            assert!(Hash10::parse_bytes(&bad).is_err());
        }
    }

    #[test]
    fn rejects_truncation_trailing_bytes_and_resource_limit() {
        let valid = Hash10::new(7).to_bytes();
        for length in 0..valid.len() {
            assert!(Hash10::parse_bytes(&valid[..length]).is_err());
        }
        let mut trailing = valid.clone();
        trailing.push(0);
        assert!(Hash10::parse_bytes(&trailing).is_err());
        assert!(
            Hash10::parse_bytes_with_limits(
                &valid,
                Hash10Limits {
                    max_record_bytes: RECORD_LEN - 1,
                },
            )
            .is_err()
        );
    }

    #[test]
    fn generic_record_validation_rejects_type_length_and_children() {
        let mut wrong_type = Hash10::new(9).to_record();
        wrong_type.record_type_raw ^= 1;
        assert!(Hash10::parse_record(&wrong_type).is_err());

        let mut wrong_length = Hash10::new(9).to_record();
        wrong_length.data_length = 3;
        assert!(Hash10::parse_record(&wrong_length).is_err());

        let mut extra_child = Hash10::new(9).to_record();
        extra_child.children.push(Hash10::new(1).to_record());
        assert!(Hash10::parse_record(&extra_child).is_err());
    }
}
