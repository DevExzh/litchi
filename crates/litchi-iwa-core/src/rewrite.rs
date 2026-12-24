//! Framing and checked memory requirements for physical archive rewrites.
//! Each estimate returns allocations and retained bytes, or `None` on overflow.

use litchi_iwa_common::{decode_varint_from_bytes, varint::encoded_len};

use crate::{Archive, ArchiveObject, FieldInfo, FieldPath, MessageInfo, RawMessage};

/// Check canonical prefix widths and agreement with the decoded object offsets.
#[doc(hidden)]
#[must_use]
pub fn validate_canonical_object_length_prefixes(
    source: &[u8],
    objects: &[ArchiveObject],
) -> Option<()> {
    for object in objects {
        let offset = usize::try_from(object.header_offset).ok()?;
        let (header, prefix) = decode_varint_from_bytes(source.get(offset..)?).ok()?;
        if prefix != encoded_len(header)
            || header.checked_add(u64::try_from(prefix).ok()?)? != object.header_length
            || object.header_offset.checked_add(object.header_length)? != object.data_offset
        {
            return None;
        }
    }
    Some(())
}

/// Reserve canonical, rewritten and post-mutation headers for a message replacement.
#[doc(hidden)]
#[must_use]
pub fn archive_header_rewrite_requirements(object: &ArchiveObject) -> Option<(usize, usize)> {
    let header = usize::try_from(object.header_length).ok()?;
    Some((3, header.checked_add(64)?.checked_mul(3)?))
}

/// Reserve output and Snappy staging vectors and a temporary encoded header per object.
#[doc(hidden)]
#[must_use]
pub fn archive_serialization_requirements(archive: &Archive) -> Option<(usize, usize)> {
    let mut retained = 0usize;
    for object in &archive.objects {
        let header = usize::try_from(object.header_length).ok()?;
        retained = retained.checked_add(header)?.checked_add(64)?;
    }
    Some((archive.objects.len().checked_add(2)?, retained))
}

struct CloneBudget {
    allocations: usize,
    retained: usize,
}

impl CloneBudget {
    fn vector<T>(&mut self, length: usize) -> Option<()> {
        if length != 0 {
            self.allocations = self.allocations.checked_add(1)?;
            self.retained = self
                .retained
                .checked_add(length.checked_mul(size_of::<T>())?)?;
        }
        Some(())
    }

    fn containers(&mut self, object: &ArchiveObject) -> Option<()> {
        self.vector::<RawMessage>(object.messages.len())?;
        self.vector::<MessageInfo>(object.archive_info.message_infos.len())
    }

    fn headers(&mut self, object: &ArchiveObject) -> Option<()> {
        if object.header_length != 0 {
            self.allocations = self.allocations.checked_add(2)?;
            let header = usize::try_from(object.header_length).ok()?;
            self.retained = self.retained.checked_add(header.checked_mul(2)?)?;
        }
        Some(())
    }

    fn payloads(&mut self, object: &ArchiveObject) -> Option<()> {
        for message in &object.messages {
            self.vector::<u8>(message.data.len())?;
        }
        for info in &object.archive_info.message_infos {
            self.vector::<u32>(info.versions.len())?;
            self.vector::<FieldInfo>(info.field_infos.len())?;
            self.vector::<u64>(info.object_references.len())?;
            self.vector::<u64>(info.data_references.len())?;
            self.vector::<u32>(info.diff_merge_version.len())?;
            if let Some(path) = &info.diff_field_path {
                self.vector::<u32>(path.path.len())?;
            }
            self.vector::<FieldPath>(info.fields_to_remove.len())?;
            for path in &info.fields_to_remove {
                self.vector::<u32>(path.path.len())?;
            }
            self.vector::<u32>(info.diff_read_version.len())?;
            for field in &info.field_infos {
                self.vector::<u32>(field.path.path.len())?;
                self.vector::<u64>(field.object_references.len())?;
                self.vector::<u64>(field.data_references.len())?;
                self.vector::<u32>(field.known_field_version.len())?;
                if let Some(identifier) = &field.known_field_feature_identifier {
                    self.vector::<u8>(identifier.len())?;
                }
            }
        }
        Some(())
    }
}

/// Include the retained physical framing and the decoded archive's owned vectors.
#[doc(hidden)]
#[must_use]
pub fn archive_clone_requirements(archive: &Archive, encoded_len: usize) -> Option<(usize, usize)> {
    let mut budget = CloneBudget {
        allocations: 0,
        retained: encoded_len,
    };
    budget.vector::<ArchiveObject>(archive.objects.len())?;
    for object in &archive.objects {
        budget.containers(object)?;
        budget.headers(object)?;
        budget.payloads(object)?;
    }
    Some((budget.allocations, budget.retained))
}

/// Include the replacement payload and both header sizes for the locality proof.
#[doc(hidden)]
#[must_use]
pub fn archive_object_clone_requirements(
    source: &ArchiveObject,
    candidate: &ArchiveObject,
    replacement_len: usize,
) -> Option<(usize, usize)> {
    let mut budget = CloneBudget {
        allocations: 0,
        retained: size_of::<ArchiveObject>(),
    };
    budget.containers(source)?;
    budget.payloads(source)?;
    budget.headers(source)?;
    budget.vector::<u8>(replacement_len)?;
    let source_header = usize::try_from(source.header_length).ok()?;
    let candidate_header = usize::try_from(candidate.header_length).ok()?;
    let scratch = source_header
        .checked_add(candidate_header)?
        .checked_mul(3)?;
    Some((
        budget.allocations.checked_add(3)?,
        budget.retained.checked_add(scratch)?,
    ))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn object() -> ArchiveObject {
        ArchiveObject::new(
            7,
            vec![RawMessage {
                type_: 1,
                data: vec![0x0a, 0x00],
            }],
            Default::default(),
        )
        .unwrap()
    }

    #[test]
    fn prefixes_reject_nonminimal_lengths_and_wrong_offsets() {
        let mut objects = [object()];
        objects[0].header_offset = 0;
        objects[0].header_length = 2;
        objects[0].data_offset = 2;
        assert_eq!(
            validate_canonical_object_length_prefixes(&[1, 0], &objects),
            Some(())
        );
        for data in [&[0x80, 0][..], &[0x80], &[0], &[]] {
            assert_eq!(
                validate_canonical_object_length_prefixes(data, &objects),
                None
            );
        }
        objects[0].data_offset = 3;
        assert_eq!(
            validate_canonical_object_length_prefixes(&[1, 0], &objects),
            None
        );
    }

    #[test]
    fn archive_clone_rejects_overflow_from_retained_framing() {
        let archive = Archive {
            objects: vec![object()],
        };
        assert_eq!(archive_clone_requirements(&archive, usize::MAX), None);
    }

    #[test]
    fn object_clone_rejects_overflow_from_replacement() {
        let source = object();
        assert_eq!(
            archive_object_clone_requirements(&source, &source, usize::MAX),
            None
        );
    }

    #[test]
    fn header_rewrite_rejects_overflow_from_staging() {
        let mut source = object();
        source.header_length = u64::MAX / 2;
        assert_eq!(archive_header_rewrite_requirements(&source), None);
    }

    #[test]
    fn serialization_rejects_overflow_from_header() {
        let mut source = object();
        source.header_length = u64::MAX;
        assert_eq!(
            archive_serialization_requirements(&Archive {
                objects: vec![source]
            }),
            None
        );
    }
    #[test]
    fn clone_and_serialization_include_headers_and_replacement() {
        let source_object = ArchiveObject::new(
            7,
            vec![RawMessage {
                type_: 1,
                data: vec![0x0a, 0x00],
            }],
            Default::default(),
        )
        .unwrap();
        let candidate_object = ArchiveObject::new(
            7,
            vec![RawMessage {
                type_: 1,
                data: vec![0x0a, 0x02, 0x72, 0x00],
            }],
            Default::default(),
        )
        .unwrap();
        let archive = Archive {
            objects: vec![source_object.clone()],
        };
        let (archive_allocations, archive_retained) =
            archive_clone_requirements(&archive, 128).unwrap();
        assert!(archive_allocations >= 4);
        assert!(archive_retained >= 128);

        let (header_allocations, header_retained) =
            archive_header_rewrite_requirements(&source_object).unwrap();
        let (serialization_allocations, serialization_retained) =
            archive_serialization_requirements(&archive).unwrap();
        assert_eq!(header_allocations, 3);
        assert!(header_retained >= 192);
        assert!(serialization_allocations >= 3);
        assert!(serialization_retained >= 64);

        let (object_allocations, object_retained) = archive_object_clone_requirements(
            &source_object,
            &candidate_object,
            candidate_object.messages[0].data.len(),
        )
        .unwrap();
        assert!(object_allocations >= 5);
        assert!(object_retained >= candidate_object.messages[0].data.len());
    }
}
