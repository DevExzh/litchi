//! Exact ZIP-record locality checks of a reassembled candidate (moved from
//! `litchi-numbers`' table-header rewrite): an untouched member keeps its
//! local and central records byte for byte (only the central offset may
//! move); a rewritten member keeps every record field except its CRC, sizes
//! and offset.

use litchi_iwa_archive::locality::{
    selected_central_record_preserved, selected_local_record_preserved,
};

/// Whether a central-directory record is unchanged except for its offset.
#[must_use]
pub fn central_record_preserved(source: &[u8], candidate: &[u8]) -> bool {
    const OFFSET: std::ops::Range<usize> = 42..46;
    source.len() == candidate.len()
        && source.len() >= OFFSET.end
        && source[..OFFSET.start] == candidate[..OFFSET.start]
        && source[OFFSET.end..] == candidate[OFFSET.end..]
}

/// Whether an untouched member's records are preserved.
#[must_use]
pub fn package_member_preserved(
    source: &litchi_iwa_archive::package::Entry,
    candidate: &litchi_iwa_archive::package::Entry,
) -> bool {
    source.raw_name() == candidate.raw_name()
        && source.is_opaque() == candidate.is_opaque()
        && source.raw_record().local_record() == candidate.raw_record().local_record()
        && central_record_preserved(
            source.raw_record().central_directory_record(),
            candidate.raw_record().central_directory_record(),
        )
}

/// Whether a rewritten member keeps every record field but its CRC,
/// sizes and offset.
#[must_use]
pub fn selected_package_member_preserved(
    source: &litchi_iwa_archive::package::Entry,
    candidate: &litchi_iwa_archive::package::Entry,
) -> bool {
    source.raw_name() == candidate.raw_name()
        && source.is_opaque() == candidate.is_opaque()
        && source.metadata().local() == candidate.metadata().local()
        && source.metadata().central() == candidate.metadata().central()
        && selected_local_record_preserved(source, candidate)
        && selected_central_record_preserved(
            source.raw_record().central_directory_record(),
            candidate.raw_record().central_directory_record(),
        )
}
