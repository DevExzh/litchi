//! Merge newly materialized rows into their native header order.

use super::{
    NewRowHeader, PreparedExistingHeaderBucketRewrite, PreparedHeaderField, SparseError,
    append_header, append_length_prefix, header_wire_len,
};

pub(super) enum Record<'a> {
    Existing(PreparedHeaderField<'a>),
    Insert(NewRowHeader),
}

impl PreparedExistingHeaderBucketRewrite<'_> {
    // Emission and validation must agree even when a deleted row is
    // followed by an unknown field or several inserted records.
    pub(super) fn ordered(&self) -> impl Iterator<Item = Record<'_>> {
        use PreparedHeaderField::{HeaderDelete, HeaderPreserve, HeaderReplace, Preserve};
        let mut fields = self
            .fields
            .iter()
            .copied()
            .filter(|f| !matches!(f, HeaderDelete))
            .peekable();
        let mut added = self.appended.iter().copied().peekable();
        std::iter::from_fn(move || {
            let before = match fields.peek() {
                Some(HeaderPreserve { row, .. } | HeaderReplace { row, .. }) => *row,
                Some(Preserve(_) | HeaderDelete) => 0,
                None => return added.next().map(Record::Insert),
            };
            if let Some(header) = added.next_if(|h| h.row < before) {
                Some(Record::Insert(header))
            } else {
                fields.next().map(Record::Existing)
            }
        })
    }
}

pub(super) fn write_new(output: &mut Vec<u8>, header: NewRowHeader) -> Result<(), SparseError> {
    append_length_prefix(output, 2, header_wire_len(header)?)?;
    append_header(output, header)
}

#[cfg(test)]
mod tests {
    use super::super::{
        FinalRowCount, NewRowHeader, SparseLimits, append_varint_field, parse_fields,
        rewrite_existing_header_bucket_final_rows_with_report,
        rewrite_header_bucket_rows_with_report, scan_header_facts,
    };
    #[test]
    fn insert_before_and_between_rows_keeps_opaque_fields() {
        let mut bucket = Vec::new();
        append_varint_field(&mut bucket, 1, 0).unwrap();
        for row in [2, 4] {
            super::write_new(
                &mut bucket,
                NewRowHeader {
                    row,
                    bucket_index: 0,
                    number_of_cells: 1,
                },
            )
            .unwrap();
            append_varint_field(&mut bucket, 91, row.into()).unwrap();
        }
        let changes = [1, 3, 5].map(|row| FinalRowCount {
            row,
            number_of_cells: 1,
        });
        let limits = SparseLimits::default();
        let (prepared, _) =
            rewrite_existing_header_bucket_final_rows_with_report(&bucket, 0, 3, &changes, limits)
                .unwrap();
        let (sparse, _) =
            rewrite_header_bucket_rows_with_report(&bucket, 0, 3, &changes, Some(0), limits)
                .unwrap();
        assert_eq!(prepared, sparse);
        let data = prepared.unwrap();
        let fields = parse_fields(&data, usize::MAX).unwrap();
        let rows = fields
            .iter()
            .filter(|f| f.number == 2)
            .map(|f| scan_header_facts(f.value, usize::MAX).unwrap().0)
            .collect::<Vec<_>>();
        assert_eq!(rows, [1, 2, 3, 4, 5]);
        for field in parse_fields(&bucket, usize::MAX).unwrap() {
            assert!(fields.iter().any(|f| f.raw == field.raw));
        }
    }
}
