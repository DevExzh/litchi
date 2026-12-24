use super::*;
use buffa::Message as _;

use litchi_iwa_protos::tst;

fn varint(output: &mut Vec<u8>, mut value: u64) {
    loop {
        let mut byte = u8::try_from(value & 0x7f).unwrap();
        value >>= 7;
        if value != 0 {
            byte |= 0x80;
        }
        output.push(byte);
        if value == 0 {
            return;
        }
    }
}
fn key(output: &mut Vec<u8>, number: u32, wire: u8) {
    varint(output, (u64::from(number) << 3) | u64::from(wire));
}
fn v(output: &mut Vec<u8>, number: u32, value: u64) {
    key(output, number, 0);
    varint(output, value);
}
fn b(output: &mut Vec<u8>, number: u32, value: &[u8]) {
    key(output, number, 2);
    varint(output, u64::try_from(value.len()).unwrap());
    output.extend_from_slice(value);
}
fn unknown_group(output: &mut Vec<u8>, number: u32, nested_number: u32, value: u64) {
    key(output, number, 3);
    v(output, nested_number, value);
    key(output, number, 4);
}
fn f32_bits(output: &mut Vec<u8>, number: u32, value: u32) {
    key(output, number, 5);
    output.extend_from_slice(&value.to_le_bytes());
}
fn reference(id: u64) -> Vec<u8> {
    let mut out = Vec::new();
    v(&mut out, 1, id);
    out
}
fn external_reference(id: u64) -> Vec<u8> {
    let mut out = reference(id);
    v(&mut out, 3, 1);
    out
}
fn row(index: u32) -> Vec<u8> {
    let mut out = Vec::new();
    v(&mut out, 1, u64::from(index));
    v(&mut out, 2, 0);
    b(&mut out, 3, &[]);
    b(&mut out, 4, &[]);
    out
}
fn populated_row(index: u32, storage: &[u8], offsets: &[u8]) -> Vec<u8> {
    let mut out = Vec::new();
    v(&mut out, 1, u64::from(index));
    v(&mut out, 2, 3);
    b(&mut out, 3, storage);
    b(&mut out, 4, offsets);
    v(&mut out, 5, 9);
    b(&mut out, 6, b"current-storage");
    b(&mut out, 7, b"current-offsets");
    v(&mut out, 8, 1);
    out
}
fn tile_from_rows(rows: &[Vec<u8>]) -> Vec<u8> {
    let mut out = Vec::new();
    v(&mut out, 1, 0);
    v(&mut out, 2, 0);
    v(&mut out, 3, u64::try_from(rows.len()).unwrap());
    v(&mut out, 4, u64::try_from(rows.len()).unwrap());
    for payload in rows {
        b(&mut out, 5, payload);
    }
    out
}
fn unknown_row(index: u32) -> Vec<u8> {
    let mut out = Vec::new();
    v(&mut out, 90, 0x9000);
    v(&mut out, 1, u64::from(index));
    b(&mut out, 91, b"unknown-before-cell-count");
    v(&mut out, 2, 4);
    b(&mut out, 3, b"pre-storage");
    v(&mut out, 92, 0x9200);
    b(&mut out, 4, b"pre-offsets");
    v(&mut out, 5, 8);
    b(&mut out, 93, b"unknown-before-current-storage");
    b(&mut out, 6, b"current-storage");
    v(&mut out, 94, 0);
    b(&mut out, 7, b"current-offsets");
    v(&mut out, 8, 0);
    b(&mut out, 95, b"unknown-after-row");
    out
}
fn unknown_row_with_groups(index: u32) -> Vec<u8> {
    let mut out = Vec::new();
    unknown_group(&mut out, 90, 91, 0x9000);
    v(&mut out, 1, u64::from(index));
    b(&mut out, 3, b"pre-storage");
    unknown_group(&mut out, 92, 93, 0x9200);
    v(&mut out, 2, 4);
    b(&mut out, 4, b"pre-offsets");
    v(&mut out, 5, 8);
    b(&mut out, 6, b"current-storage");
    b(&mut out, 7, b"current-offsets");
    v(&mut out, 8, 0);
    unknown_group(&mut out, 94, 95, 0x9400);
    out
}
fn tile_with_unknowns(row: &[u8]) -> Vec<u8> {
    let mut out = Vec::new();
    v(&mut out, 90, 0x9000);
    v(&mut out, 1, 12);
    b(&mut out, 91, b"unknown-between-scalars");
    v(&mut out, 2, 34);
    v(&mut out, 92, 56);
    v(&mut out, 3, 78);
    b(&mut out, 93, b"unknown-before-numrows");
    v(&mut out, 4, 90);
    b(&mut out, 94, b"unknown-before-row");
    b(&mut out, 5, row);
    v(&mut out, 95, 0x9500);
    v(&mut out, 6, 7);
    b(&mut out, 96, b"unknown-before-bools");
    v(&mut out, 7, 0);
    v(&mut out, 8, 0);
    b(&mut out, 97, b"unknown-after-tile");
    out
}
fn tile_with_unknown_groups(row: &[u8]) -> Vec<u8> {
    let mut out = Vec::new();
    unknown_group(&mut out, 90, 91, 0x9000);
    v(&mut out, 1, 12);
    v(&mut out, 2, 34);
    unknown_group(&mut out, 92, 93, 0x9200);
    v(&mut out, 3, 78);
    v(&mut out, 4, 90);
    b(&mut out, 5, row);
    v(&mut out, 6, 7);
    v(&mut out, 7, 0);
    unknown_group(&mut out, 94, 95, 0x9400);
    v(&mut out, 8, 0);
    out
}
fn tile(rows: usize) -> Vec<u8> {
    let mut out = Vec::new();
    v(&mut out, 1, 0);
    v(&mut out, 2, 0);
    v(&mut out, 3, u64::try_from(rows).unwrap());
    v(&mut out, 4, u64::try_from(rows).unwrap());
    for index in 0..rows {
        b(&mut out, 5, &row(u32::try_from(index).unwrap()));
    }
    out
}
fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(
        source.len().max(1),
        1_000_000,
        source.len().saturating_mul(20).max(1),
        64,
        20_000,
        1_000_000,
    )
}
fn minimal_store() -> Vec<u8> {
    let r = reference(7);
    let mut headers = Vec::new();
    v(&mut headers, 1, 3);
    let mut out = Vec::new();
    b(&mut out, 1, &headers);
    b(&mut out, 2, &r);
    b(&mut out, 3, &[]);
    for field in 4..=6 {
        b(&mut out, field, &r);
    }
    v(&mut out, 7, 1);
    v(&mut out, 8, 2);
    b(&mut out, 9, &[]);
    b(&mut out, 10, &[]);
    b(&mut out, 11, &r);
    out
}

fn minimal_store_without(omitted: u32) -> Vec<u8> {
    let r = reference(7);
    let mut headers = Vec::new();
    v(&mut headers, 1, 3);
    let mut out = Vec::new();
    if omitted != 1 {
        b(&mut out, 1, &headers);
    }
    if omitted != 2 {
        b(&mut out, 2, &r);
    }
    if omitted != 3 {
        b(&mut out, 3, &[]);
    }
    for field in 4..=6 {
        if omitted != field {
            b(&mut out, field, &r);
        }
    }
    if omitted != 7 {
        v(&mut out, 7, 1);
    }
    if omitted != 8 {
        v(&mut out, 8, 2);
    }
    if omitted != 9 {
        b(&mut out, 9, &[]);
    }
    if omitted != 10 {
        b(&mut out, 10, &[]);
    }
    if omitted != 11 {
        b(&mut out, 11, &r);
    }
    out
}

fn append_optional_store_references(store: &mut Vec<u8>) {
    for (field, identifier) in [
        (12, 112),
        (13, 113),
        (15, 115),
        (16, 116),
        (17, 117),
        (18, 118),
        (19, 119),
        (20, 120),
        (21, 121),
        (22, 122),
    ] {
        b(store, field, &reference(identifier));
    }
}

fn strict_model(table_name: Option<&[u8]>) -> Vec<u8> {
    let store = minimal_store();
    let mut out = Vec::new();
    b(&mut out, 1, b"T-1");
    b(&mut out, 4, &store);
    v(&mut out, 6, 10);
    v(&mut out, 7, 20);
    if let Some(table_name) = table_name {
        b(&mut out, 8, table_name);
    }
    out
}

fn rich_text_payload(storage_id: u64) -> Vec<u8> {
    let mut out = Vec::new();
    b(&mut out, 1, &reference(storage_id));
    b(&mut out, 3, &[]);
    out
}

fn header_record(index: u32, size_bits: u32) -> Vec<u8> {
    let mut header = Vec::new();
    v(&mut header, 1, u64::from(index));
    f32_bits(&mut header, 2, size_bits);
    v(&mut header, 3, 0);
    v(&mut header, 4, 0);
    header
}

fn header_bucket(records: &[Vec<u8>]) -> Vec<u8> {
    let mut bucket = Vec::new();
    v(&mut bucket, 1, 7);
    for record in records {
        b(&mut bucket, 2, record);
    }
    bucket
}

#[derive(Default)]
struct RawHeaders {
    records: Vec<(Vec<u8>, HeaderSnapshot)>,
}

impl StorageVisitor for RawHeaders {
    fn visit_header_record(&mut self, record: HeaderRecord<'_>) -> Result<(), DecodeError> {
        self.records
            .push((record.raw().to_vec(), record.snapshot()));
        Ok(())
    }
}

fn rewrite_options() -> DecodeOptions {
    DecodeOptions::new(4096, 4096, 100_000, 64, 128, 1024)
}

#[derive(Default)]
struct Counts {
    tiles: usize,
    rows: usize,
    buckets: usize,
    headers: usize,
    entries: usize,
    segments: usize,
}
impl StorageVisitor for Counts {
    fn visit_tile_reference(&mut self, record: TileReferenceRecord<'_>) -> Result<(), DecodeError> {
        self.tiles += 1;
        assert_ne!(record.reference().identifier(), 0);
        Ok(())
    }
    fn visit_tile_row(&mut self, row: TileRowInfoSnapshot<'_>) -> Result<(), DecodeError> {
        self.rows += 1;
        assert_eq!(row.cell_count(), 0);
        Ok(())
    }
    fn visit_header_bucket(&mut self, reference: ReferenceRecord<'_>) -> Result<(), DecodeError> {
        self.buckets += 1;
        assert_ne!(reference.reference().identifier(), 0);
        Ok(())
    }
    fn visit_header(&mut self, header: HeaderSnapshot) -> Result<(), DecodeError> {
        self.headers += 1;
        assert_eq!(header.number_of_cells(), 0);
        Ok(())
    }
    fn visit_list_entry(
        &mut self,
        entry: TableDataListEntrySnapshot<'_>,
    ) -> Result<(), DecodeError> {
        self.entries += 1;
        assert_eq!(entry.ref_count(), 1);
        Ok(())
    }
    fn visit_list_segment(&mut self, reference: ReferenceRecord<'_>) -> Result<(), DecodeError> {
        self.segments += 1;
        assert_ne!(reference.reference().identifier(), 0);
        Ok(())
    }
}

fn fixed64(output: &mut Vec<u8>, number: u32, value: u64) {
    key(output, number, 1);
    output.extend_from_slice(&value.to_le_bytes());
}

fn fixed32(output: &mut Vec<u8>, number: u32, value: u32) {
    key(output, number, 5);
    output.extend_from_slice(&value.to_le_bytes());
}

fn unknown_fields(output: &mut Vec<u8>, number: u32) {
    v(output, number, 0xfeed);
    b(output, number + 1, b"unknown-bytes");
    fixed64(output, number + 2, 0x0102_0304_0506_0708);
    fixed32(output, number + 3, 0x090a_0b0c);
    unknown_group(output, number + 4, number + 5, 0xbeef);
}

fn unknown_groups_to_depth(output: &mut Vec<u8>, number: u32, depth: usize) {
    key(output, number, 3);
    if depth > 1 {
        unknown_groups_to_depth(output, number + 1, depth - 1);
    } else {
        v(output, number + 1, 1);
    }
    key(output, number, 4);
}

fn native_reference(
    identifier: u64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
) -> litchi_iwa_protos::tsp::Reference {
    litchi_iwa_protos::tsp::Reference {
        identifier,
        deprecated_type,
        deprecated_is_external,
    }
}

fn formula_oracle() -> litchi_iwa_protos::tsce::FormulaArchive {
    litchi_iwa_protos::tsce::FormulaArchive {
        ast_node_array: litchi_iwa_protos::tsce::AstNodeArrayArchive::default(),
        host_column: Some(7),
        host_row: Some(8),
        host_column_is_negative: Some(false),
        host_row_is_negative: Some(true),
        ..Default::default()
    }
}

fn format_oracle() -> litchi_iwa_protos::tsk::FormatStructArchive {
    litchi_iwa_protos::tsk::FormatStructArchive {
        format_type: Some(4),
        decimal_places: Some(2),
        currency_code: Some("CNY".to_owned()),
        show_thousands_separator: Some(false),
        ..Default::default()
    }
}

fn custom_format_oracle() -> litchi_iwa_protos::tsk::CustomFormatArchive {
    litchi_iwa_protos::tsk::CustomFormatArchive {
        name: "custom".to_owned(),
        format_type_pre_bnc: 5,
        default_format: Box::new(format_oracle()),
        format_type: Some(6),
        ..Default::default()
    }
}

fn import_warning_oracle() -> tst::ImportWarningSetArchive {
    tst::ImportWarningSetArchive {
        cond_format_expr: Some(true),
        cond_format_stop_if_true: Some(false),
        ..Default::default()
    }
}

fn cell_spec_oracle() -> tst::CellSpecArchive {
    tst::CellSpecArchive {
        interaction_type: 3,
        chooser_control_start_w_first: Some(false),
        ..Default::default()
    }
}

fn list_entry_oracle(key: u32, populated: bool) -> tst::table_data_list::ListEntry {
    if populated {
        tst::table_data_list::ListEntry {
            key,
            refcount: 12,
            string: Some("雪 value".to_owned()),
            reference: Some(native_reference(101, Some(-7), Some(false))),
            formula: Some(formula_oracle()),
            format: Some(format_oracle()),
            custom_format: Some(custom_format_oracle()),
            rich_text_payload: Some(native_reference(102, None, None)),
            comment_storage: Some(native_reference(103, Some(4), None)),
            import_warning_set: Some(import_warning_oracle()),
            cell_spec: Some(cell_spec_oracle()),
        }
    } else {
        tst::table_data_list::ListEntry {
            key,
            refcount: 0,
            ..Default::default()
        }
    }
}

fn list_oracle() -> tst::TableDataList {
    tst::TableDataList {
        list_type: tst::table_data_list::ListType::Format as i32,
        next_list_id: 77,
        entries: vec![list_entry_oracle(19, true), list_entry_oracle(3, false)],
        segments: vec![
            native_reference(201, Some(9), Some(false)),
            native_reference(202, None, None),
        ],
        is_new_for_bnc: Some(false),
    }
}

fn segment_oracle() -> tst::TableDataListSegment {
    tst::TableDataListSegment {
        list_type: tst::table_data_list::ListType::Formula as i32,
        key_range: litchi_iwa_protos::tsp::Range {
            location: 0x1234,
            length: 0x5678,
        },
        entries: vec![list_entry_oracle(41, true), list_entry_oracle(2, false)],
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct ReferenceFact {
    identifier: u64,
    deprecated_type: Option<i32>,
    deprecated_is_external: Option<bool>,
}

fn strict_reference_fact(reference: ReferenceSnapshot) -> ReferenceFact {
    ReferenceFact {
        identifier: reference.identifier(),
        deprecated_type: reference.deprecated_type(),
        deprecated_is_external: reference.deprecated_is_external(),
    }
}

fn native_reference_fact(reference: &litchi_iwa_protos::tsp::Reference) -> ReferenceFact {
    ReferenceFact {
        identifier: reference.identifier,
        deprecated_type: reference.deprecated_type,
        deprecated_is_external: reference.deprecated_is_external,
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct ListEntryFact {
    key: u32,
    ref_count: u32,
    string_value: Option<String>,
    reference: Option<ReferenceFact>,
    formula: Option<Vec<u8>>,
    format: Option<Vec<u8>>,
    custom_format: Option<Vec<u8>>,
    rich_text_payload: Option<ReferenceFact>,
    comment_storage: Option<ReferenceFact>,
    import_warning_set: Option<Vec<u8>>,
    cell_spec: Option<Vec<u8>>,
}

fn strict_entry_fact(entry: TableDataListEntrySnapshot<'_>) -> ListEntryFact {
    ListEntryFact {
        key: entry.key(),
        ref_count: entry.ref_count(),
        string_value: entry.string_value().map(str::to_owned),
        reference: entry.reference().map(strict_reference_fact),
        formula: entry.formula().map(<[u8]>::to_vec),
        format: entry.format().map(<[u8]>::to_vec),
        custom_format: entry.custom_format().map(<[u8]>::to_vec),
        rich_text_payload: entry.rich_text_payload().map(strict_reference_fact),
        comment_storage: entry.comment_storage().map(strict_reference_fact),
        import_warning_set: entry.import_warning_set().map(<[u8]>::to_vec),
        cell_spec: entry.cell_spec().map(<[u8]>::to_vec),
    }
}

fn native_entry_fact(entry: &tst::table_data_list::ListEntry) -> ListEntryFact {
    ListEntryFact {
        key: entry.key,
        ref_count: entry.refcount,
        string_value: entry.string.clone(),
        reference: entry.reference.as_ref().map(native_reference_fact),
        formula: entry.formula.as_ref().map(|value| value.encode_to_vec()),
        format: entry.format.as_ref().map(|value| value.encode_to_vec()),
        custom_format: entry
            .custom_format
            .as_ref()
            .map(|value| value.encode_to_vec()),
        rich_text_payload: entry.rich_text_payload.as_ref().map(native_reference_fact),
        comment_storage: entry.comment_storage.as_ref().map(native_reference_fact),
        import_warning_set: entry
            .import_warning_set
            .as_ref()
            .map(|value| value.encode_to_vec()),
        cell_spec: entry.cell_spec.as_ref().map(|value| value.encode_to_vec()),
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct SegmentFact {
    raw: Vec<u8>,
    reference: ReferenceFact,
}

#[derive(Default)]
struct ListCollector {
    entries: Vec<ListEntryFact>,
    segments: Vec<SegmentFact>,
    source_range: Option<(usize, usize)>,
    borrowed_payloads: Vec<(usize, usize)>,
}

impl ListCollector {
    fn for_source(source: &[u8]) -> Self {
        let start = source.as_ptr() as usize;
        Self {
            source_range: Some((start, start.saturating_add(source.len()))),
            ..Default::default()
        }
    }

    fn assert_borrowed(&mut self, payload: &[u8]) {
        let Some((source_start, source_end)) = self.source_range else {
            return;
        };
        if payload.is_empty() {
            return;
        }
        let payload_start = payload.as_ptr() as usize;
        let payload_end = payload_start.saturating_add(payload.len());
        assert!(payload_start >= source_start);
        assert!(payload_end <= source_end);
        self.borrowed_payloads.push((payload_start, payload.len()));
    }
}

impl StorageVisitor for ListCollector {
    fn visit_list_entry(
        &mut self,
        entry: TableDataListEntrySnapshot<'_>,
    ) -> Result<(), DecodeError> {
        if let Some(string) = entry.string_value() {
            self.assert_borrowed(string.as_bytes());
        }
        for payload in [
            entry.formula(),
            entry.format(),
            entry.custom_format(),
            entry.import_warning_set(),
            entry.cell_spec(),
        ]
        .into_iter()
        .flatten()
        {
            self.assert_borrowed(payload);
        }
        self.entries.push(strict_entry_fact(entry));
        Ok(())
    }

    fn visit_list_segment(&mut self, reference: ReferenceRecord<'_>) -> Result<(), DecodeError> {
        self.assert_borrowed(reference.raw());
        self.segments.push(SegmentFact {
            raw: reference.raw().to_vec(),
            reference: strict_reference_fact(reference.reference()),
        });
        Ok(())
    }
}

fn list_minimal() -> Vec<u8> {
    let mut source = Vec::new();
    v(&mut source, 1, 1);
    v(&mut source, 2, 2);
    source
}

fn list_mutation_options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(
        source.len().saturating_add(1024),
        1_000_000,
        source.len().saturating_mul(40).saturating_add(1024),
        64,
        20_000,
        1_000_000,
    )
}

fn valid_control_cell_spec() -> Vec<u8> {
    let options = crate::table::cells::pop_up_menu::DecodeOptions::for_source(&[0; 128]);
    crate::table::cells::pop_up_menu::canonical_cell_spec(41, false, options)
        .unwrap()
        .into_bytes()
}

fn entry_minimal() -> Vec<u8> {
    let mut source = Vec::new();
    v(&mut source, 1, 1);
    v(&mut source, 2, 2);
    source
}

fn rich_text_entry(key: u32, payload_id: u64) -> Vec<u8> {
    let mut source = Vec::new();
    v(&mut source, 1, u64::from(key));
    v(&mut source, 2, 1);
    b(&mut source, 9, &reference(payload_id));
    source
}

fn comment_entry(key: u32, ref_count: u32, storage_id: u64) -> Vec<u8> {
    let mut source = Vec::new();
    v(&mut source, 1, u64::from(key));
    v(&mut source, 2, u64::from(ref_count));
    b(&mut source, 10, &reference(storage_id));
    source
}

fn range_minimal() -> Vec<u8> {
    let mut source = Vec::new();
    v(&mut source, 1, 4);
    v(&mut source, 2, 8);
    source
}

fn segment_minimal() -> Vec<u8> {
    let mut source = Vec::new();
    v(&mut source, 1, 1);
    b(&mut source, 2, &range_minimal());
    source
}

fn assert_invalid_list(source: &[u8], label: &str) {
    assert!(
        decode_table_data_list(source, options(source)).is_err(),
        "{label} unexpectedly decoded"
    );
}

fn assert_invalid_entry(source: &[u8], label: &str) {
    assert!(
        decode_table_data_list_entry(source, options(source)).is_err(),
        "{label} unexpectedly decoded"
    );
}

fn assert_invalid_segment(source: &[u8], label: &str) {
    assert!(
        decode_table_data_list_segment(source, options(source)).is_err(),
        "{label} unexpectedly decoded"
    );
}

#[cfg(test)]
mod headers_tests;
#[cfg(test)]
mod limits_tests;
#[cfg(test)]
mod lists_tests;
#[cfg(test)]
mod malformed_tests;
#[cfg(test)]
mod model_tests;
#[cfg(test)]
mod rewrites_tests;
#[cfg(test)]
mod tiles_tests;
#[cfg(test)]
mod visitors_tests;
