#![no_main]

//! Strict, source-preserving fuzzing for the native Numbers Duration
//! `FormatStructArchive` projection.
//!
//! Duration has a deliberately small semantic surface, but it shares its
//! envelope with every other Numbers display format. This target therefore
//! keeps the family boundary, canonical selected fields, opaque unknown wire
//! records, Buffa parity, and every finite preflight/execution budget hot.

use std::{hint::black_box, sync::OnceLock};

use libfuzzer_sys::fuzz_target;
use litchi_iwa_codecs::table::cells::duration_format as codec;

#[path = "numbers_table_cell_duration_format_codec/fixtures.rs"]
mod fixtures;
use fixtures::{
    exercise_all_valid_shapes, exercise_canonical_writes, exercise_invalid_writes,
    exercise_limit_guards, exercise_malformed_shapes,
};

const MAX_INPUT_BYTES: usize = 64 * 1024;
const MAX_OUTPUT_BYTES: usize = 128 * 1024;
const MAX_FIELDS: usize = 16 * 1024;
const MAX_WORK_BYTES: usize = 512 * 1024;
const MAX_RECURSION: u32 = 64;

const SELECTED_FIELDS: &[u32] = &[1, 7, 15, 16, 40];
const STYLES: [codec::DurationStyle; 3] = [
    codec::DurationStyle::Colon,
    codec::DurationStyle::Abbreviated,
    codec::DurationStyle::FullNames,
];
const UNITS: [codec::DurationUnit; 6] = [
    codec::DurationUnit::Weeks,
    codec::DurationUnit::Days,
    codec::DurationUnit::Hours,
    codec::DurationUnit::Minutes,
    codec::DurationUnit::Seconds,
    codec::DurationUnit::Milliseconds,
];

const VALID: &[u8] = &[
    0x08, 0x8c, 0x02, // format_type = 268
    0x38, 0x01, // duration_style = abbreviated
    0x78, 0x04, // duration_unit_largest = hours
    0x80, 0x01, 0x20, // duration_unit_smallest = milliseconds
    0xc0, 0x02, 0x01, // use_automatic_duration_units = true
];

const VALID_WITH_UNKNOWN: &[u8] = &[
    0x08, 0x8c, 0x02, 0xa0, 0x06, 0x81, 0x00, // unknown scalar
    0x38, 0x01, 0x78, 0x04, 0x80, 0x01, 0x20, 0xc0, 0x02, 0x01, 0xa3, 0x06, 0x98, 0x03, 0x09, 0xa4,
    0x06, // unknown group
];

const FIXED_CASES: &[&[u8]] = &[
    VALID,
    VALID_WITH_UNKNOWN,
    // Missing selected fields.
    &[0x08, 0x8c, 0x02, 0x38, 0x01, 0x78, 0x04, 0x80, 0x01, 0x20],
    &[0x38, 0x01, 0x78, 0x04, 0x80, 0x01, 0x20, 0xc0, 0x02, 0x01],
    // Duplicate selected fields.
    &[
        0x08, 0x8c, 0x02, 0x38, 0x01, 0x38, 0x00, 0x78, 0x04, 0x80, 0x01, 0x20, 0xc0, 0x02, 0x01,
    ],
    // Wrong wire types for field 1 and field 7.
    &[
        0x0a, 0x01, 0x01, 0x38, 0x01, 0x78, 0x04, 0x80, 0x01, 0x20, 0xc0, 0x02, 0x01,
    ],
    &[
        0x08, 0x8c, 0x02, 0x3a, 0x01, 0x01, 0x78, 0x04, 0x80, 0x01, 0x20, 0xc0, 0x02, 0x01,
    ],
    // A known sibling field belongs to another format family.
    &[
        0x08, 0x8c, 0x02, 0x10, 0x00, 0x38, 0x01, 0x78, 0x04, 0x80, 0x01, 0x20, 0xc0, 0x02, 0x01,
    ],
    // Invalid style, units, order, and Boolean domain.
    &[
        0x08, 0x8c, 0x02, 0x38, 0x03, 0x78, 0x04, 0x80, 0x01, 0x20, 0xc0, 0x02, 0x01,
    ],
    &[
        0x08, 0x8c, 0x02, 0x38, 0x01, 0x78, 0x03, 0x80, 0x01, 0x20, 0xc0, 0x02, 0x01,
    ],
    &[
        0x08, 0x8c, 0x02, 0x38, 0x01, 0x78, 0x10, 0x80, 0x01, 0x04, 0xc0, 0x02, 0x01,
    ],
    &[
        0x08, 0x8c, 0x02, 0x38, 0x01, 0x78, 0x04, 0x80, 0x01, 0x20, 0xc0, 0x02, 0x02,
    ],
    // Noncanonical unknown scalar and a malformed group remain source data
    // only after the selected fields have already been parsed.
    &[
        0x08, 0x8c, 0x02, 0xa0, 0x06, 0x81, 0x00, 0x38, 0x01, 0x78, 0x04, 0x80, 0x01, 0x20, 0xc0,
        0x02, 0x01, 0xa3, 0x06, 0x08, 0x01,
    ],
    &[
        0x08, 0x8c, 0x02, 0x38, 0x01, 0x78, 0x04, 0x80, 0x01, 0x20, 0xc0, 0x02, 0x01, 0xa3, 0x06,
        0xac, 0x06,
    ],
    // Wrong-family format discriminator.
    &[
        0x08, 0x80, 0x02, 0x38, 0x01, 0x78, 0x04, 0x80, 0x01, 0x20, 0xc0, 0x02, 0x01,
    ],
];

fuzz_target!(|data: &[u8]| {
    let Some(source) = normalize_input(data) else {
        return;
    };
    exercise_source(&source, data);

    // Keep semantic and resource-boundary assertions reachable even when a
    // campaign starts with only malformed or random bytes.
    static FIXTURES: OnceLock<()> = OnceLock::new();
    FIXTURES.get_or_init(|| {
        for fixed in FIXED_CASES {
            exercise_source(fixed, b"fixed-duration-format");
        }
        exercise_all_valid_shapes();
        exercise_malformed_shapes();
        exercise_invalid_writes();
        exercise_canonical_writes();
        exercise_limit_guards();
    });
});

fn normalize_input(data: &[u8]) -> Option<Vec<u8>> {
    if let Some(encoded) = data.strip_prefix(b"hex:") {
        return decode_hex(encoded);
    }
    (data.len() <= MAX_INPUT_BYTES).then(|| data.to_vec())
}

fn decode_hex(encoded: &[u8]) -> Option<Vec<u8>> {
    if encoded.len() > MAX_INPUT_BYTES.saturating_mul(2).saturating_add(16) {
        return None;
    }
    let mut output = Vec::with_capacity(encoded.len() / 2);
    let mut high = None;
    for byte in encoded.iter().copied() {
        if byte.is_ascii_whitespace() {
            continue;
        }
        let nibble = hex_nibble(byte)?;
        if let Some(high_nibble) = high.take() {
            output.push((high_nibble << 4) | nibble);
            if output.len() > MAX_INPUT_BYTES {
                return None;
            }
        } else {
            high = Some(nibble);
        }
    }
    high.is_none().then_some(output)
}

fn hex_nibble(byte: u8) -> Option<u8> {
    match byte {
        b'0'..=b'9' => Some(byte - b'0'),
        b'a'..=b'f' => Some(byte - b'a' + 10),
        b'A'..=b'F' => Some(byte - b'A' + 10),
        _ => None,
    }
}

fn options(source: &[u8]) -> codec::DecodeOptions {
    codec::DecodeOptions::new(
        MAX_INPUT_BYTES.max(source.len()),
        MAX_OUTPUT_BYTES.max(source.len()),
        MAX_FIELDS,
        MAX_WORK_BYTES,
        MAX_RECURSION,
        0,
        0,
        0,
    )
}

fn exercise_source(source: &[u8], data: &[u8]) {
    let before = source.to_vec();
    let decode_options = options(source);
    let scalar = codec::decode_duration_format(source, decode_options);
    assert_eq!(
        source,
        before.as_slice(),
        "scalar decode modified its source"
    );
    let reported = codec::decode_duration_format_with_report(source, decode_options);
    assert_eq!(
        source,
        before.as_slice(),
        "reported decode modified its source"
    );

    match (scalar, reported) {
        (Ok(snapshot), Ok((reported_snapshot, report))) => {
            assert_eq!(snapshot, reported_snapshot);
            assert_snapshot(snapshot);
            assert_eq!(snapshot.raw(), source);
            assert_borrowed(source, snapshot.raw());
            assert_decode_report(report, source.len());
            black_box((snapshot, report));
            exercise_rewrites(source, snapshot, data, &before);
            exercise_limit_profiles(source, report);
        },
        (Err(scalar_error), Err(reported_error)) => {
            assert_eq!(
                scalar_error, reported_error,
                "Duration scalar/report failures are not deterministic"
            );
            observe_error(scalar_error);
            observe_error(reported_error);
        },
        (scalar_result, reported_result) => panic!(
            "Duration scalar/report disagreement: scalar={scalar_result:?}, report={reported_result:?}"
        ),
    }

    assert_eq!(
        source,
        before.as_slice(),
        "Duration probes modified their source"
    );
}

fn assert_snapshot(snapshot: codec::DurationFormatSnapshot<'_>) {
    assert_eq!(snapshot.format_type(), codec::NATIVE_DURATION_FORMAT_TYPE);
    assert!(STYLES.contains(&snapshot.style().expect("valid Duration style")));
    assert!(UNITS.contains(&snapshot.largest_unit().expect("valid largest unit")));
    assert!(UNITS.contains(&snapshot.smallest_unit().expect("valid smallest unit")));
    assert!(snapshot.largest_unit().unwrap() <= snapshot.smallest_unit().unwrap());
    black_box(snapshot.is_automatic());
}

fn assert_decode_report(report: codec::DecodeReport, source_len: usize) {
    assert_eq!(report.input_bytes(), source_len);
    assert_eq!(report.output_bytes(), 0);
    assert!(report.input_bytes() <= MAX_INPUT_BYTES.max(source_len));
    assert!(report.fields() <= MAX_FIELDS);
    assert!(report.work_bytes() <= MAX_WORK_BYTES);
    assert!(report.max_depth() <= MAX_RECURSION);
    assert_eq!(report.references(), 0);
    assert_eq!(report.items(), 0);
    assert_eq!(report.text_bytes(), 0);
    assert_eq!(report.allocations(), 0);
    assert_eq!(report.retained_bytes(), 0);
    assert_eq!(report.scratch_bytes(), 0);
}

fn assert_borrowed(source: &[u8], borrowed: &[u8]) {
    if borrowed.is_empty() {
        return;
    }
    let source_start = source.as_ptr() as usize;
    let source_end = source_start
        .checked_add(source.len())
        .expect("bounded source pointer range");
    let borrowed_start = borrowed.as_ptr() as usize;
    let borrowed_end = borrowed_start
        .checked_add(borrowed.len())
        .expect("bounded borrowed pointer range");
    assert!(
        borrowed_start >= source_start && borrowed_end <= source_end,
        "Duration snapshot did not borrow from its source"
    );
}

fn exercise_rewrites(
    source: &[u8],
    snapshot: codec::DurationFormatSnapshot<'_>,
    data: &[u8],
    before: &[u8],
) {
    let preserved = codec::DurationFormatWrite::from_snapshot(snapshot);
    let requested = requested_write(data, snapshot);
    for write in [preserved, requested] {
        exercise_one_rewrite(source, snapshot, write, before);
    }
}

fn exercise_one_rewrite(
    source: &[u8],
    snapshot: codec::DurationFormatSnapshot<'_>,
    write: codec::DurationFormatWrite,
    before: &[u8],
) {
    let (_, source_report) = codec::decode_duration_format_with_report(source, options(source))
        .expect("successful Duration source should report before rewrite");
    let prepared = match codec::prepare_duration_format_rewrite(source, write, options(source)) {
        Ok(prepared) => prepared,
        Err(preparation_error) => {
            let rewrite_error = codec::rewrite_duration_format(source, write, options(source))
                .expect_err("rewrite succeeded after prepare failed");
            assert_eq!(
                preparation_error, rewrite_error,
                "Duration prepare/rewrite failures are not deterministic"
            );
            observe_error(preparation_error);
            return;
        },
    };
    assert_eq!(source, before, "prepare modified its source");

    let requirements = prepared.execution_requirements();
    assert_rewrite_requirements(requirements, source.len());
    assert_prepared_report(prepared.prepare_report(), requirements);

    let output = prepared
        .execute(codec::RewriteExecutionLimits::exact(requirements))
        .unwrap_or_else(|error| panic!("exact Duration rewrite failed: {error}"));
    assert_eq!(source, before, "execute modified its source");
    assert_eq!(output.bytes().len(), requirements.output_bytes());
    assert_output_report(output.report(), requirements);

    let (readback, candidate_report) =
        codec::decode_duration_format_with_report(output.bytes(), options(output.bytes()))
            .unwrap_or_else(|error| panic!("Duration candidate readback failed: {error}"));
    assert_eq!(codec::DurationFormatWrite::from_snapshot(readback), write);
    assert_candidate_report(candidate_report, requirements, source_report.work_bytes());
    assert_known_unknown_spans_preserved(source, output.bytes());
    if write == codec::DurationFormatWrite::from_snapshot(snapshot) {
        assert_eq!(output.bytes(), source, "preserving rewrite was not a no-op");
    }

    let one_shot = codec::rewrite_duration_format(source, write, options(source))
        .unwrap_or_else(|error| panic!("one-shot Duration rewrite failed: {error}"));
    assert_eq!(one_shot.bytes(), output.bytes());
    assert_eq!(one_shot.report(), output.report());
    exercise_rewrite_limit_failures(source, write, prepared, requirements);
    black_box(output);
}

fn requested_write(
    data: &[u8],
    snapshot: codec::DurationFormatSnapshot<'_>,
) -> codec::DurationFormatWrite {
    let style_index = usize::from(data.first().copied().unwrap_or_default()) % STYLES.len();
    let largest_index = usize::from(data.get(1).copied().unwrap_or_default()) % UNITS.len();
    let remaining = UNITS.len() - largest_index;
    let smallest_index =
        largest_index + usize::from(data.get(2).copied().unwrap_or_default()) % remaining;
    let automatic = data.get(3).copied().unwrap_or_default() & 1 != 0;
    // Include source values in the selection so a fuzzer can cheaply reach
    // no-op rewrites as well as every typed writer combination.
    let style = if data.first().is_none() {
        snapshot.style().expect("valid source style")
    } else {
        STYLES[style_index]
    };
    codec::DurationFormatWrite::from_parts(
        style,
        UNITS[largest_index],
        UNITS[smallest_index],
        automatic,
    )
}

fn assert_rewrite_requirements(
    requirements: codec::RewriteExecutionRequirements,
    source_len: usize,
) {
    assert!(requirements.output_bytes() > 0);
    assert!(requirements.fields() >= SELECTED_FIELDS.len());
    assert!(requirements.work_bytes() >= requirements.output_bytes());
    assert!(requirements.max_depth() <= MAX_RECURSION);
    assert_eq!(requirements.references(), 0);
    assert_eq!(requirements.items(), 0);
    assert_eq!(requirements.text_bytes(), 0);
    assert_eq!(requirements.allocations(), 1);
    assert_eq!(requirements.scratch_bytes(), 0);
    assert_eq!(
        requirements.retained_bytes(),
        source_len
            .checked_add(requirements.output_bytes())
            .expect("bounded retained bytes")
    );
}

fn assert_prepared_report(
    report: codec::DecodeReport,
    requirements: codec::RewriteExecutionRequirements,
) {
    assert_eq!(report.input_bytes(), 0);
    assert_eq!(report.output_bytes(), requirements.output_bytes());
    assert_eq!(report.fields(), requirements.fields());
    assert_eq!(report.work_bytes(), requirements.work_bytes());
    assert_eq!(report.max_depth(), requirements.max_depth());
    assert_eq!(report.references(), requirements.references());
    assert_eq!(report.items(), requirements.items());
    assert_eq!(report.text_bytes(), requirements.text_bytes());
    assert_eq!(report.allocations(), requirements.allocations());
    assert_eq!(report.retained_bytes(), requirements.retained_bytes());
    assert_eq!(report.scratch_bytes(), requirements.scratch_bytes());
}

fn assert_output_report(
    report: codec::DecodeReport,
    requirements: codec::RewriteExecutionRequirements,
) {
    assert_eq!(report.input_bytes(), 0);
    assert_eq!(report.output_bytes(), requirements.output_bytes());
    assert_eq!(report.fields(), requirements.fields());
    assert_eq!(report.work_bytes(), requirements.work_bytes());
    assert_eq!(report.max_depth(), requirements.max_depth());
    assert_eq!(report.references(), requirements.references());
    assert_eq!(report.items(), requirements.items());
    assert_eq!(report.text_bytes(), requirements.text_bytes());
    assert_eq!(report.allocations(), requirements.allocations());
    assert_eq!(report.retained_bytes(), requirements.retained_bytes());
    assert_eq!(report.scratch_bytes(), requirements.scratch_bytes());
}

fn assert_candidate_report(
    report: codec::DecodeReport,
    requirements: codec::RewriteExecutionRequirements,
    source_work_bytes: usize,
) {
    assert_eq!(report.input_bytes(), requirements.output_bytes());
    assert_eq!(report.output_bytes(), 0);
    assert_eq!(report.fields(), requirements.fields());
    assert_eq!(
        report.work_bytes(),
        requirements
            .work_bytes()
            .checked_sub(source_work_bytes)
            .and_then(|work| work.checked_sub(requirements.output_bytes()))
            .expect("candidate work is smaller than total rewrite work")
    );
    assert_eq!(report.max_depth(), requirements.max_depth());
    assert_eq!(report.references(), 0);
    assert_eq!(report.items(), 0);
    assert_eq!(report.text_bytes(), 0);
    assert_eq!(report.allocations(), 0);
    assert_eq!(report.retained_bytes(), 0);
    assert_eq!(report.scratch_bytes(), 0);
}

fn assert_known_unknown_spans_preserved(source: &[u8], candidate: &[u8]) {
    let source_shape = parse_root_shape(source)
        .expect("successful Duration source must have valid root wire records");
    let candidate_shape = parse_root_shape(candidate)
        .expect("rewritten Duration candidate must have valid root wire records");
    assert_eq!(
        source_shape, candidate_shape,
        "Duration rewrite changed selected order or unknown-span bytes"
    );
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum RootField<'source> {
    Selected(u32),
    Unknown(&'source [u8]),
}

fn parse_root_shape(source: &[u8]) -> Option<Vec<RootField<'_>>> {
    let mut fields = Vec::new();
    let mut offset = 0usize;
    while offset < source.len() {
        let start = offset;
        let (number, wire, key_len) = read_wire_key(source, offset)?;
        offset = offset.checked_add(key_len)?;
        offset = skip_wire_value(source, offset, wire, number, 0)?;
        let raw = source.get(start..offset)?;
        let field = if SELECTED_FIELDS.contains(&number) {
            RootField::Selected(number)
        } else {
            RootField::Unknown(raw)
        };
        fields.push(field);
    }
    Some(fields)
}

fn read_wire_key(source: &[u8], offset: usize) -> Option<(u32, u8, usize)> {
    let (key, consumed, canonical) = read_wire_varint(source, offset)?;
    if !canonical {
        return None;
    }
    let number = u32::try_from(key >> 3).ok()?;
    let wire = u8::try_from(key & 7).ok()?;
    (number != 0 && number <= 0x1fff_ffff).then_some((number, wire, consumed))
}

fn skip_wire_value(
    source: &[u8],
    offset: usize,
    wire: u8,
    field_number: u32,
    depth: usize,
) -> Option<usize> {
    match wire {
        // Unknown scalar values intentionally allow relaxed varints, matching
        // the production source-preservation path.
        0 => {
            let (_, consumed, _) = read_wire_varint(source, offset)?;
            offset.checked_add(consumed)
        },
        1 => offset.checked_add(8).filter(|end| *end <= source.len()),
        2 => {
            let (length, consumed, canonical) = read_wire_varint(source, offset)?;
            if !canonical {
                return None;
            }
            let payload_start = offset.checked_add(consumed)?;
            let payload_len = usize::try_from(length).ok()?;
            payload_start
                .checked_add(payload_len)
                .filter(|end| *end <= source.len())
        },
        3 => skip_wire_group(source, offset, field_number, depth),
        // End-group records are consumed by skip_wire_group and invalid at the
        // root or as a value of another non-group field.
        4 => None,
        5 => offset.checked_add(4).filter(|end| *end <= source.len()),
        _ => None,
    }
}

fn skip_wire_group(
    source: &[u8],
    mut offset: usize,
    root_number: u32,
    depth: usize,
) -> Option<usize> {
    if depth >= MAX_RECURSION as usize {
        return None;
    }
    let mut stack = [0u32; MAX_RECURSION as usize];
    stack[0] = root_number;
    let mut stack_len = 1usize;
    while offset < source.len() {
        let (number, wire, key_len) = read_wire_key(source, offset)?;
        offset = offset.checked_add(key_len)?;
        match wire {
            3 => {
                if stack_len >= MAX_RECURSION as usize {
                    return None;
                }
                stack[stack_len] = number;
                stack_len += 1;
            },
            4 => {
                if stack_len == 0 || stack[stack_len - 1] != number {
                    return None;
                }
                stack_len -= 1;
                if stack_len == 0 {
                    return Some(offset);
                }
            },
            _ => {
                offset = skip_wire_value(source, offset, wire, number, depth + stack_len)?;
            },
        }
    }
    None
}

fn read_wire_varint(source: &[u8], offset: usize) -> Option<(u64, usize, bool)> {
    let mut value = 0u64;
    let mut shift = 0u32;
    let mut cursor = offset;
    while cursor < source.len() && cursor.checked_sub(offset)? < 10 {
        let byte = source[cursor];
        let part = u64::from(byte & 0x7f);
        if shift == 63 && part > 1 {
            return None;
        }
        value |= part.checked_shl(shift)?;
        cursor += 1;
        if byte & 0x80 == 0 {
            let consumed = cursor.checked_sub(offset)?;
            return Some((value, consumed, encoded_wire_varint_len(value) == consumed));
        }
        shift += 7;
    }
    None
}

const fn encoded_wire_varint_len(value: u64) -> usize {
    if value == 0 {
        1
    } else {
        (64usize - value.leading_zeros() as usize).div_ceil(7)
    }
}

fn exercise_rewrite_limit_failures(
    source: &[u8],
    write: codec::DurationFormatWrite,
    prepared: codec::PreparedDurationFormatRewrite<'_>,
    requirements: codec::RewriteExecutionRequirements,
) {
    let exact = codec::RewriteExecutionLimits::exact(requirements);
    let probes = [
        (requirements.output_bytes() > 0).then(|| {
            (
                exact.with_output_bytes(requirements.output_bytes().saturating_sub(1)),
                "output",
                0u8,
            )
        }),
        (requirements.fields() > 0).then(|| {
            (
                exact.with_fields(requirements.fields().saturating_sub(1)),
                "fields",
                1u8,
            )
        }),
        (requirements.work_bytes() > 0).then(|| {
            (
                exact.with_work_bytes(requirements.work_bytes().saturating_sub(1)),
                "work",
                2u8,
            )
        }),
        (requirements.max_depth() > 0).then(|| {
            (
                exact.with_max_depth(requirements.max_depth().saturating_sub(1)),
                "nesting",
                3u8,
            )
        }),
        (requirements.allocations() > 0).then(|| {
            (
                exact.with_allocations(requirements.allocations().saturating_sub(1)),
                "allocation",
                4u8,
            )
        }),
        (requirements.retained_bytes() > 0).then(|| {
            (
                exact.with_retained_bytes(requirements.retained_bytes().saturating_sub(1)),
                "retained",
                5u8,
            )
        }),
    ];
    for (limits, name, kind) in probes.into_iter().flatten() {
        let error = prepared
            .execute(limits)
            .expect_err("Duration rewrite accepted a strict one-below limit");
        let limit = error
            .resource_limit()
            .unwrap_or_else(|| panic!("Duration {name} failure had no typed limit"));
        assert!(
            matches_rewrite_limit(kind, limit),
            "unexpected Duration {name} limit: {limit:?}"
        );
        observe_error(error);
    }

    // Scratch is intentionally zero for this codec. Exercise that exact edge
    // explicitly while the other dimensions are at their requirements.
    let scratch_zero = prepared
        .execute(exact.with_scratch_bytes(0))
        .expect("zero scratch budget should execute");
    assert_eq!(scratch_zero.bytes().len(), requirements.output_bytes());
    black_box(scratch_zero);

    // A failed execution must not consume the prepared source or request.
    let replay = codec::rewrite_duration_format(source, write, options(source));
    if let Err(error) = replay {
        observe_error(error);
    }
}

fn matches_rewrite_limit(kind: u8, limit: codec::DecodeLimit) -> bool {
    match kind {
        0 => matches!(limit, codec::DecodeLimit::OutputBytes { .. }),
        1 => matches!(limit, codec::DecodeLimit::Fields { .. }),
        2 => matches!(limit, codec::DecodeLimit::Work { .. }),
        3 => matches!(limit, codec::DecodeLimit::Nesting { .. }),
        4 => matches!(limit, codec::DecodeLimit::Allocation { .. }),
        5 => matches!(limit, codec::DecodeLimit::Retained { .. }),
        _ => false,
    }
}

fn exercise_limit_profiles(source: &[u8], report: codec::DecodeReport) {
    if source.is_empty() {
        return;
    }
    let input_limited = codec::DecodeOptions::new(
        source.len() - 1,
        MAX_OUTPUT_BYTES.max(source.len()),
        MAX_FIELDS,
        MAX_WORK_BYTES,
        MAX_RECURSION,
        0,
        0,
        0,
    );
    assert_decode_limit(source, input_limited, |limit| {
        matches!(limit, codec::DecodeLimit::InputBytes { .. })
    });

    if report.fields() > 0 {
        let limited = codec::DecodeOptions::new(
            MAX_INPUT_BYTES.max(source.len()),
            MAX_OUTPUT_BYTES.max(source.len()),
            report.fields() - 1,
            MAX_WORK_BYTES,
            MAX_RECURSION,
            0,
            0,
            0,
        );
        assert_decode_limit(source, limited, |limit| {
            matches!(limit, codec::DecodeLimit::Fields { .. })
        });
    }

    if report.work_bytes() > 0 {
        let limited = codec::DecodeOptions::new(
            MAX_INPUT_BYTES.max(source.len()),
            MAX_OUTPUT_BYTES.max(source.len()),
            MAX_FIELDS,
            report.work_bytes() - 1,
            MAX_RECURSION,
            0,
            0,
            0,
        );
        assert_decode_limit(source, limited, |limit| {
            matches!(limit, codec::DecodeLimit::Work { .. })
        });
    }

    if report.max_depth() > 0 {
        let limited = codec::DecodeOptions::new(
            MAX_INPUT_BYTES.max(source.len()),
            MAX_OUTPUT_BYTES.max(source.len()),
            MAX_FIELDS,
            MAX_WORK_BYTES,
            report.max_depth() - 1,
            0,
            0,
            0,
        );
        assert_decode_limit(source, limited, |limit| {
            matches!(limit, codec::DecodeLimit::Nesting { .. })
        });
    }
}

fn assert_decode_limit(
    source: &[u8],
    options: codec::DecodeOptions,
    predicate: impl FnOnce(codec::DecodeLimit) -> bool,
) {
    let scalar = codec::decode_duration_format(source, options);
    let reported = codec::decode_duration_format_with_report(source, options);
    let scalar_error = scalar.expect_err("resource-limited Duration scalar decode succeeded");
    let reported_error = reported.expect_err("resource-limited Duration report decode succeeded");
    assert_eq!(
        scalar_error, reported_error,
        "Duration scalar/report resource failures are not deterministic"
    );
    let limit = scalar_error
        .resource_limit()
        .expect("Duration resource failure did not expose a typed limit");
    assert!(
        predicate(limit),
        "unexpected Duration resource limit: {limit:?}"
    );
    observe_error(scalar_error);
    observe_error(reported_error);
}

fn observe_error(error: codec::DecodeError) {
    black_box(error);
    black_box(error.to_string());
    black_box(format_args!("{error:?}"));
}
