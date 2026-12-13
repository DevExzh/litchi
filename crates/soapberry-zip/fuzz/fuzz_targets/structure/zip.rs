//! Builds ZIP archives whose local headers, central directory, data
//! descriptors and ZIP64 fields disagree in controlled ways.
//!
//! The members are read from a well-formed source archive, then written again
//! with the framing chosen by [`Plan`]. A plan with no defects reproduces the
//! members exactly, so callers can compare limit boundaries on the clean
//! archive and only check the error-or-bounded-success contract on the rest.

#![allow(dead_code)]

use libfuzzer_sys::arbitrary::{Result, Unstructured};
use soapberry_zip::{crc32, office::StreamingArchiveWriter};

const LOCAL: u32 = 0x0403_4b50;
const CENTRAL: u32 = 0x0201_4b50;
const END: u32 = 0x0605_4b50;
const END64: u32 = 0x0606_4b50;
const LOCATOR64: u32 = 0x0706_4b50;
const DESCRIPTOR: u32 = 0x0807_4b50;
const WIDE: u32 = u32::MAX;

/// One member as it appears in a consistent archive.
#[derive(Clone, Debug)]
pub struct Member {
    pub name: Vec<u8>,
    pub method: u16,
    pub crc: u32,
    pub expanded: u64,
    pub payload: Vec<u8>,
}

impl Member {
    pub fn stored(name: &str, data: &[u8]) -> Self {
        Self {
            name: name.as_bytes().to_vec(),
            method: 0,
            crc: crc32(data),
            expanded: data.len() as u64,
            payload: data.to_vec(),
        }
    }

    /// A deflated member, compressed by the archive writer.
    pub fn deflated(name: &str, data: &[u8]) -> Self {
        let mut writer = StreamingArchiveWriter::new(Default::default());
        writer.write_deflated_sized(name, data).unwrap();
        let mut members = members(&writer.finish_to_bytes().unwrap()).unwrap();
        members.pop().unwrap()
    }
}

fn u16_at(bytes: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(bytes.get(at..at + 2)?.try_into().ok()?))
}

fn u32_at(bytes: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(bytes.get(at..at + 4)?.try_into().ok()?))
}

fn u64_at(bytes: &[u8], at: usize) -> Option<u64> {
    Some(u64::from_le_bytes(bytes.get(at..at + 8)?.try_into().ok()?))
}

/// Reads the members of a consistent archive in central-directory order.
pub fn members(archive: &[u8]) -> Option<Vec<Member>> {
    let end = (0..=archive.len().checked_sub(22)?)
        .rev()
        .find(|&at| u32_at(archive, at) == Some(END))?;
    let mut count = u64::from(u16_at(archive, end + 10)?);
    let mut at = u32_at(archive, end + 16)? as u64;
    if count == 0xffff || at == u64::from(WIDE) {
        let locator = end.checked_sub(20)?;
        if u32_at(archive, locator)? != LOCATOR64 {
            return None;
        }
        let record = usize::try_from(u64_at(archive, locator + 8)?).ok()?;
        count = u64_at(archive, record + 32)?;
        at = u64_at(archive, record + 48)?;
    }
    let mut at = usize::try_from(at).ok()?;
    let mut out = Vec::new();
    for _ in 0..count {
        if u32_at(archive, at)? != CENTRAL {
            return None;
        }
        let method = u16_at(archive, at + 10)?;
        let crc = u32_at(archive, at + 16)?;
        let mut compressed = u64::from(u32_at(archive, at + 20)?);
        let mut expanded = u64::from(u32_at(archive, at + 24)?);
        let name_len = usize::from(u16_at(archive, at + 28)?);
        let extra_len = usize::from(u16_at(archive, at + 30)?);
        let comment_len = usize::from(u16_at(archive, at + 32)?);
        let mut offset = u64::from(u32_at(archive, at + 42)?);
        let name = archive.get(at + 46..at + 46 + name_len)?.to_vec();
        let extra = archive.get(at + 46 + name_len..at + 46 + name_len + extra_len)?;
        let mut field = 0;
        while field + 4 <= extra.len() {
            let id = u16_at(extra, field)?;
            let size = usize::from(u16_at(extra, field + 2)?);
            if id == 1 {
                let mut value = field + 4;
                for slot in [&mut expanded, &mut compressed, &mut offset] {
                    if *slot == u64::from(WIDE) {
                        *slot = u64_at(extra, value)?;
                        value += 8;
                    }
                }
            }
            field += 4 + size;
        }
        let local = usize::try_from(offset).ok()?;
        if u32_at(archive, local)? != LOCAL {
            return None;
        }
        let data = local
            + 30
            + usize::from(u16_at(archive, local + 26)?)
            + usize::from(u16_at(archive, local + 28)?);
        let payload = archive
            .get(data..data.checked_add(usize::try_from(compressed).ok()?)?)?
            .to_vec();
        out.push(Member {
            name,
            method,
            crc,
            expanded,
            payload,
        });
        at += 46 + name_len + extra_len + comment_len;
    }
    Some(out)
}

/// Which ZIP64 value a widened field carries.
#[derive(Clone, Copy, Debug)]
pub enum Wide {
    /// The real value.
    Exact,
    /// A value near `u64::MAX`.
    Huge,
    /// A value just past the end of the archive.
    PastEnd(u8),
    /// The extra field is too short to hold the value.
    Truncated,
    /// The header says the field is widened but no ZIP64 extra is present.
    Missing,
    /// Two ZIP64 extra fields with different values.
    Repeated,
}

/// One way the framing of a member can disagree with itself.
#[derive(Clone, Copy, Debug)]
pub enum Defect {
    /// The local header names a different member.
    LocalName,
    /// The local header sizes differ from the central sizes.
    LocalSizes { compressed: i8, expanded: i8 },
    /// The central sizes differ from the payload.
    CentralSizes { compressed: i8, expanded: i8 },
    /// The local header uses the other compression method.
    LocalMethod,
    /// The central record uses the other compression method, or an unknown one.
    CentralMethod(u16),
    /// The checksum in both headers is wrong.
    Checksum,
    /// The central offset is moved by a few bytes.
    Offset(i16),
    /// The central record points at the previous member's local header.
    SharePrevious,
    /// The central record points inside the previous member's payload,
    /// where a copy of this member's local header and payload is stored.
    NestInPrevious,
    /// The central directory lists the member twice.
    Duplicate { second_copy: bool },
    /// The data descriptor sizes differ from the central sizes.
    Descriptor {
        compressed: i8,
        expanded: i8,
        wide: bool,
        signature: bool,
    },
    /// The central record uses ZIP64 fields with the given values.
    Zip64 {
        fields: u8,
        value: Wide,
        local: bool,
    },
}

/// Defects of the end-of-central-directory records.
#[derive(Clone, Copy, Debug, Default)]
pub struct Tail {
    pub count_delta: i8,
    pub offset_delta: i8,
    pub size_delta: i8,
    pub zip64: bool,
    pub prefix: u8,
    pub suffix: u8,
}

#[derive(Clone, Debug, Default)]
pub struct Plan {
    /// Defects by member index.
    pub defects: Vec<(usize, Defect)>,
    pub tail: Tail,
}

impl Plan {
    pub fn is_clean(&self) -> bool {
        self.defects.is_empty()
            && self.tail.count_delta == 0
            && self.tail.offset_delta == 0
            && self.tail.size_delta == 0
            && self.tail.prefix == 0
            && self.tail.suffix == 0
    }

    /// Chooses up to `max_defects` defects for an archive of `members`.
    pub fn arbitrary(u: &mut Unstructured<'_>, members: usize, max_defects: usize) -> Result<Self> {
        let mut plan = Self::default();
        let defects = u.int_in_range(0..=max_defects)?;
        for _ in 0..defects {
            if members == 0 {
                break;
            }
            let index = u.choose_index(members)?;
            plan.defects.push((index, defect(u)?));
        }
        if u.ratio(1, 4)? {
            plan.tail = Tail {
                count_delta: u.int_in_range(-2..=2)?,
                offset_delta: u.int_in_range(-4..=4)?,
                size_delta: u.int_in_range(-4..=4)?,
                zip64: u.arbitrary()?,
                prefix: u.int_in_range(0..=8)?,
                suffix: u.int_in_range(0..=8)?,
            };
        } else {
            plan.tail.zip64 = u.ratio(1, 8)?;
        }
        Ok(plan)
    }
}

fn wide(u: &mut Unstructured<'_>) -> Result<Wide> {
    Ok(match u.int_in_range(0..=5)? {
        0 => Wide::Exact,
        1 => Wide::Huge,
        2 => Wide::PastEnd(u.arbitrary()?),
        3 => Wide::Truncated,
        4 => Wide::Missing,
        _ => Wide::Repeated,
    })
}

fn defect(u: &mut Unstructured<'_>) -> Result<Defect> {
    let small = |u: &mut Unstructured<'_>| u.int_in_range(-3i8..=3);
    Ok(match u.int_in_range(0..=11)? {
        0 => Defect::LocalName,
        1 => Defect::LocalSizes {
            compressed: small(u)?,
            expanded: small(u)?,
        },
        2 => Defect::CentralSizes {
            compressed: small(u)?,
            expanded: small(u)?,
        },
        3 => Defect::LocalMethod,
        4 => Defect::CentralMethod(*u.choose(&[0u16, 8, 9, 12, 14, 99])?),
        5 => Defect::Checksum,
        6 => Defect::Offset(u.int_in_range(-64i16..=64)?),
        7 => Defect::SharePrevious,
        8 => Defect::NestInPrevious,
        9 => Defect::Duplicate {
            second_copy: u.arbitrary()?,
        },
        10 => Defect::Descriptor {
            compressed: small(u)?,
            expanded: small(u)?,
            wide: u.arbitrary()?,
            signature: u.arbitrary()?,
        },
        _ => Defect::Zip64 {
            fields: u.int_in_range(1..=7)?,
            value: wide(u)?,
            local: u.arbitrary()?,
        },
    })
}

fn put16(out: &mut Vec<u8>, value: u16) {
    out.extend_from_slice(&value.to_le_bytes());
}

fn put32(out: &mut Vec<u8>, value: u32) {
    out.extend_from_slice(&value.to_le_bytes());
}

fn put64(out: &mut Vec<u8>, value: u64) {
    out.extend_from_slice(&value.to_le_bytes());
}

fn shift(value: u64, delta: i64) -> u64 {
    value.saturating_add_signed(delta)
}

fn narrow(value: u64) -> u32 {
    u32::try_from(value).unwrap_or(WIDE)
}

/// Header fields of one record before encoding.
#[derive(Clone)]
struct Fields {
    name: Vec<u8>,
    flags: u16,
    method: u16,
    crc: u32,
    compressed: u64,
    expanded: u64,
    offset: u64,
    /// ZIP64 field mask: 1 expanded, 2 compressed, 4 offset.
    wide: u8,
    wide_value: Wide,
}

fn zip64_extra(fields: &Fields, local: bool, archive_end: u64) -> Vec<u8> {
    let mut values = Vec::new();
    let candidates = [
        (1, fields.expanded),
        (2, fields.compressed),
        (4, fields.offset),
    ];
    for (bit, real) in candidates {
        if fields.wide & bit == 0 || (local && bit == 4) {
            continue;
        }
        let value = match fields.wide_value {
            Wide::Huge => u64::MAX - u64::from(bit),
            Wide::PastEnd(extra) => archive_end + u64::from(extra),
            _ => real,
        };
        put64(&mut values, value);
    }
    let mut extra = Vec::new();
    match fields.wide_value {
        Wide::Missing => {},
        Wide::Truncated => {
            put16(&mut extra, 1);
            let short = values.len().saturating_sub(3);
            put16(&mut extra, short as u16);
            extra.extend_from_slice(&values[..short]);
        },
        Wide::Repeated => {
            for copy in 0..2u64 {
                put16(&mut extra, 1);
                put16(&mut extra, values.len() as u16);
                for chunk in values.chunks(8) {
                    let value = u64::from_le_bytes(chunk.try_into().unwrap());
                    put64(&mut extra, value + copy);
                }
            }
        },
        _ => {
            put16(&mut extra, 1);
            put16(&mut extra, values.len() as u16);
            extra.extend_from_slice(&values);
        },
    }
    extra
}

fn local_header(out: &mut Vec<u8>, fields: &Fields, archive_end: u64) {
    put32(out, LOCAL);
    put16(out, if fields.wide != 0 { 45 } else { 20 });
    put16(out, fields.flags);
    put16(out, fields.method);
    put32(out, 0);
    put32(out, fields.crc);
    let extra = if fields.wide & 3 != 0 {
        put32(
            out,
            if fields.wide & 2 != 0 {
                WIDE
            } else {
                narrow(fields.compressed)
            },
        );
        put32(
            out,
            if fields.wide & 1 != 0 {
                WIDE
            } else {
                narrow(fields.expanded)
            },
        );
        zip64_extra(fields, true, archive_end)
    } else {
        put32(out, narrow(fields.compressed));
        put32(out, narrow(fields.expanded));
        Vec::new()
    };
    put16(out, fields.name.len() as u16);
    put16(out, extra.len() as u16);
    out.extend_from_slice(&fields.name);
    out.extend_from_slice(&extra);
}

fn central_record(out: &mut Vec<u8>, fields: &Fields, archive_end: u64) {
    put32(out, CENTRAL);
    put16(out, 45);
    put16(out, if fields.wide != 0 { 45 } else { 20 });
    put16(out, fields.flags);
    put16(out, fields.method);
    put32(out, 0);
    put32(out, fields.crc);
    let field = |bit: u8, value: u64| {
        if fields.wide & bit != 0 {
            WIDE
        } else {
            narrow(value)
        }
    };
    put32(out, field(2, fields.compressed));
    put32(out, field(1, fields.expanded));
    let extra = if fields.wide != 0 {
        zip64_extra(fields, false, archive_end)
    } else {
        Vec::new()
    };
    put16(out, fields.name.len() as u16);
    put16(out, extra.len() as u16);
    put16(out, 0);
    put16(out, 0);
    put16(out, 0);
    put32(out, 0);
    put32(out, field(4, fields.offset));
    out.extend_from_slice(&fields.name);
    out.extend_from_slice(&extra);
}

/// Writes `members` with the framing defects in `plan`.
pub fn build(members: &[Member], plan: &Plan) -> Vec<u8> {
    build_with_directory(members, plan).0
}

/// The central directory as written, duplicate records and ZIP64 extra
/// fields included.
#[derive(Clone, Copy, Debug)]
pub struct Directory {
    /// Bytes the central records take.
    pub bytes: u64,
    /// Number of central records.
    pub records: usize,
}

/// Writes `members` with the framing defects in `plan`, returning the
/// archive and its central directory.
pub fn build_with_directory(members: &[Member], plan: &Plan) -> (Vec<u8>, Directory) {
    let estimate: u64 = members.iter().map(|m| m.payload.len() as u64 + 128).sum();
    let archive_end = estimate + 4096;
    let mut out = vec![0u8; usize::from(plan.tail.prefix)];
    let mut centrals: Vec<Fields> = Vec::new();
    let mut previous: Option<(u64, u64)> = None;
    let mut index = 0;
    while index < members.len() {
        let member = &members[index];
        let defects: Vec<Defect> = plan
            .defects
            .iter()
            .filter(|(at, _)| *at == index)
            .map(|(_, defect)| *defect)
            .collect();
        let real = Fields {
            name: member.name.clone(),
            flags: 0,
            method: member.method,
            crc: member.crc,
            compressed: member.payload.len() as u64,
            expanded: member.expanded,
            offset: out.len() as u64,
            wide: 0,
            wide_value: Wide::Exact,
        };
        let mut local = real.clone();
        let mut central = real.clone();
        let mut descriptor: Option<(i8, i8, bool, bool)> = None;
        let mut duplicate = None;
        let mut nest = false;
        for defect in &defects {
            match *defect {
                Defect::LocalName => {
                    local.name.push(b'x');
                },
                Defect::LocalSizes {
                    compressed,
                    expanded,
                } => {
                    local.compressed = shift(local.compressed, compressed.into());
                    local.expanded = shift(local.expanded, expanded.into());
                },
                Defect::CentralSizes {
                    compressed,
                    expanded,
                } => {
                    central.compressed = shift(central.compressed, compressed.into());
                    central.expanded = shift(central.expanded, expanded.into());
                },
                Defect::LocalMethod => local.method = if local.method == 0 { 8 } else { 0 },
                Defect::CentralMethod(method) => central.method = method,
                Defect::Checksum => {
                    local.crc ^= 1;
                    central.crc ^= 1;
                },
                Defect::Offset(delta) => {
                    central.offset = shift(central.offset, delta.into());
                },
                Defect::SharePrevious => {
                    if let Some((offset, _)) = previous {
                        central.offset = offset;
                    }
                },
                Defect::NestInPrevious => nest = previous.is_some(),
                Defect::Duplicate { second_copy } => duplicate = Some(second_copy),
                Defect::Descriptor {
                    compressed,
                    expanded,
                    wide,
                    signature,
                } => {
                    local.flags |= 8;
                    central.flags |= 8;
                    descriptor = Some((compressed, expanded, wide, signature));
                },
                Defect::Zip64 {
                    fields,
                    value,
                    local: in_local,
                } => {
                    central.wide = fields;
                    central.wide_value = value;
                    if in_local {
                        local.wide = fields & 3;
                        local.wide_value = value;
                    }
                },
            }
        }
        if nest {
            // Rewrite the previous member as a stored member whose payload
            // ends with a complete copy of this member.
            let (start, data) = previous.take().unwrap();
            let mut copy = Vec::new();
            let mut inner = local.clone();
            inner.offset = data;
            local_header(&mut copy, &inner, archive_end);
            copy.extend_from_slice(&member.payload);
            let last = centrals.last_mut().unwrap();
            let old = usize::try_from(data + last.compressed).unwrap();
            out.truncate(old.min(out.len()));
            let offset = out.len() as u64;
            out.extend_from_slice(&copy);
            // The previous member now covers its payload and the copy. Its
            // local header is updated so that only the nesting disagrees.
            last.compressed += copy.len() as u64;
            if last.method == 0 {
                last.expanded = last.compressed;
                last.crc = crc32(&out[usize::try_from(data).unwrap()..]);
            }
            let start = usize::try_from(start).unwrap();
            if last.wide == 0 && u32_at(&out, start + 18).is_some_and(|size| size != 0) {
                let (crc, compressed, expanded) =
                    (last.crc, narrow(last.compressed), narrow(last.expanded));
                out[start + 14..start + 18].copy_from_slice(&crc.to_le_bytes());
                out[start + 18..start + 22].copy_from_slice(&compressed.to_le_bytes());
                out[start + 22..start + 26].copy_from_slice(&expanded.to_le_bytes());
            }
            central.offset = offset;
            centrals.push(central);
            index += 1;
            continue;
        }
        if descriptor.is_some()
            && !defects
                .iter()
                .any(|d| matches!(d, Defect::LocalSizes { .. }))
        {
            local.crc = 0;
            local.compressed = 0;
            local.expanded = 0;
        }
        let start = out.len() as u64;
        local.offset = start;
        if !defects
            .iter()
            .any(|d| matches!(d, Defect::Offset(_) | Defect::SharePrevious))
        {
            central.offset = start;
        }
        local_header(&mut out, &local, archive_end);
        let data = out.len() as u64;
        out.extend_from_slice(&member.payload);
        if let Some((compressed, expanded, wide, signature)) = descriptor {
            if signature {
                put32(&mut out, DESCRIPTOR);
            }
            put32(&mut out, member.crc);
            let compressed = shift(member.payload.len() as u64, compressed.into());
            let expanded = shift(member.expanded, expanded.into());
            if wide {
                put64(&mut out, compressed);
                put64(&mut out, expanded);
            } else {
                put32(&mut out, narrow(compressed));
                put32(&mut out, narrow(expanded));
            }
        }
        previous = Some((start, data));
        centrals.push(central.clone());
        match duplicate {
            Some(true) => {
                let mut copy = real.clone();
                copy.offset = out.len() as u64;
                local_header(&mut out, &copy, archive_end);
                out.extend_from_slice(&member.payload);
                centrals.push(copy);
            },
            Some(false) => centrals.push(central),
            None => {},
        }
        index += 1;
    }
    let directory = out.len() as u64;
    for central in &centrals {
        central_record(&mut out, central, archive_end);
    }
    let size = out.len() as u64 - directory;
    let written = Directory {
        bytes: size,
        records: centrals.len(),
    };
    let count = shift(centrals.len() as u64, plan.tail.count_delta.into());
    let offset = shift(directory, plan.tail.offset_delta.into());
    let size = shift(size, plan.tail.size_delta.into());
    if plan.tail.zip64 {
        let record = out.len() as u64;
        put32(&mut out, END64);
        put64(&mut out, 44);
        put16(&mut out, 45);
        put16(&mut out, 45);
        put32(&mut out, 0);
        put32(&mut out, 0);
        put64(&mut out, count);
        put64(&mut out, count);
        put64(&mut out, size);
        put64(&mut out, offset);
        put32(&mut out, LOCATOR64);
        put32(&mut out, 0);
        put64(&mut out, record);
        put32(&mut out, 1);
    }
    put32(&mut out, END);
    put16(&mut out, 0);
    put16(&mut out, 0);
    let (count, size, offset) = if plan.tail.zip64 {
        (0xffff, WIDE, WIDE)
    } else {
        (
            u16::try_from(count).unwrap_or(0xffff),
            narrow(size),
            narrow(offset),
        )
    };
    put16(&mut out, count);
    put16(&mut out, count);
    put32(&mut out, size);
    put32(&mut out, offset);
    put16(&mut out, 0);
    out.extend(std::iter::repeat_n(0x50u8, usize::from(plan.tail.suffix)));
    (out, written)
}

/// Padding members that stay out of the document model.
pub fn padding(count: usize) -> Vec<Member> {
    (0..count)
        .map(|i| Member::stored(&format!("customXml/pad{i}.bin"), b""))
        .collect()
}

/// A deflated member of spaces with a high but bounded expansion ratio.
pub fn ratio_member(name: &str, expanded: usize) -> Member {
    Member::deflated(name, &vec![b' '; expanded])
}

/// The bytes of a small archive nested in a part, itself built with `plan`.
pub fn nested(plan: &Plan) -> Vec<u8> {
    let inner = [
        Member::stored("note.txt", b"Nested note"),
        Member::deflated("data.xml", b"<data>nested nested nested</data>"),
    ];
    build(&inner, plan)
}
