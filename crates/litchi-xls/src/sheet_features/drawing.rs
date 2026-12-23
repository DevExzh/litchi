//! The OfficeArt drawing of one worksheet (`OBJECTS`, `[MS-XLS]`
//! 2.1.7.20.6) and the workbook's drawing group (`MsoDrawingGroup`).
//!
//! A worksheet's drawing is one `OfficeArtDgContainer` whose bytes are the
//! concatenated payloads of its `MsoDrawing` records; the `Obj`, `TXO` and
//! `Continue` records (and an embedded chart substream) of each shape sit
//! between them. The model maps every top-level child of the patriarch group
//! to the BIFF records it owns, so a shape is added or removed as whole
//! records and every other byte stays.
//!
//! Editing requires the canonical layout Excel writes: the first
//! `MsoDrawing` holds the container headers, the patriarch and the start of
//! the first shape, and no other `MsoDrawing` crosses from one top-level
//! shape into the next. Other layouts are read but refused for edits.

use super::stream::{
    self, MSO_DRAWING, MSO_DRAWING_SELECTION, OBJ, Raw, Sheet, TXO, u16_at, u32_at,
};
use crate::{Error, Result};

const DG_CONTAINER: u16 = 0xf002;
const FDG: u16 = 0xf008;
const SPGR_CONTAINER: u16 = 0xf003;
const SP_CONTAINER: u16 = 0xf004;
const FSP: u16 = 0xf00a;
const FOPT: u16 = 0xf00b;
const TERTIARY_FOPT: u16 = 0xf122;
const CLIENT_ANCHOR: u16 = 0xf010;
const CLIENT_TEXTBOX: u16 = 0xf00d;
pub(super) const DGG_CONTAINER: u16 = 0xf000;
pub(super) const FDGG: u16 = 0xf006;
pub(super) const BSTORE_CONTAINER: u16 = 0xf001;
pub(super) const FBSE: u16 = 0xf007;

/// One OfficeArt record header inside a drawing stream.
#[derive(Debug, Clone, Copy)]
pub(super) struct Header {
    pub(super) version: u8,
    pub(super) instance: u16,
    pub(super) kind: u16,
    pub(super) length: usize,
}

pub(super) fn header(bytes: &[u8], at: usize) -> Result<Header> {
    if at + 8 > bytes.len() {
        return Err(Error::InvalidData(
            "an OfficeArt record header is truncated".into(),
        ));
    }
    let options = u16_at(bytes, at);
    Ok(Header {
        version: (options & 0x000f) as u8,
        instance: options >> 4,
        kind: u16_at(bytes, at + 2),
        length: u32_at(bytes, at + 4) as usize,
    })
}

/// One OfficeArt property of an `OfficeArtFOPT`.
#[derive(Debug, Clone)]
pub(super) struct Property {
    pub(super) id: u16,
    pub(super) value: u32,
    pub(super) complex: Option<Vec<u8>>,
}

fn properties(bytes: &[u8], at: usize, header: Header) -> Vec<Property> {
    // Office producers can exclude the six-byte array header from a complex
    // property's length. Keep the shared OfficeArt decoder's exact extent.
    if let Ok((record, _)) = litchi_odraw::Record::parse(bytes, at, Default::default())
        && let Ok(props) = litchi_odraw::prop::Props::parse(&record, Default::default())
    {
        use litchi_odraw::prop::Value;
        return props
            .iter()
            .map(|p| Property {
                id: p.raw_id(),
                value: p.raw_value().cast_unsigned(),
                complex: match p.value() {
                    Value::Complex(bytes) => Some(bytes.to_vec()),
                    Value::Array(array) => Some(array.raw_data().to_vec()),
                    Value::Simple(_) => None,
                },
            })
            .collect();
    }
    let count = usize::from(header.instance);
    let body = at + 8;
    let end = (body + header.length).min(bytes.len());
    let mut out = Vec::with_capacity(count);
    let mut complex_at = body + count * 6;
    for index in 0..count {
        let field = body + index * 6;
        if field + 6 > end {
            break;
        }
        let opid = u16_at(bytes, field);
        let value = u32_at(bytes, field + 2);
        let complex = if opid & 0x8000 != 0 {
            let len = value as usize;
            let data = bytes.get(complex_at..complex_at + len).map(<[u8]>::to_vec);
            complex_at += len;
            data
        } else {
            None
        };
        out.push(Property {
            id: opid & 0x3fff,
            value,
            complex,
        });
    }
    out
}

fn utf16(bytes: &[u8]) -> String {
    let units: Vec<u16> = bytes
        .chunks_exact(2)
        .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
        .take_while(|unit| *unit != 0)
        .collect();
    String::from_utf16_lossy(&units)
}

/// One top-level shape of a worksheet drawing and the records it owns.
#[derive(Debug, Clone)]
pub(super) struct Object {
    /// The shape's byte range in the drawing stream.
    pub(super) span: (usize, usize),
    /// Record indices `[first, end)` the shape owns exclusively.
    pub(super) records: (usize, usize),
    /// Whether the shape starts in the header `MsoDrawing`.
    pub(super) shares_header: bool,
    /// A group shape (`OfficeArtSpgrContainer`).
    pub(super) group: bool,
    pub(super) shape_id: u32,
    pub(super) shape_type: u16,
    pub(super) flags: u32,
    pub(super) props: Vec<Property>,
    /// The `OfficeArtClientAnchorSheet` payload.
    pub(super) anchor: Option<[u8; 18]>,
    /// Drawing-stream offset of the anchor payload.
    pub(super) anchor_at: Option<usize>,
    /// Drawing-stream offset of the `OfficeArtFSP` payload.
    pub(super) fsp_at: Option<usize>,
    /// `ftCmo.ot` and `ftCmo.id` of the shape's `Obj`.
    pub(super) obj: Option<(u16, u16)>,
    /// The text of the shape's `TXO`.
    pub(super) text: Option<String>,
    /// The embedded OLE object the shape's `Obj` names.
    pub(super) ole: Option<OleLink>,
}

/// The embedded OLE object of a picture `Obj` (`ot` 8): the class its
/// `FtPictFmla` names and the `MBD` storage that holds it ([MS-XLS]
/// 2.4.181 Obj, 2.5.150 FtPictFmla, 2.5.187 ObjFmla, 2.5.202
/// PictFmlaEmbedInfo).
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct OleLink {
    /// `PictFmlaEmbedInfo.strClass`, the object's ProgID; empty when the
    /// formula names none.
    pub(super) class: String,
    /// `lPosInCtlStm`: the storage is `MBD` and these eight hex digits.
    pub(super) storage: u32,
    /// The `Obj` record's index in the worksheet substream.
    pub(super) record: usize,
}

impl OleLink {
    /// The storage name.
    pub(super) fn storage_name(&self) -> String {
        format!("MBD{:08X}", self.storage)
    }

    /// Whether the object is a MathType or Equation Editor equation.
    pub(super) fn is_equation(&self) -> bool {
        self.class
            .get(..9)
            .is_some_and(|prefix| prefix.eq_ignore_ascii_case("Equation."))
    }
}

/// The embedded object an `Obj` payload names: an `ot` 8 object whose
/// `FtPioGrbit` marks neither a link, a control nor a control-stream
/// object, with an `FtPictFmla` holding a `PtgTbl` formula.
pub(super) fn ole_link(payload: &[u8], record: usize) -> Option<OleLink> {
    if u16_at(payload, 0) != 0x0015 || u16_at(payload, 4) != 8 {
        return None;
    }
    let mut at = 0;
    let mut flags = None;
    while at + 4 <= payload.len() {
        let kind = u16_at(payload, at);
        let length = usize::from(u16_at(payload, at + 2));
        let body = at + 4;
        match kind {
            0x0000 => return None,
            0x0008 => flags = Some(u16_at(payload, body)),
            0x0009 => {
                // fDde, fCtl and fPrstm objects do not own an MBD storage.
                if flags? & 0x0032 != 0 {
                    return None;
                }
                let formula_length = usize::from(u16_at(payload, body));
                let formula = payload.get(body + 2..body + 2 + formula_length)?;
                let storage = u32::from_le_bytes(
                    payload
                        .get(body + 2 + formula_length..body + 6 + formula_length)?
                        .try_into()
                        .ok()?,
                );
                let cce = usize::from(u16_at(formula, 0) & 0x7fff);
                if cce != 5 || formula.get(6) != Some(&0x02) {
                    return None;
                }
                let class = match formula.get(6 + cce..) {
                    Some([0x03, count, 0, high, rest @ ..]) => {
                        let count = usize::from(*count);
                        if high & 1 == 1 {
                            let units: Vec<u16> = rest
                                .get(..count * 2)?
                                .chunks_exact(2)
                                .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                                .collect();
                            String::from_utf16_lossy(&units)
                        } else {
                            rest.get(..count)?
                                .iter()
                                .map(|byte| char::from(*byte))
                                .collect()
                        }
                    },
                    _ => String::new(),
                };
                return Some(OleLink {
                    class,
                    storage,
                    record,
                });
            },
            _ => {},
        }
        at = body + length;
    }
    None
}

impl Object {
    pub(super) fn prop(&self, id: u16) -> Option<&Property> {
        self.props.iter().find(|prop| prop.id == id)
    }

    pub(super) fn complex_text(&self, id: u16) -> Option<String> {
        self.prop(id)
            .and_then(|prop| prop.complex.as_deref())
            .map(utf16)
            .filter(|text| !text.is_empty())
    }
}

/// A worksheet's drawing.
#[derive(Debug, Clone)]
pub(super) struct Block {
    /// Record indices `[first, end)` of the `OBJECTS` block.
    pub(super) first: usize,
    pub(super) end: usize,
    /// The concatenated `MsoDrawing` payloads.
    pub(super) ds: Vec<u8>,
    /// The drawing (`FDG` instance), its shape count and last shape id.
    pub(super) drawing_id: u16,
    pub(super) csp: u32,
    pub(super) spid_cur: u32,
    /// The drawing-stream offset of the patriarch group's header.
    pub(super) spgr_start: usize,
    /// The drawing-stream offset of the `OfficeArtFDG`.
    pub(super) fdg: Option<usize>,
    pub(super) objects: Vec<Object>,
    /// Whether the block has the layout edits require.
    pub(super) canonical: bool,
    /// The index of the record after the last object's records (before a
    /// trailing `MsoDrawingSelection` or solver container).
    pub(super) append_at: usize,
}

fn is_block_record(kind: u16) -> bool {
    matches!(
        kind,
        MSO_DRAWING | OBJ | TXO | stream::CONTINUE | stream::BOF | MSO_DRAWING_SELECTION
    ) || kind == 0x00e9 // ImData
}

/// Decode the text of a `TXO` record and its `Continue` records.
pub(super) fn txo_text(stream_bytes: &[u8], records: &[Raw], at: usize) -> Option<String> {
    let txo = records.get(at)?.payload(stream_bytes);
    let count = usize::from(u16_at(txo, 10));
    if count == 0 {
        return Some(String::new());
    }
    let mut text = String::new();
    let mut units = 0;
    let mut index = at + 1;
    while units < count {
        let record = records.get(index)?;
        if record.kind != stream::CONTINUE {
            return None;
        }
        let payload = record.payload(stream_bytes);
        let (&high, chars) = payload.split_first()?;
        if high & 1 == 1 {
            let mut decoded = Vec::new();
            for pair in chars.chunks_exact(2) {
                if units == count {
                    break;
                }
                decoded.push(u16::from_le_bytes([pair[0], pair[1]]));
                units += 1;
            }
            text.push_str(&String::from_utf16_lossy(&decoded));
        } else {
            for byte in chars {
                if units == count {
                    break;
                }
                text.push(char::from(*byte));
                units += 1;
            }
        }
        index += 1;
    }
    Some(text)
}

impl Block {
    /// The drawing of `sheet`, when it has one.
    pub(super) fn parse(stream_bytes: &[u8], sheet: &Sheet) -> Result<Option<Self>> {
        Self::parse_layout(stream_bytes, sheet, false)
    }

    // Picture properties are rewritten over the reassembled drawing stream.
    pub(super) fn parse_layout(
        stream_bytes: &[u8],
        sheet: &Sheet,
        recut: bool,
    ) -> Result<Option<Self>> {
        let Some(first) = sheet
            .tail()
            .find(|(_, record)| record.kind == MSO_DRAWING)
            .map(|(index, _)| index)
        else {
            return Ok(None);
        };
        let mut end = first;
        while end < sheet.records.len() && is_block_record(sheet.records[end].kind) {
            end += 1;
        }
        // Drawing stream and record positions within it.
        let mut ds = Vec::new();
        let mut continued = false;
        let mut in_drawing = false;
        let mut positions = Vec::with_capacity(end - first);
        for index in first..end {
            let record = sheet.records[index];
            positions.push(ds.len());
            in_drawing =
                record.kind == MSO_DRAWING || (in_drawing && record.kind == stream::CONTINUE);
            if in_drawing {
                continued |= record.kind == stream::CONTINUE;
                ds.extend_from_slice(record.payload(stream_bytes));
            }
        }
        let dg = header(&ds, 0)?;
        if dg.kind != DG_CONTAINER {
            return Err(Error::InvalidData(
                "a worksheet drawing does not start with OfficeArtDgContainer".into(),
            ));
        }
        let dg_end = 8 + dg.length;
        let mut at = 8;
        let mut drawing_id = 0;
        let mut csp = 0;
        let mut spid_cur = 0;
        let mut spgr: Option<(usize, usize)> = None;
        let mut fdg = None;
        while at + 8 <= dg_end.min(ds.len()) {
            let child = header(&ds, at)?;
            match child.kind {
                FDG => {
                    fdg = Some(at);
                    drawing_id = child.instance;
                    csp = u32_at(&ds, at + 8);
                    spid_cur = u32_at(&ds, at + 12);
                },
                SPGR_CONTAINER if spgr.is_none() => spgr = Some((at, at + 8 + child.length)),
                _ => {},
            }
            at += 8 + child.length;
        }
        let (spgr_start, spgr_end) = spgr.ok_or_else(|| {
            Error::InvalidData("a worksheet drawing has no patriarch group".into())
        })?;
        // The patriarch shape, then the top-level children.
        let patriarch = header(&ds, spgr_start + 8)?;
        let children_start = spgr_start + 16 + patriarch.length;
        let mut spans = Vec::new();
        let mut at = children_start;
        // A child that ends past its group is read, but the drawing is not
        // rewritten: its lengths cannot be adjusted.
        let mut overrun = false;
        while at + 8 <= spgr_end.min(ds.len()) {
            let child = header(&ds, at)?;
            let child_end = at + 8 + child.length;
            overrun |= child_end > spgr_end;
            spans.push((at, child_end, child.kind == SPGR_CONTAINER));
            at = child_end;
        }
        let owner_of = |offset: usize, inclusive_end: bool| {
            let index = spans.partition_point(|(_, end, _)| {
                if inclusive_end {
                    *end < offset
                } else {
                    *end <= offset
                }
            });
            spans
                .get(index)
                .filter(|(start, _, _)| {
                    if inclusive_end {
                        offset > *start
                    } else {
                        offset >= *start
                    }
                })
                .map(|_| index)
        };
        let mut canonical =
            spgr_end == dg_end && dg_end == ds.len() && !overrun && (recut || !continued);
        let mut owned: Vec<Vec<usize>> = vec![Vec::new(); spans.len()];
        let mut shares_header = vec![false; spans.len()];
        for (offset, index) in (first..end).enumerate() {
            let record = sheet.records[index];
            let position = positions[offset];
            if record.kind == MSO_DRAWING {
                let start = position;
                let stop = positions.get(offset + 1).copied().unwrap_or(ds.len());
                if start == 0 {
                    // The header record: it must reach into the first shape
                    // without crossing it.
                    match spans.first() {
                        Some((first_start, first_end, _))
                            if stop > *first_start && stop <= *first_end =>
                        {
                            shares_header[0] = true;
                        },
                        // A header record that ends before the first shape.
                        Some((first_start, _, _)) if stop <= *first_start => {},
                        Some(_) => canonical = false,
                        None => {},
                    }
                    continue;
                }
                match owner_of(start, false) {
                    Some(owner) if stop <= spans[owner].1 => owned[owner].push(index),
                    _ => canonical = false,
                }
            } else if record.kind == MSO_DRAWING_SELECTION {
                // Belongs to the block, not to a shape.
            } else {
                match owner_of(position, true) {
                    Some(owner) => owned[owner].push(index),
                    None => canonical = false,
                }
            }
        }
        let mut objects = Vec::with_capacity(spans.len());
        let mut append_at = first + 1;
        for (position, (start, stop, group)) in spans.iter().copied().enumerate() {
            let records = &owned[position];
            let (record_first, record_end) = match (records.first(), records.last()) {
                (Some(first_index), Some(last_index)) => (*first_index, *last_index + 1),
                _ => {
                    let at = if shares_header[position] {
                        first + 1
                    } else {
                        first
                    };
                    (at, at)
                },
            };
            if record_end - record_first != records.len()
                || (!shares_header[position] && records.is_empty())
            {
                canonical = false;
            }
            append_at = append_at.max(record_end);
            let mut object = Object {
                span: (start, stop),
                records: (record_first, record_end),
                shares_header: shares_header[position],
                group,
                shape_id: 0,
                shape_type: 0,
                flags: 0,
                props: Vec::new(),
                anchor: None,
                anchor_at: None,
                fsp_at: None,
                obj: None,
                text: None,
                ole: None,
            };
            // The shape's atoms (a group's own shape is its first child).
            let mut at = start + 8;
            if group {
                if let Ok(first_child) = header(&ds, at) {
                    if first_child.kind == SP_CONTAINER {
                        at += 8;
                    }
                }
            }
            let shape_end = if group {
                header(&ds, start + 8).map_or(stop, |child| start + 16 + child.length)
            } else {
                stop
            };
            while at + 8 <= shape_end.min(ds.len()) {
                let atom = header(&ds, at)?;
                match atom.kind {
                    FSP => {
                        object.shape_type = atom.instance;
                        object.shape_id = u32_at(&ds, at + 8);
                        object.flags = u32_at(&ds, at + 12);
                        object.fsp_at = Some(at + 8);
                    },
                    FOPT | TERTIARY_FOPT => {
                        object.props.extend(properties(&ds, at, atom));
                    },
                    CLIENT_ANCHOR if atom.length >= 18 => {
                        if let Some(bytes) = ds.get(at + 8..at + 26) {
                            let mut anchor = [0; 18];
                            anchor.copy_from_slice(bytes);
                            object.anchor = Some(anchor);
                            object.anchor_at = Some(at + 8);
                        }
                    },
                    _ => {},
                }
                at += 8 + atom.length;
            }
            for &index in records {
                let record = sheet.records[index];
                if record.kind == OBJ && object.obj.is_none() {
                    let payload = record.payload(stream_bytes);
                    if u16_at(payload, 0) == 0x0015 {
                        object.obj = Some((u16_at(payload, 4), u16_at(payload, 6)));
                        object.ole = ole_link(payload, index);
                    }
                } else if record.kind == TXO && object.text.is_none() {
                    object.text = txo_text(stream_bytes, &sheet.records, index);
                }
            }
            objects.push(object);
        }
        if objects.is_empty() {
            append_at = first + 1;
        }
        // A trailing MsoDrawingSelection stays last.
        if sheet.records[append_at..end]
            .iter()
            .any(|record| record.kind != MSO_DRAWING_SELECTION)
        {
            canonical = false;
        }
        let _ = CLIENT_TEXTBOX;
        Ok(Some(Self {
            first,
            end,
            ds,
            drawing_id,
            csp,
            spid_cur,
            spgr_start,
            fdg,
            objects,
            canonical,
            append_at,
        }))
    }

    /// The sole ClientAnchor of an object, verified against both the
    /// OfficeArt shape and its BIFF Obj. Reject duplicate atoms even if the
    /// tolerant read projection was able to display one of them.
    pub(super) fn anchor_offset(
        &self,
        object_id: u16,
        picture_shape: Option<u32>,
    ) -> Option<usize> {
        if object_id == 0 {
            return None;
        }
        let mut matches = self
            .objects
            .iter()
            .filter(|o| o.obj.is_some_and(|(_, id)| id == object_id));
        let object = matches.next()?;
        if matches.next().is_some()
            || object.shape_id == 0
            || object.group
            || object.ole.is_some()
            || self
                .objects
                .iter()
                .filter(|o| o.shape_id == object.shape_id)
                .count()
                != 1
        {
            return None;
        }
        // OLE controls can carry picture previews. OfficeArtFSP can
        // indicate an OLE shape even when the object has no OleLink.
        if let Some(shape_id) = picture_shape {
            if !self.canonical
                || object.shape_id != shape_id
                || object.obj != Some((8, object_id))
                || object.shape_type != 75
                || object.flags & 0x10 != 0
                || object.prop(0x0104).is_none()
            {
                return None;
            }
        } else if object.obj != Some((5, object_id)) {
            return None;
        }
        // Group Shape Boolean Properties ([MS-ODRAW] 2.3.4.44). A script
        // anchor is imported independently of the picture positioning flags.
        const NON_DISPLAY: u32 = 0x0100 | 0x0080 | 0x0002; // fReallyHidden, fScriptAnchor, fHidden
        if object
            .props
            .iter()
            .any(|p| p.id == 0x03bf && p.value & (p.value >> 16) & NON_DISPLAY != 0)
        {
            return None;
        }
        let mut at = object.span.0 + 8;
        let mut shape = None;
        let mut anchor = None;
        while at < object.span.1 {
            let atom = header(&self.ds, at).ok()?;
            at += 8;
            match atom.kind {
                FSP if shape.is_none() && atom.length == 8 => shape = Some(at),
                CLIENT_ANCHOR
                    if anchor.is_none()
                        && atom.length == 18
                        && atom.version == 0
                        && atom.instance == 0 =>
                {
                    anchor = Some(at)
                },
                FSP | CLIENT_ANCHOR => return None,
                _ => {},
            }
            at = at.checked_add(atom.length)?;
        }
        if at != object.span.1
            || shape.is_none()
            || shape != object.fsp_at
            || anchor != object.anchor_at
        {
            return None;
        }
        let bytes = object.anchor.as_ref()?;
        crate::AnchorBehavior::from_wire_flags(u16_at(bytes, 0)).ok()?;
        super::read::sheet_anchor(bytes)?;
        anchor
    }

    /// Locate the unique simple property in the main FOPT. A second
    /// occurrence in a secondary or tertiary table is ambiguous.
    pub(super) fn property_offset(&self, object_id: u16, opid: u16) -> Option<usize> {
        let mut objects = self
            .objects
            .iter()
            .filter(|o| o.obj.is_some_and(|(_, id)| id == object_id));
        let object = objects.next()?;
        if objects.next().is_some() || object.group || !self.canonical {
            return None;
        }
        let mut offset = None;
        let mut at = object.span.0 + 8;
        while at < object.span.1 {
            let atom = header(&self.ds, at).ok()?;
            let end = (at + 8).checked_add(atom.length)?;
            if end > object.span.1 || end > self.ds.len() {
                return None;
            }
            if matches!(atom.kind, FOPT | 0xf121 | TERTIARY_FOPT) {
                if usize::from(atom.instance) * 6 > atom.length {
                    return None;
                }
                for index in 0..usize::from(atom.instance) {
                    let field = at + 8 + index * 6;
                    let id = u16_at(&self.ds, field);
                    if id & 0x3fff == opid & 0x3fff {
                        if offset.is_some() || atom.kind != FOPT || id != opid {
                            return None;
                        }
                        offset = Some(field + 2);
                    }
                }
            }
            at = end;
        }
        offset
    }

    /// The drawing-stream offset of the patriarch group's header.
    pub(super) const fn children_start_of_spgr(&self) -> usize {
        self.spgr_start
    }

    /// The drawing-stream offset of the `OfficeArtFDG`.
    pub(super) const fn fdg_at(&self) -> Option<usize> {
        self.fdg
    }

    /// Every `Obj` id the drawing uses.
    pub(super) fn object_ids(&self) -> impl Iterator<Item = u16> + '_ {
        self.objects
            .iter()
            .filter_map(|object| object.obj.map(|(_, id)| id))
    }

    /// The largest shape id the drawing uses.
    pub(super) fn max_shape_id(&self) -> u32 {
        let mut max = self.spid_cur;
        let mut at = 0;
        // Walk every FSP in the stream (nested group children included).
        while at + 8 <= self.ds.len() {
            let Ok(record) = header(&self.ds, at) else {
                break;
            };
            if record.kind == FSP {
                max = max.max(u32_at(&self.ds, at + 8));
            }
            if record.version == 0xf {
                at += 8;
            } else {
                at += 8 + record.length;
            }
        }
        max
    }
}

/// The workbook's drawing group: its concatenated payload and the records
/// that hold it.
#[derive(Debug, Clone)]
pub(super) struct Group {
    /// Globals record indices `[first, end)`.
    pub(super) first: usize,
    pub(super) end: usize,
    /// The record type continuation records use (`Continue` or another
    /// `MsoDrawingGroup`).
    pub(super) continuation: u16,
    pub(super) bytes: Vec<u8>,
}

/// One drawing cluster (`OfficeArtIDCL`).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct Cluster {
    pub(super) drawing: u32,
    pub(super) used: u32,
}

/// The `OfficeArtFDGG` of a drawing group.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Fdgg {
    /// Drawing-group offset of the `OfficeArtFDGGBlock` header.
    pub(super) at: usize,
    pub(super) spid_max: u32,
    pub(super) shapes_saved: u32,
    pub(super) drawings_saved: u32,
    pub(super) clusters: Vec<Cluster>,
}

/// One `OfficeArtFBSE` of the blip store.
#[derive(Debug, Clone)]
pub(super) struct Bse {
    /// Drawing-group offset of its header.
    pub(super) at: usize,
    pub(super) length: usize,
    pub(super) win: u8,
    pub(super) uid: [u8; 16],
    pub(super) size: u32,
    /// Whether the entry is an `OfficeArtFBSE` of at least its 36 fixed
    /// bytes, so its `cRef` can be read and written.
    pub(super) fbse: bool,
}

impl Group {
    pub(super) fn parse(stream_bytes: &[u8], globals: &stream::Globals) -> Result<Option<Self>> {
        let Some(first) = globals.first(stream::MSO_DRAWING_GROUP) else {
            return Ok(None);
        };
        let mut bytes = globals.records[first].payload(stream_bytes).to_vec();
        let mut end = first + 1;
        let mut continuation = stream::CONTINUE;
        while let Some(record) = globals.records.get(end) {
            if record.kind != stream::CONTINUE && record.kind != stream::MSO_DRAWING_GROUP {
                break;
            }
            continuation = record.kind;
            bytes.extend_from_slice(record.payload(stream_bytes));
            end += 1;
        }
        Ok(Some(Self {
            first,
            end,
            continuation,
            bytes,
        }))
    }

    pub(super) fn fdgg(&self) -> Result<Fdgg> {
        let container = header(&self.bytes, 0)?;
        if container.kind != DGG_CONTAINER {
            return Err(Error::InvalidData(
                "MsoDrawingGroup does not start with OfficeArtDggContainer".into(),
            ));
        }
        let block = header(&self.bytes, 8)?;
        if block.kind != FDGG || block.length < 16 {
            return Err(Error::InvalidData(
                "OfficeArtDggContainer does not start with OfficeArtFDGGBlock".into(),
            ));
        }
        if block.length > self.bytes.len() - 16 {
            return Err(Error::InvalidData(
                "OfficeArtFDGGBlock is longer than the drawing group".into(),
            ));
        }
        let body = 16;
        let cidcl = u32_at(&self.bytes, body + 4) as usize;
        let count = cidcl.saturating_sub(1);
        if 16 + count * 8 != block.length {
            return Err(Error::InvalidData(
                "OfficeArtFDGGBlock cluster count disagrees with its length".into(),
            ));
        }
        let clusters = (0..count)
            .map(|index| Cluster {
                drawing: u32_at(&self.bytes, body + 16 + index * 8),
                used: u32_at(&self.bytes, body + 20 + index * 8),
            })
            .collect();
        Ok(Fdgg {
            at: 8,
            spid_max: u32_at(&self.bytes, body),
            shapes_saved: u32_at(&self.bytes, body + 8),
            drawings_saved: u32_at(&self.bytes, body + 12),
            clusters,
        })
    }

    /// The blip store's offset and entries, when the group has one.
    pub(super) fn store(&self) -> Result<Option<(usize, Vec<Bse>)>> {
        let container = header(&self.bytes, 0)?;
        let end = (8 + container.length).min(self.bytes.len());
        let mut at = 8;
        while at + 8 <= end {
            let child = header(&self.bytes, at)?;
            if child.kind == BSTORE_CONTAINER {
                let mut entries = Vec::new();
                let mut entry_at = at + 8;
                let store_end = (at + 8 + child.length).min(end);
                while entry_at + 8 <= store_end {
                    let entry = header(&self.bytes, entry_at)?;
                    let body = entry_at + 8;
                    let fbse = (entry.kind == FBSE && entry.length >= 36)
                        .then(|| self.bytes.get(body..body + 24))
                        .flatten();
                    if let Some(fbse) = fbse {
                        let mut uid = [0; 16];
                        uid.copy_from_slice(&fbse[2..18]);
                        entries.push(Bse {
                            at: entry_at,
                            length: entry.length,
                            win: fbse[0],
                            uid,
                            size: u32_at(fbse, 20),
                            fbse: true,
                        });
                    } else {
                        // A blip outside an FBSE: keep it, but count it.
                        entries.push(Bse {
                            at: entry_at,
                            length: entry.length,
                            win: 0,
                            uid: [0; 16],
                            size: 0,
                            fbse: false,
                        });
                    }
                    entry_at += 8 + entry.length;
                }
                return Ok(Some((at, entries)));
            }
            at += 8 + child.length;
        }
        Ok(None)
    }

    /// Check the structure the edits rewrite in place: the
    /// `OfficeArtDggContainer` lies within the group, it starts with an
    /// `OfficeArtFDGGBlock` whose cluster table matches its length, every
    /// record directly inside it lies within it, and the blip store's
    /// records exactly fill the store. The edits splice records at these
    /// offsets and adjust these lengths, so a length that points outside its
    /// parent is refused rather than followed.
    pub(super) fn check(&self) -> Result<()> {
        let malformed = |reason: &str| {
            Error::InvalidData(format!("the drawing group cannot be edited: {reason}"))
        };
        let container = header(&self.bytes, 0)?;
        let end = 8usize
            .checked_add(container.length)
            .filter(|end| *end <= self.bytes.len())
            .ok_or_else(|| malformed("its container is longer than the group"))?;
        self.fdgg()?;
        let mut at = 8;
        while at + 8 <= end {
            let child = header(&self.bytes, at)?;
            let child_end = (at + 8)
                .checked_add(child.length)
                .filter(|child_end| *child_end <= end)
                .ok_or_else(|| malformed("a record is longer than its container"))?;
            if child.kind == BSTORE_CONTAINER {
                let mut entry_at = at + 8;
                while entry_at < child_end {
                    if child_end - entry_at < 8 {
                        return Err(malformed("a blip store record header is cut off"));
                    }
                    let entry = header(&self.bytes, entry_at)?;
                    entry_at = (entry_at + 8)
                        .checked_add(entry.length)
                        .filter(|entry_end| *entry_end <= child_end)
                        .ok_or_else(|| malformed("a blip store record is longer than the store"))?;
                }
            }
            at = child_end;
        }
        Ok(())
    }

    /// The group's records, split as the source split them.
    pub(super) fn encode(&self) -> Result<Vec<u8>> {
        let mut out = Vec::with_capacity(self.bytes.len() + 16);
        let mut chunks = self.bytes.chunks(8_224);
        out.extend(stream::record(
            stream::MSO_DRAWING_GROUP,
            chunks.next().unwrap_or(&[]),
        )?);
        for chunk in chunks {
            out.extend(stream::record(self.continuation, chunk)?);
        }
        Ok(out)
    }
}

/// The MIME type of an `OfficeArtFBSE` blip type.
pub(super) const fn content_type(win: u8) -> &'static str {
    match win {
        2 => "image/x-emf",
        3 => "image/x-wmf",
        4 => "image/x-pict",
        5 | 0x12 => "image/jpeg",
        6 => "image/png",
        7 => "image/bmp",
        0x11 => "image/tiff",
        _ => "application/octet-stream",
    }
}

#[cfg(test)]
mod anchor_tests {
    use super::*;

    fn block(bytes: &[u8], sheet: usize) -> Block {
        let package = crate::Package::from_bytes(bytes).unwrap();
        let stream = package.workbook_stream().unwrap();
        let start = stream::Globals::parse(&stream)
            .unwrap()
            .worksheet(sheet)
            .unwrap();
        let sheet = Sheet::parse(&stream, start).unwrap();
        Block::parse(&stream, &sheet).unwrap().unwrap()
    }

    #[test]
    fn rejects_script_anchors_ole_previews_and_duplicate_shape_ids() {
        let mut block = block(
            include_bytes!("../../../../test-data/ole/xls/SimpleWithImages.xls"),
            0,
        );
        let (kind, id) = block.objects[0].obj.unwrap();
        let shape = block.objects[0].shape_id;
        assert_eq!(kind, 8);
        assert!(block.anchor_offset(id, Some(shape)).is_some());
        block.objects[0].props.push(Property {
            id: 0x03bf,
            value: 0x0080_0080,
            complex: None,
        });
        assert!(block.anchor_offset(id, Some(shape)).is_none());
        block.objects[0].props.pop();
        block.objects[0].flags |= 0x10;
        assert!(block.anchor_offset(id, Some(shape)).is_none());
        block.objects[0].flags &= !0x10;
        block.objects[1].shape_id = shape;
        assert!(block.anchor_offset(id, Some(shape)).is_none());
    }

    #[test]
    fn zero_height_charts_are_not_visible_hosts() {
        let mut block = block(
            include_bytes!("../../../../test-data/poi/test-data/spreadsheet/external_name.xls"),
            1,
        );
        let (kind, id) = block.objects[0].obj.unwrap();
        assert_eq!(kind, 5);
        assert!(block.anchor_offset(id, None).is_some());
        let anchor = block.objects[0].anchor.as_mut().unwrap();
        anchor.copy_within(6..10, 14);
        assert!(block.anchor_offset(id, None).is_none());
    }
}
