//! Bounded chart collection for workbook dumps.
use std::borrow::Cow;

use litchi_drawingml::chart::chartex;
use litchi_opc::{OpcPackage, PackURI, Relationships, SourceBackedPackage};
use quick_xml::events::Event;

use super::anchor::Anchor;
use super::frames;
use crate::{Result, objects};

/// Total chart and frame bytes available to one workbook dump.
pub const MAX_MARKUP: usize = 4 * 1024 * 1024;
const FRAME: usize = 4 * 1024;

/// A chart's position, name, placement and markup.
pub type Visitor<'a> = dyn FnMut(usize, String, Anchor, &[u8]) + 'a;

/// The package that owns the worksheet drawing.
#[derive(Clone, Copy)]
pub enum Package<'a> {
    /// An editable workbook.
    Eager(&'a OpcPackage),
    /// A workbook backed by a ZIP source.
    Source(&'a SourceBackedPackage),
}

struct Payload<'a> {
    bytes: Cow<'a, [u8]>,
    rels: &'a Relationships,
    content_type: &'a str,
}

// Charge even failed reads and charts that ultimately cannot be replayed.
fn charge(remaining: &mut usize, bytes: usize) -> bool {
    let fits = bytes <= *remaining;
    *remaining = remaining.saturating_sub(bytes);
    fits
}

impl<'a> Package<'a> {
    fn read(self, uri: &PackURI, remaining: &mut usize) -> Result<Option<Payload<'a>>> {
        Ok(Some(match self {
            Self::Eager(package) => {
                let part = package.get_part(uri)?;
                if !charge(remaining, part.blob().len()) {
                    return Ok(None);
                }
                Payload {
                    bytes: Cow::Borrowed(part.blob()),
                    rels: part.rels(),
                    content_type: part.content_type(),
                }
            },
            Self::Source(package) => {
                let part = package.part(uri)?;
                let size =
                    usize::try_from(part.declared_uncompressed_size()?).unwrap_or(usize::MAX);
                if !charge(remaining, size) {
                    return Ok(None);
                }
                // A fixed-size sink also bounds an incorrect ZIP length.
                let mut bytes = vec![0; size];
                if part.stream_to(&mut bytes.as_mut_slice())? != size as u64 {
                    return Ok(None);
                }
                Payload {
                    bytes: Cow::Owned(bytes),
                    rels: part.rels(),
                    content_type: part.content_type(),
                }
            },
        }))
    }

    /// Visit charts in drawing order. Returns the total frame count,
    /// including unavailable parts and charts outside the workbook budget.
    ///
    /// # Errors
    /// Returns an error if the drawing cannot be read.
    pub fn visit(
        self,
        sheet: &Relationships,
        extended_only: bool,
        spent: &mut usize,
        visit: &mut Visitor<'_>,
    ) -> Result<usize> {
        self.visit_selected(sheet, extended_only, spent, None, visit)
    }

    /// Track classic charts separately so they can yield space to extended
    /// charts on later sheets if their combined cost exceeds [`MAX_MARKUP`].
    ///
    /// # Errors
    /// Returns an error if the drawing cannot be read.
    pub fn visit_layouts(
        self,
        sheet: &Relationships,
        spent: &mut usize,
        ordinary: &mut usize,
        visit: &mut Visitor<'_>,
    ) -> Result<usize> {
        self.visit_selected(sheet, true, spent, Some(ordinary), visit)
    }

    fn visit_selected(
        self,
        sheet: &Relationships,
        extended_only: bool,
        spent: &mut usize,
        ordinary: Option<&mut usize>,
        visit: &mut Visitor<'_>,
    ) -> Result<usize> {
        let Some(uri) = objects::drawing_of(sheet)? else {
            return Ok(0);
        };
        let limits = objects::Limits::from_source_limits(match self {
            Self::Eager(p) => p.read_limits(),
            Self::Source(p) => p.read_limits(),
        });
        let mut max = limits.max_drawing_bytes;
        let Some(drawing) = self.read(&uri, &mut max)? else {
            return Err(crate::Error::Invalid(
                "worksheet drawing exceeds the byte limit".into(),
            ));
        };
        let frames = frames::inventory(&drawing.bytes)?.frames;
        // Replaying a shared relationship expands its part once per frame.
        // Check that cost as a group before inflating even the first copy.
        let mut uses = std::collections::HashMap::new();
        for frame in &frames {
            *uses
                .entry(frame.relationship_id.as_str())
                .or_insert(0_usize) += 1;
        }
        let mut primary = MAX_MARKUP.saturating_sub(*spent);
        let mut classic = ordinary
            .as_deref()
            .map_or(0, |n| primary.saturating_sub(*n));
        let initial = classic;
        for (i, frame) in frames.iter().enumerate() {
            if primary == 0 && classic == 0 {
                break;
            }
            let Some(link) = drawing.rels.get(&frame.relationship_id) else {
                continue;
            };
            if link.is_external() || !frames::is_chart_relationship(link.reltype()) {
                continue;
            }
            let extended = link.reltype() == chartex::RELATIONSHIP_TYPE;
            let manual = extended_only && !extended;
            let remaining = if manual { &mut classic } else { &mut primary };
            if *remaining == 0 {
                continue;
            }
            let Ok(target) = link.target_partname() else {
                continue;
            };
            let copies = uses.remove(frame.relationship_id.as_str()).unwrap_or(1);
            if copies > 1 {
                let size = match self {
                    Self::Eager(p) => p.get_part(&target).ok().map(|p| p.blob().len()),
                    Self::Source(p) => p
                        .part(&target)
                        .and_then(|p| p.declared_uncompressed_size())
                        .ok()
                        .and_then(|n| usize::try_from(n).ok()),
                };
                if size.is_some_and(|n| n.saturating_add(FRAME) > *remaining / copies) {
                    *remaining = 0;
                    continue;
                }
            }
            if !charge(remaining, FRAME) {
                continue;
            }
            let Ok(Some(anchor)) = frames::anchor_of(&drawing.bytes, frame) else {
                continue;
            };
            let fragment = &drawing.bytes[frame.anchor.clone()];
            let Some((id, name)) = identity(fragment) else {
                continue;
            };
            let expected = frames::anchor_xml(&anchor, id, &name, &frame.relationship_id, extended);
            if expected.as_bytes() != fragment {
                continue;
            }
            let Ok(Some(chart)) = self.read(&target, remaining) else {
                continue;
            };
            if chart.content_type != frames::chart_content_type(link.reltype())
                || !self.standard_companions(chart.rels, extended, remaining)
            {
                continue;
            }
            visit(i + 1, name, anchor, &chart.bytes);
        }
        *spent = MAX_MARKUP - primary;
        if let Some(bytes) = ordinary {
            *bytes += initial - classic;
        }
        Ok(frames.len())
    }

    // A dump has no assignment for a custom style, colour scheme or
    // extra relationships. Compare the actual parts that add would write.
    fn standard_companions(
        self,
        rels: &Relationships,
        extended: bool,
        remaining: &mut usize,
    ) -> bool {
        if !extended {
            return rels.is_empty();
        }
        if rels.len() != 2 {
            return false;
        }
        static STANDARD: std::sync::OnceLock<[Vec<u8>; 2]> = std::sync::OnceLock::new();
        let [style, colors] =
            STANDARD.get_or_init(|| [chartex::style_xml(), chartex::colors_xml()]);
        for (kind, content_type, expected) in [
            (
                chartex::STYLE_RELATIONSHIP_TYPE,
                chartex::STYLE_CONTENT_TYPE,
                style,
            ),
            (
                chartex::COLORS_RELATIONSHIP_TYPE,
                chartex::COLORS_CONTENT_TYPE,
                colors,
            ),
        ] {
            let target = rels
                .iter()
                .find(|r| r.reltype() == kind && !r.is_external())
                .and_then(|r| r.target_partname().ok());
            let Some(uri) = target else { return false };
            // A custom companion larger than the standard one cannot
            // match and need not consume the remaining chart budget.
            let cap = expected.len().min(*remaining);
            let mut left = cap;
            let part = self.read(&uri, &mut left);
            *remaining -= cap - left;
            let Ok(Some(part)) = part else {
                return false;
            };
            if part.content_type != content_type
                || !part.rels.is_empty()
                || part.bytes.as_ref() != expected.as_slice()
            {
                return false;
            }
        }
        true
    }
}

fn identity(fragment: &[u8]) -> Option<(u32, String)> {
    let mut reader = quick_xml::Reader::from_reader(fragment);
    loop {
        match reader.read_event().ok()? {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"cNvPr" => {
                return Some((
                    objects::attribute(&e, b"id")?.parse().ok()?,
                    objects::attribute(&e, b"name")?,
                ));
            },
            Event::Eof => return None,
            _ => {},
        }
    }
}
