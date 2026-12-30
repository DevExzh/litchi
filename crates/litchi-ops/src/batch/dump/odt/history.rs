//! Budget the package retained at each ODT replay commit, including the
//! last metadata edit. Count XML before compression so a repetitive input
//! does not hide an expensive edit sequence.

use super::{BatchItem, Out, body_inline, group_inlines};
use crate::format::odt::write::coalesce::{MAX_APPEND_AUTHORED, MAX_RUN_AUTHORED};
use crate::{File, PropValue, Result};
use litchi_odt::body::{Body, authored_size};

/// The blank package, with room for ZIP and manifest overhead.
const EMPTY: usize = 4096;

#[derive(Clone, Copy, PartialEq)]
enum Group {
    Paragraphs,
    Runs,
    CellFormat,
    Single,
}

#[derive(Clone, Copy)]
struct Charge {
    group: Group,
    bytes: usize,
    follow_up: bool,
}

impl Charge {
    fn of(
        body: Body<'_>,
        item: &BatchItem<'_>,
        next: Option<&BatchItem<'_>>,
        limited: bool,
    ) -> Self {
        let props = item.props.as_ref().map_or(&[][..], |p| p.as_slice());
        let mut group = match item.kind.as_deref() {
            Some("paragraph") if item.parent.as_deref() == Some("/body") => Group::Paragraphs,
            Some(
                "run" | "picture" | "textbox" | "footnote" | "endnote" | "hyperlink" | "bookmark",
            ) => Group::Runs,
            // A single formatting set on the next cell's blank paragraph
            // joins the preceding runs when followed by its own run.
            None if item.command.as_str() == "set"
                && item
                    .path
                    .as_deref()
                    .is_some_and(|p| p.starts_with("/body/tbl[") && p.ends_with("/p[1]"))
                && next
                    .is_some_and(|n| n.kind.as_deref() == Some("run") && n.parent == item.path) =>
            {
                Group::CellFormat
            },
            _ => Group::Single,
        };
        // The element, its automatic style and any escaped property text.
        let mut bytes = 96usize;
        let mut rows = 0;
        let mut columns = 0;
        for (key, value) in props {
            match (key.as_str(), value) {
                ("rows", PropValue::Int(n)) => rows = *n as usize,
                ("cols", PropValue::Int(n)) => columns = *n as usize,
                // Embedded image bytes are not XML. Their base64 spelling already
                // exceeds the size stored in the ZIP member.
                ("src", PropValue::Text(text))
                    if limited
                        && item.kind.as_deref() == Some("picture")
                        && text.starts_with("data:") =>
                {
                    bytes = bytes.saturating_add(2048).saturating_add(text.len());
                },
                ("text", PropValue::Text(text)) => {
                    bytes = bytes.saturating_add(text_size(body, text));
                },
                _ => {
                    bytes = bytes.saturating_add(512).saturating_add(
                        value
                            .as_text()
                            .map_or(0, |text| text.len().saturating_mul(6)),
                    );
                    if key.as_str() == "style" && matches!(group, Group::Runs | Group::CellFormat) {
                        group = Group::Single;
                    }
                },
            }
        }
        // A table creates every cell with an empty paragraph, including
        // cells without any subsequent set or run in the dump.
        if rows != 0 {
            bytes = bytes.saturating_add(
                rows.saturating_mul(64usize.saturating_add(columns.saturating_mul(80))),
            );
        }
        // A standalone add can publish formatting in a second edit.
        let follow_up = (rows != 0 && props.len() > 2)
            || (item.kind.as_deref() == Some("paragraph") && !props.is_empty());
        Self {
            group,
            bytes,
            follow_up,
        }
    }
}

struct Budget {
    size: usize,
    retained: usize,
    group: Group,
    authored: usize,
}

impl Budget {
    fn new() -> Self {
        Self {
            size: EMPTY,
            retained: 0,
            group: Group::Single,
            authored: 0,
        }
    }

    fn flush(&mut self) {
        if self.authored > 0 {
            self.retained = self.retained.saturating_add(self.size);
            self.authored = 0;
        }
    }

    fn push(&mut self, charge: Charge) {
        let Charge {
            mut group,
            bytes,
            follow_up,
        } = charge;
        if group == Group::CellFormat {
            group = if self.group == Group::Runs {
                Group::Runs
            } else {
                Group::Single
            };
        }
        // An append the current run declines is published individually.
        if bytes > MAX_APPEND_AUTHORED
            || (self.authored > 0
                && (self.group != group || self.authored.saturating_add(bytes) > MAX_RUN_AUTHORED))
        {
            group = Group::Single;
        }
        if group == Group::Single {
            self.flush();
        }
        self.group = group;
        self.size = self.size.saturating_add(bytes);
        self.authored = self.authored.saturating_add(bytes);
        if group == Group::Single {
            self.flush();
            if follow_up {
                self.retained = self.retained.saturating_add(self.size);
            }
        }
    }

    fn fits(mut self, metadata: usize, limit: usize) -> bool {
        self.flush();
        self.retained
            .saturating_add(self.size)
            .saturating_add(metadata.saturating_mul(6))
            <= limit
    }
}

// Long plain runs need no character-by-character sizing. Soft breaks
// in the wire text become newlines before ODT markup is authored.
fn text_size(body: Body<'_>, text: &str) -> usize {
    let bytes = text.as_bytes();
    if memchr::memchr3(b' ', b'\t', 11, bytes).is_none()
        && memchr::memchr3(b'&', b'<', b'>', bytes).is_none()
        && memchr::memchr3(b'"', b'\'', b'\n', bytes).is_none()
    {
        return text.len();
    }
    if super::literal(text) {
        // Ordinary interior spaces cost one byte. Charge the fixed span
        // overhead and the possible final encoded space exactly as the leaf does.
        let sample = if text.ends_with(' ') { "a " } else { "a" };
        return text
            .len()
            .saturating_sub(sample.len())
            .saturating_add(authored_size(
                body,
                sample,
                &Default::default(),
                &Default::default(),
            ));
    }
    let breaks = memchr::memchr_iter(11, bytes).count();
    authored_size(body, text, &Default::default(), &Default::default())
        .saturating_add(breaks.saturating_mul(96))
}

pub(super) fn fits(out: &mut Out, blank: &File, metadata: usize, limit: usize) -> Result<bool> {
    let Some(file) = blank.odt_family() else {
        return Ok(false);
    };
    let body = file.body()?;
    let items = &out.items[1..]; // The dump declaration is not an edit.
    // Keep the first inline in place so the JSON buffer grows with its
    // text before accumulating a long sequence of paragraph commands.
    let prefix = items
        .iter()
        .position(body_inline)
        .map_or(items.len(), |i| i + 1);
    // Estimate both orders without scanning the text twice.
    let mut original = Budget::new();
    let mut grouped = Budget::new();
    let mut inlines = Vec::new();
    for (i, item) in items.iter().enumerate() {
        let charge = Charge::of(body, item, items.get(i + 1), out.marks.blocks.limited);
        original.push(charge);
        if i >= prefix && body_inline(item) {
            inlines.push(charge);
        } else {
            grouped.push(charge);
        }
    }
    if original.fits(metadata, limit) {
        return Ok(true);
    }
    for charge in inlines {
        grouped.push(charge);
    }
    if out.frames.nested || !grouped.fits(metadata, limit) {
        return Ok(false);
    }
    group_inlines(out, 1 + prefix);
    Ok(true)
}
