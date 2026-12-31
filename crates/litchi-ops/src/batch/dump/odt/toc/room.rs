//! Estimate how much of a dump with an outline fits a replay, without one.
//!
//! A replay keeps the compressed package of every publication. Sketch the
//! markup that the commands author and compress it on the way, so that a
//! long report of similar tables is charged what its packages really weigh.
use super::{BatchItem, Props};
use crate::format::odt::write::coalesce::{
    REPLAY_WINDOW, VALUE_GROUP, replay_group, starts_outline,
};
use crate::{PropValue, transaction::SemanticLimits};
use flate2::{Compress, Compression, FlushCompress};
use std::fmt::Write as _;

/// The other package members, with the styles that an outline adds.
const EMPTY: usize = 6144;

/// The sketched markup to collect before it is compressed.
const CHUNK: usize = 8192;

/// The most markup one heading or title may author. A replay limits the
/// patch of a single command to 4 MiB.
const FIELD: usize = 1024 * 1024;

// Small documents reach a lower limit in tests.
#[cfg(test)]
std::thread_local! {
    pub(super) static HISTORY: std::cell::Cell<usize> = const { std::cell::Cell::new(usize::MAX) };
}

/// The number of leading items that a replay takes in both modes.
pub(super) fn fitting(items: &[BatchItem<'static>]) -> usize {
    let limit = SemanticLimits::default().max_snapshot_bytes();
    #[cfg(test)]
    let limit = limit.min(HISTORY.get());
    let mut room = Room::new();
    let fits = |item: &&BatchItem<'static>| {
        room.push(item);
        room.retained.saturating_add(room.package()) <= limit
    };
    items.iter().take_while(fits).count()
}

/// What the estimate charges for all items.
pub(in crate::batch::dump::odt) fn charge<'a>(
    items: impl IntoIterator<Item = &'a BatchItem<'static>>,
) -> usize {
    let mut room = Room::new();
    items.into_iter().for_each(|item| room.push(item));
    room.retained + room.package()
}

/// Whether the markup of a heading or title stays within one command.
pub(super) fn takes(text: &str) -> bool {
    text.len() <= FIELD && {
        let mut xml = String::new();
        escape(&mut xml, text);
        xml.len() <= FIELD
    }
}

struct Room {
    deflate: Compress,
    xml: String,
    packed: Vec<u8>,
    /// Bytes of pictures, which are stored as they are.
    stored: usize,
    /// All packages before the open publication.
    retained: usize,
    outline: bool,
    group: Option<crate::format::odt::Kind>,
    window: usize,
    /// Whether another group ends where the open one starts.
    follows: bool,
    /// The cell values in the open publication.
    values: usize,
    count: usize,
}

impl Room {
    fn new() -> Self {
        Self {
            deflate: Compress::new(Compression::default(), false),
            xml: String::with_capacity(2 * CHUNK),
            packed: Vec::with_capacity(2 * CHUNK),
            stored: 0,
            retained: 0,
            outline: false,
            group: None,
            window: 0,
            follows: false,
            values: 0,
            count: 0,
        }
    }

    /// The package after the last command. The added part covers the
    /// difference between the sketch and the markup of the writer.
    fn package(&self) -> usize {
        let packed = self.deflate.total_out() as usize + self.xml.len();
        packed
            .saturating_add(packed / 16 * 3)
            .saturating_add(self.stored)
            .saturating_add(EMPTY)
    }

    fn push(&mut self, item: &BatchItem<'static>) {
        self.outline |= starts_outline(item);
        let group = if self.outline {
            replay_group(item)
        } else {
            None
        };
        let props = item.props.as_ref().map_or(&[][..], Props::as_slice);
        // Consecutive cell values share publications in both modes.
        let value = item.command == "set" && props.iter().any(|(key, _)| key.as_str() == "value");
        let joins = if value {
            (1..VALUE_GROUP).contains(&self.values)
        } else {
            group.is_some() && group == self.group && self.window < REPLAY_WINDOW
        };
        self.values = match (value, joins) {
            (false, _) => 0,
            (true, true) => self.values + 1,
            (true, false) => 1,
        };
        if !joins {
            self.publish();
            self.window = 0;
            self.follows = group.is_some() && self.group.is_some();
        }
        self.window += 1;
        self.group = group;
        self.count += 1;
        self.sketch(item.kind.as_deref().unwrap_or("set"), props);
        if self.xml.len() >= CHUNK {
            self.compress();
        }
        // The first command after another group is published on its own,
        // before the commands that share an edit with each other.
        if self.window == 2 && self.follows {
            self.publish();
        }
        // An add on its own can publish its formatting in a second edit.
        let formatted = |(key, _): &(crate::Key<'static>, _)| {
            !matches!(key.as_str(), "text" | "rows" | "cols" | "level")
        };
        if !joins
            && item.command == "add"
            && item.kind.as_deref() != Some("comment")
            && props.iter().any(formatted)
        {
            self.publish();
        }
    }

    fn publish(&mut self) {
        self.retained = self.retained.saturating_add(self.package());
    }

    fn sketch(&mut self, kind: &str, props: &[(crate::Key<'static>, PropValue<'static>)]) {
        let xml = &mut self.xml;
        let n = self.count;
        let _ = write!(xml, "<text:{kind}>");
        let (mut rows, mut columns) = (0usize, 0usize);
        let mut styled = false;
        for (key, value) in props {
            match (key.as_str(), value) {
                ("rows", PropValue::Int(n)) => rows = *n as usize,
                ("cols", PropValue::Int(n)) => columns = *n as usize,
                ("src", value) => {
                    let source = value.as_text().unwrap_or_default();
                    self.stored = self.stored.saturating_add(source.len() / 4 * 3 + 256);
                },
                ("text", value) => escape(xml, value.as_text().unwrap_or_default()),
                (key, value) => {
                    if !std::mem::replace(&mut styled, true) {
                        let _ = write!(
                            xml,
                            r#"<style:style style:name="{n}" text:style-name="{n}">"#
                        );
                    }
                    let _ = write!(xml, r#"<style:text-properties fo:{key}=""#);
                    escape(xml, &value.to_string());
                    xml.push_str(r#""/>"#);
                },
            }
        }
        // Equal cells compress to less than a byte each. Sketch only the first.
        let cells = rows.saturating_mul(columns);
        for _ in 0..cells.min(256) {
            xml.push_str(
                r#"<table:table-cell office:value-type="string"><text:p/></table:table-cell>"#,
            );
        }
        self.stored = self.stored.saturating_add(cells / 2);
        if kind == "toc" {
            self.stored += 2048;
        }
        let _ = write!(xml, "</text:{kind}>");
    }

    /// End each chunk at a byte, so that the total is the size so far.
    fn compress(&mut self) {
        let mut rest = self.xml.as_bytes();
        loop {
            self.packed.clear();
            let before = self.deflate.total_in();
            let done = self
                .deflate
                .compress_vec(rest, &mut self.packed, FlushCompress::Sync);
            rest = &rest[(self.deflate.total_in() - before) as usize..];
            if done.is_err() || rest.is_empty() && self.packed.len() < self.packed.capacity() {
                break;
            }
        }
        self.xml.clear();
    }
}

/// Write text as the ODF codec does: white space becomes elements.
fn escape(xml: &mut String, text: &str) {
    let mut space = false;
    for c in text.chars() {
        match c {
            '&' => xml.push_str("&amp;"),
            '<' => xml.push_str("&lt;"),
            '>' => xml.push_str("&gt;"),
            '"' => xml.push_str("&quot;"),
            '\t' => xml.push_str("<text:tab/>"),
            '\n' | '\r' | '\x0b' => xml.push_str("<text:line-break/>"),
            ' ' if space => xml.push_str("<text:s/>"),
            _ => xml.push(c),
        }
        space = c == ' ';
    }
}
