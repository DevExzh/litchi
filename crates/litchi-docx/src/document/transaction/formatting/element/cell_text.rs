//! Plain paragraphs eligible for cell text replacement.

use quick_xml::events::Event;

use super::super::super::{ParagraphMarkers, TextOwner, scan_text_owner_with_policy};
use super::element_children;
use crate::paragraph::extract_word_paragraph_text_with_bindings;

/// Reuse the scanned text for a single ordinary paragraph. For plain cells
/// with proofing marks or multiple paragraphs, compare the whole visible
/// value before a replacement could discard the runs or paragraph marks.
pub(super) fn unchanged(
    cell: &[u8],
    first: &[u8],
    inherited: &[(Option<Vec<u8>>, Vec<u8>)],
    single: Option<&TextOwner>,
    text: &str,
) -> bool {
    if let Some(owner) = single {
        if owner.text == text {
            return true;
        }
        // The visible cell text reads a carriage return as a line feed.
        if !owner.text.contains('\r') {
            return false;
        }
    }
    is_plain_text_block(first)
        && extract_word_paragraph_text_with_bindings(cell, "\n", inherited)
            .is_ok_and(|current| current == text)
}

/// Only a single carriage return has an unambiguous run to keep here.
/// Other plain paragraphs retain the cell writer's replacement behavior.
pub(super) fn proofed_break(
    xml: &[u8],
    inherited: &[(Option<Vec<u8>>, Vec<u8>)],
) -> Option<TextOwner> {
    let owner = scan_text_owner_with_policy(xml, b"p", ParagraphMarkers::Proofing).ok()?;
    let [slot] = owner.slots.as_slice() else {
        return None;
    };
    if slot.local_name != b"cr" {
        return None;
    }
    let p = element_children(xml, b"p", inherited).ok()?;
    (p.count(b"r") == 1 && p.count(b"proofErr") != 0).then_some(owner)
}

/// Whether `xml` is a paragraph whose removal loses only text: its
/// properties and runs of text, symbols, tabs and breaks.
pub(super) fn is_plain_text_block(xml: &[u8]) -> bool {
    let mut reader = quick_xml::Reader::from_reader(xml);
    // Depth inside a `w:pPr` or `w:rPr` subtree, whose content is formatting.
    let mut properties = 0usize;
    let mut depth = 0usize;
    loop {
        let (local, empty) = match reader.read_event() {
            Ok(Event::Start(element)) => (element.local_name().as_ref().to_vec(), false),
            Ok(Event::Empty(element)) => (element.local_name().as_ref().to_vec(), true),
            Ok(Event::End(_)) => {
                depth = depth.saturating_sub(1);
                if properties > depth {
                    properties = 0;
                }
                continue;
            },
            Ok(Event::Eof) => return true,
            Ok(_) => continue,
            Err(_) => return false,
        };
        if properties == 0 {
            let allowed = match depth {
                0 => local == b"p",
                1 => matches!(local.as_slice(), b"pPr" | b"r" | b"proofErr"),
                _ => matches!(
                    local.as_slice(),
                    b"rPr"
                        | b"t"
                        | b"tab"
                        | b"br"
                        | b"cr"
                        | b"noBreakHyphen"
                        | b"softHyphen"
                        | b"sym"
                        | b"lastRenderedPageBreak"
                ),
            };
            if !allowed {
                return false;
            }
            if !empty && matches!(local.as_slice(), b"pPr" | b"rPr") {
                properties = depth + 1;
            }
        }
        if !empty {
            depth += 1;
        }
    }
}
