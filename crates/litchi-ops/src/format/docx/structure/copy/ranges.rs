//! A range number must not join two different bookmarks or permissions
//! when a block enters a story. Text boxes can share the body's part.
use super::super::transfer;
use super::{Docx, Owner, Result, refusal};
use litchi_docx::document::Snapshot;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{events::Event, name::ResolveResult, reader::NsReader};
use std::{collections::HashMap, ops::Range};

#[inline(never)]
fn markers(
    xml: &[u8],
    word: &[u8],
    visit: &mut dyn FnMut(String, Range<usize>) -> Result<()>,
) -> Result<()> {
    if memchr::memmem::find(xml, b"Start").is_none() {
        return Ok(());
    }
    let mut reader = NsReader::from_reader(xml);
    loop {
        let tag = match transfer::event(&mut reader)? {
            Event::Start(tag) | Event::Empty(tag) => tag,
            Event::Eof => return Ok(()),
            _ => continue,
        };
        let (ns, name) = reader.resolver().resolve_element(tag.name());
        if !matches!(ns, ResolveResult::Bound(n) if n.as_ref() == word) {
            continue;
        }
        let Some((family @ ("bookmark" | "perm"), _)) = Snapshot::range_marker(name.as_ref())
        else {
            continue;
        };
        let mut attrs = tag.checked_attributes();
        while let Some(attr) = transfer::attribute(&mut attrs)? {
            let (ns, name) = reader.resolver().resolve_attribute(attr.key);
            if name.as_ref() != b"id"
                || !matches!(ns, ResolveResult::Bound(n) if n.as_ref() == word)
            {
                continue;
            }
            let start = (attr.value.as_ptr() as usize)
                .checked_sub(xml.as_ptr() as usize)
                .filter(|&at| at <= xml.len().saturating_sub(attr.value.len()))
                .ok_or_else(|| refusal("cannot locate the range number"))?;
            let value = transfer::value(&attr, &reader)?;
            let key = match value.trim().parse::<i64>() {
                Ok(number) => format!("{family} {number}"),
                Err(_) => format!("{family} {value}"),
            };
            visit(key, start..start + attr.value.len())?;
            break;
        }
    }
}

/// Give each colliding pair one free number, including any markers
/// immediately outside its block. Leave all other bytes in place.
pub(super) fn renumber(
    block: Vec<u8>,
    doc: &Docx,
    main: &Snapshot,
    receiver: &Owner,
    departing: usize,
    take: &mut dyn FnMut() -> Result<u32>,
) -> Result<Vec<u8>> {
    let word = main.word_namespace().as_bytes();
    let mut own = Vec::new();
    let mut keys = HashMap::<String, usize>::new();
    let mut numbers = Vec::new();
    markers(&block, word, &mut |key, span| {
        let index = *keys.entry(key).or_insert(numbers.len());
        if index == numbers.len() {
            numbers.push((0, String::new()));
        }
        numbers[index].0 += departing;
        own.push((index, span));
        Ok(())
    })?;
    if own.is_empty() {
        return Ok(block);
    }
    let receiving = match receiver.part() {
        Some(name) => doc
            .property_package()?
            .part_xml(name.as_str())?
            .ok_or_else(|| refusal("restore the missing story in Word"))?,
        None => main.shared_xml()?,
    };
    // The original part still includes all markers that will be cut.
    // Only occurrences beyond that count can collide with the new block.
    markers(&receiving, word, &mut |key, _| {
        if let Some(&index) = keys.get(&key) {
            let (leaving, number) = &mut numbers[index];
            if *leaving > 0 {
                *leaving -= 1;
            } else if number.is_empty() {
                *number = take()?.to_string();
            }
        }
        Ok(())
    })?;
    let mut result = Vec::new();
    let mut from = 0;
    for (index, span) in own {
        let number = &numbers[index].1;
        if number.is_empty() {
            continue;
        }
        result.extend_from_slice(&block[from..span.start]);
        result.extend_from_slice(number.as_bytes());
        from = span.end;
    }
    if from == 0 {
        return Ok(block);
    }
    result.extend_from_slice(&block[from..]);
    Ok(result)
}
