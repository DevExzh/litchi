//! Sparse pronunciation guides for shared and inline worksheet strings.

use super::Worksheet;
use crate::cell::Store;
use crate::error::{Result, invalid};
use crate::raw::{namespace::is_spreadsheetml_name, strings::decode_spreadsheet_text};
use crate::style::cell_format::{Font, FormatTable};
use crate::{Address, PhoneticAlignment, PhoneticType};
use litchi_ooxml_common::mce::process_ooxml;
use quick_xml::XmlVersion;
use quick_xml::encoding::Decoder;
use quick_xml::events::{BytesStart, Event};
use quick_xml::reader::NsReader;
use std::collections::{BTreeMap, BTreeSet};
use std::sync::Arc;

/// Identity of one shared string within an immutable workbook snapshot.
/// Equal keys allow reuse of the text, its formatting and its pronunciation
/// across cells. Each cell keeps its own visibility setting.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct SharedTextKey(usize);

/// A cell's pronunciation guide, its base formatting and display settings.
#[non_exhaustive]
pub struct CellReading<'a> {
    /// The text and UTF-16 ranges as stored, before any display transformation.
    pub guide: &'a crate::authoring::Phonetic,
    /// Conversion applied to the guide by the spreadsheet application.
    pub kind: PhoneticType,
    /// Placement of the guide above the base text.
    pub alignment: PhoneticAlignment,
    /// The referenced font, including fonts unused by cell styles.
    pub font: Option<&'a Font>,
    /// The base string's formatted runs, when present.
    pub rich_text: Option<&'a crate::RichText>,
    /// Whether this cell requests visible guides.
    pub visible: bool,
    /// A workbook-local cache key. Inline strings have no key.
    pub shared_key: Option<SharedTextKey>,
}

#[derive(Debug)]
pub(super) struct Guide {
    reading: crate::authoring::Phonetic,
    kind: PhoneticType,
    alignment: PhoneticAlignment,
    rich_text: Option<crate::RichText>,
}

pub(super) type Shared = BTreeMap<usize, Option<Guide>>;

/// Indexed cell pronunciation guides on one worksheet.
pub struct Readings<'a> {
    store: &'a Store,
    shared: &'a Shared,
    inline: BTreeMap<Address, Option<Guide>>,
    visible: BTreeSet<Address>,
    styles: Option<Arc<FormatTable>>,
}

impl Readings<'_> {
    /// Identify a shared string, with or without a guide. Inline strings,
    /// non-text cells and missing coordinates have no shared key.
    pub fn shared_key(&self, address: Address) -> Option<SharedTextKey> {
        self.store.entry(address)?.shared_string.map(SharedTextKey)
    }

    /// Look up a string's guide and its cell-specific visibility. A string
    /// with formatting defaults but no readings has an empty guide.
    ///
    /// # Errors
    ///
    /// Returns a format error for malformed or unsupported annotations at this cell.
    pub fn get(&self, address: Address) -> Result<Option<CellReading<'_>>> {
        let (entry, shared_key) = if let Some(item) = self.inline.get(&address) {
            (item, None)
        } else if !self.shared.is_empty()
            && let Some(key) = self.shared_key(address)
            && let Some(item) = self.shared.get(&key.0)
        {
            (item, Some(key))
        } else {
            return Ok(None);
        };
        let guide = entry
            .as_ref()
            .ok_or_else(|| invalid("invalid string pronunciation guide"))?;
        Ok(Some(CellReading {
            guide: &guide.reading,
            kind: guide.kind,
            alignment: guide.alignment,
            font: self
                .styles
                .as_ref()
                .and_then(|table| table.font(guide.reading.font)),
            rich_text: guide.rich_text.as_ref(),
            visible: self.visible.contains(&address),
            shared_key,
        }))
    }
}

fn annotated(xml: &[u8]) -> bool {
    memchr::memmem::find(xml, b"rPh").is_some()
        || memchr::memmem::find(xml, b"phoneticPr").is_some()
}

fn needs_sheet_scan(xml: &[u8], shared_guides: bool) -> bool {
    // The sheet's own phoneticPr is common even without inline strings.
    // It neither marks a cell as visible nor supplies an inline reading.
    memchr::memmem::find(xml, b"rPh").is_some()
        || (memchr::memmem::find(xml, b"phoneticPr").is_some()
            && (memchr::memmem::find(xml, b"<is").is_some()
                || memchr::memmem::find(xml, b":is").is_some()))
        || (shared_guides
            && memchr::memmem::find_iter(xml, b"ph").any(|at| {
                xml[..at].last().is_some_and(u8::is_ascii_whitespace)
                    && xml
                        .get(at + 2)
                        .is_some_and(|b| *b == b'=' || b.is_ascii_whitespace())
            }))
}

impl Worksheet {
    /// Read shared and inline pronunciation guides without including readings
    /// in the scalar values or changing the editability of rich text.
    ///
    /// # Errors
    ///
    /// Returns a read error for an unreadable worksheet or shared string table.
    pub fn readings(&self) -> Result<Readings<'_>> {
        let store = self.store()?;
        let owner = &self.owner;
        let shared = owner.readings.get_or_try_init(|| -> Result<Shared> {
            let mut shared = Shared::new();
            if let Some(uri) = &owner.shared_strings_uri {
                let xml = owner.package.get_part(uri)?.blob();
                if annotated(xml) {
                    scan(
                        xml,
                        |where_, item| {
                            if let Place::Shared(index) = where_ {
                                shared.insert(index, item);
                            }
                        },
                        &mut BTreeSet::new(),
                    )?;
                }
            }
            Ok(shared)
        })?;
        let mut inline = BTreeMap::new();
        let mut visible = BTreeSet::new();
        let xml = owner.package.get_part(&self.data.part_uri)?.blob();
        if needs_sheet_scan(xml, !shared.is_empty()) {
            scan(
                xml,
                |where_, item| {
                    if let Place::Inline(at) = where_ {
                        inline.insert(at, item);
                    }
                },
                &mut visible,
            )?;
        }
        let styles = if shared.is_empty() && inline.is_empty() {
            None
        } else {
            owner.format_table().ok()
        };
        Ok(Readings {
            store,
            shared,
            inline,
            visible,
            styles,
        })
    }
}

enum Place {
    Shared(usize),
    Inline(Address),
}

#[derive(Default)]
struct Item {
    start: usize,
    formatted: bool,
    invalid: bool,
    properties: Option<crate::PhoneticProperties>,
    text: String,
    reading: String,
    offset: u32,
    base: Option<(u32, u32)>,
    runs: Vec<(u32, u32, u32, u32)>,
}

impl Item {
    fn finish_run(&mut self) -> Result<()> {
        let Some((start, end)) = self.base.take() else {
            self.invalid = true;
            return Ok(());
        };
        let part = decode_spreadsheet_text(&self.reading)?;
        let length = u32::try_from(part.encode_utf16().count()).unwrap_or(u32::MAX);
        if start >= end || length == 0 || self.runs.last().is_some_and(|prev| prev.1 > start) {
            self.invalid = true;
            return Ok(());
        }
        let next = self
            .offset
            .checked_add(length)
            .ok_or_else(|| invalid("pronunciation text is too long"))?;
        self.runs.push((start, end, self.offset, next));
        self.text.push_str(&part);
        self.offset = next;
        Ok(())
    }

    fn finish(
        self,
        xml: &[u8],
        resolver: &quick_xml::name::NamespaceResolver,
    ) -> Result<Option<Guide>> {
        if self.invalid {
            return Ok(None);
        }
        let rich_text = if self.formatted {
            let Some(rich) = super::model::annotated_runs(&xml[self.start..], resolver)? else {
                return Ok(None);
            };
            Some(rich)
        } else {
            None
        };
        Ok(Some(Guide {
            reading: crate::authoring::Phonetic {
                font: self.properties.map_or(0, |p| p.font_id()),
                text: self.text,
                runs: self.runs,
            },
            kind: self
                .properties
                .map_or(PhoneticType::FullWidthKatakana, |p| p.phonetic_type()),
            alignment: self
                .properties
                .map_or(PhoneticAlignment::Left, |p| p.alignment()),
            rich_text,
        }))
    }
}

fn attr(element: &BytesStart<'_>, decoder: Decoder, key: &str) -> Option<String> {
    element
        .try_get_attribute(key)
        .ok()
        .flatten()?
        .decoded_and_normalized_value(XmlVersion::Explicit1_0, decoder)
        .ok()
        .map(|v| v.into_owned())
}

#[derive(Clone, Copy)]
enum Context {
    Root,
    Strings,
    Worksheet,
    Data,
    Row,
    Cell,
    String,
    Run,
    Text,
    Properties,
    Other,
}

/// Match only direct SpreadsheetML children. An extension can contain
/// similarly named cells, style records or strings.
fn scan(
    original: &[u8],
    mut insert: impl FnMut(Place, Option<Guide>),
    visible: &mut BTreeSet<Address>,
) -> Result<()> {
    use Context as C;
    let xml = process_ooxml(original)?;
    let origin = litchi_core::xml::ReaderOrigin::of(&xml);
    let mut reader = NsReader::from_reader(xml.as_ref());
    reader.config_mut().expand_empty_elements = true;
    let mut stack = vec![C::Root];
    let mut count = 0usize;
    let mut position = super::model::TextPosition::default();
    let mut address = None;
    let mut item = Item::default();
    let mut place = None;
    loop {
        let offset = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("pronunciation guide position overflow"))?;
        let event = reader
            .read_event()
            .map_err(|e| invalid(format!("malformed pronunciation markup: {e}")))?;
        let parent = *stack
            .last()
            .ok_or_else(|| invalid("unbalanced pronunciation markup"))?;
        match event {
            Event::Start(element) => {
                let decoder = reader.decoder();
                let (namespace, local) = reader.resolver().resolve_element(element.name());
                let name = if is_spreadsheetml_name(&namespace, element.name(), local.as_ref()) {
                    local.as_ref()
                } else {
                    b""
                };
                let current = match (parent, name) {
                    (C::Root, b"sst") => C::Strings,
                    (C::Root, b"worksheet") => C::Worksheet,
                    (C::Worksheet, b"sheetData") => C::Data,
                    (C::Data, b"row") => {
                        position.row(attr(&element, decoder, "r").as_deref())?;
                        C::Row
                    },
                    (C::Row, b"c") => {
                        let at = position.cell(attr(&element, decoder, "r").as_deref())?;
                        address = Some(at);
                        if matches!(attr(&element, decoder, "ph").as_deref(), Some("true" | "1")) {
                            visible.insert(at);
                        }
                        C::Cell
                    },
                    (C::Strings, b"si") | (C::Cell, b"is") => {
                        item = Item {
                            start: offset,
                            ..Default::default()
                        };
                        place = if name == b"si" {
                            count += 1;
                            Some(Place::Shared(count - 1))
                        } else {
                            address.map(Place::Inline)
                        };
                        C::String
                    },
                    (C::String, b"r") => {
                        item.formatted = true;
                        C::Other
                    },
                    (C::String, b"rPh") => {
                        item.reading.clear();
                        item.base = attr(&element, decoder, "sb")
                            .and_then(|s| s.parse().ok())
                            .zip(attr(&element, decoder, "eb").and_then(|s| s.parse().ok()));
                        C::Run
                    },
                    (C::Run, b"t") => C::Text,
                    (C::String, b"phoneticPr") => {
                        let properties = crate::phonetic_properties::parse_attributes(
                            &element,
                            decoder,
                            reader.resolver(),
                        );
                        item.invalid |= item.properties.is_some() || properties.is_err();
                        item.properties = properties.ok();
                        C::Properties
                    },
                    (C::Run | C::Properties | C::Text, _) => {
                        item.invalid = true;
                        C::Other
                    },
                    _ => C::Other,
                };
                stack.push(current);
            },
            Event::Text(t) if matches!(parent, C::Text) => {
                item.reading.push_str(
                    &t.xml10_content()
                        .map_err(|e| invalid(format!("invalid pronunciation text: {e}")))?,
                );
            },
            Event::CData(t) if matches!(parent, C::Text) => {
                item.reading.push_str(
                    &t.xml10_content()
                        .map_err(|e| invalid(format!("invalid pronunciation CDATA: {e}")))?,
                );
            },
            Event::GeneralRef(r) if matches!(parent, C::Text) => {
                item.reading
                    .push_str(&litchi_ooxml_common::xml::decode_xml_reference(&r)?);
            },
            Event::End(_) => {
                stack.pop();
                match parent {
                    C::Run => item.finish_run()?,
                    C::String
                        if (item.invalid || item.properties.is_some() || !item.runs.is_empty()) =>
                    {
                        if let Some(at) = place.take() {
                            insert(
                                at,
                                std::mem::take(&mut item).finish(&xml, reader.resolver())?,
                            );
                        }
                    },
                    _ => {},
                }
            },
            Event::Eof => return Ok(()),
            _ => {},
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sheet_defaults_do_not_trigger_visibility_scans() {
        let file = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/ooxml/xlsx/FormatChoiceTests.xlsx");
        let book = crate::Package::open(file).unwrap();
        for index in 0..2usize {
            let sheet = book.sheet(index).unwrap().unwrap();
            let xml = sheet.owner.package.get_part(&sheet.data.part_uri).unwrap();
            assert!(annotated(xml.blob()));
            assert!(!needs_sheet_scan(xml.blob(), true));
            let readings = sheet.readings().unwrap();
            let first = readings
                .get(Address::from_a1("A1").unwrap())
                .unwrap()
                .unwrap();
            assert!(!first.visible);
        }
    }

    #[test]
    fn visibility_spacing_and_prefixed_inline_readings_still_trigger_scans() {
        for attribute in [" ph='1'", "\nph\t= 'true'", "\tph\r\n=\"1\""] {
            let xml = format!(
                r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <sheetData><row r="1"><c r="A1" t="s"{attribute}><v>0</v></c></row></sheetData>
                </worksheet>"#
            );
            assert!(needs_sheet_scan(xml.as_bytes(), true));
            let mut visible = BTreeSet::new();
            scan(xml.as_bytes(), |_, _| {}, &mut visible).unwrap();
            assert!(visible.contains(&Address::from_a1("A1").unwrap()));
        }
        assert!(needs_sheet_scan(
            br#"<m:is><m:t>x</m:t><m:phoneticPr fontId="2"/></m:is>"#,
            false
        ));
    }

    #[test]
    fn inline_reading_and_base_runs_do_not_consume_extension_text() {
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x="urn:unrelated">
            <sheetData><row r="3"><c r="A3"/><c t="inlineStr" ph="true"><is>
            <r><rPr><b></b></rPr><t>東</t></r><r><t>京</t></r>
            <rPh sb="0" eb="1"><t><![CDATA[ト]]>&#x30A6;</t></rPh>
            <rPh sb="1" eb="2"><t>キョウ</t></rPh>
            <x:rPh sb="0" eb="2"><x:t>wrong</x:t></x:rPh>
            <phoneticPr fontId="3" type="noConversion" alignment="distributed"/>
            </is></c></row></sheetData><phoneticPr fontId="5"/></worksheet>"#;
        let mut shown = BTreeSet::new();
        let mut found = Vec::new();
        scan(
            xml.as_bytes(),
            |place, guide| {
                let Place::Inline(cell) = place else {
                    panic!("expected inline reading")
                };
                found.push((cell, guide.unwrap()));
            },
            &mut shown,
        )
        .unwrap();
        assert_eq!(found.len(), 1);
        let (cell, guide) = &found[0];
        assert_eq!(*cell, Address::from_a1("B3").unwrap());
        assert!(shown.contains(cell));
        assert_eq!(guide.reading.text, "トウキョウ");
        assert_eq!(guide.reading.runs, [(0, 1, 0, 2), (1, 2, 2, 5)]);
        assert_eq!(guide.reading.font, 3);
        assert_eq!(guide.kind, PhoneticType::NoConversion);
        assert_eq!(guide.alignment, PhoneticAlignment::Distributed);
        let rich = guide.rich_text.as_ref().unwrap();
        assert_eq!(rich.text(), "東京");
        assert!(rich.runs()[0].font().unwrap().bold);
    }

    #[test]
    fn malformed_guides_do_not_shift_later_shared_indices() {
        let xml = r#"<s:sst xmlns:s="http://purl.oclc.org/ooxml/spreadsheetml/main">
            <s:si/><s:si><s:t>one</s:t><s:rPh sb="2" eb="1"><s:t>bad</s:t></s:rPh></s:si>
            <s:si><s:t>two</s:t><s:phoneticPr fontId="bad"/></s:si>
            <s:si><s:t>東京</s:t><s:rPh sb="0" eb="2"><s:t>_x30C8_ウキョウ</s:t></s:rPh></s:si>
        </s:sst>"#;
        let mut items = Shared::new();
        scan(
            xml.as_bytes(),
            |place, item| {
                let Place::Shared(index) = place else {
                    panic!("expected shared reading")
                };
                items.insert(index, item);
            },
            &mut BTreeSet::new(),
        )
        .unwrap();
        assert_eq!(items.len(), 3);
        assert!(items[&1].is_none() && items[&2].is_none());
        assert_eq!(items[&3].as_ref().unwrap().reading.text, "トウキョウ");
    }
}
