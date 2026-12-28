//! Preserve the spelling of a predicate across the two ODS syntaxes.
//! Keys are decoded conditions. Only a source attribute whose decoded
//! form agrees with that key can supply the quoted bytes for publication.
use super::{
    BTreeMap, CALCEXT, Result, STYLE, Span, attribute, cf, condition, expression, is_element,
};
use crate::advanced::lexical_attribute_value_range;

pub(super) type Copies = BTreeMap<String, String>;

fn payload<'a>(xml: &'a str, s: &Span, key: &str) -> Result<(&'a str, &'a str)> {
    let range = lexical_attribute_value_range(xml, s.start..s.tag_end, key.as_bytes())?;
    Ok((&xml[range.start - 1..range.start], &xml[range]))
}

// Carry the original value alongside its occurrence through the priority sort.
pub(super) fn promoted(xml: &str, s: &Span) -> Result<Option<String>> {
    let (q, raw) = payload(xml, s, "style:condition")?;
    Ok(condition(raw).map(|value| format!("{q}{value}{q}")))
}

pub(in crate::advanced::sheet_features) fn unchanged(
    xml: &str,
    spans: &[Span],
    at: usize,
    format: &cf::Format,
) -> Result<Vec<Option<String>>> {
    let mut copies = Vec::new();
    let mut prior = super::super::drawing::direct(spans, at, CALCEXT, "condition").into_iter();
    for rule in &format.rules {
        let mut quoted = None;
        if let cf::Rule::Condition(rule) = rule
            && let Some(i) = prior.next()
            && attribute(xml, &spans[i], b"calcext:value")?.as_deref() == Some(&rule.condition)
        {
            let (q, raw) = payload(xml, &spans[i], "calcext:value")?;
            quoted = Some(format!("{q}{raw}{q}"));
        }
        copies.push(quoted);
    }
    Ok(copies)
}

pub(super) fn copies(xml: &str, spans: &[Span]) -> Result<Copies> {
    let mut copies = Copies::new();
    for s in spans {
        let from_map = is_element(s, STYLE, "map");
        if !from_map && !is_element(s, CALCEXT, "condition") {
            continue;
        }
        let (key, address) = if from_map {
            ("style:condition", b"style:base-cell-address".as_slice())
        } else {
            ("calcext:value", b"calcext:base-cell-address".as_slice())
        };
        let Some(value) = attribute(xml, s, key.as_bytes())? else {
            continue;
        };
        let calc = if from_map {
            let Some(test) = condition(&value) else {
                continue;
            };
            test
        } else {
            value
        };
        let Some(test) = expression(&calc) else {
            continue;
        };
        let (q, raw) = payload(xml, s, key)?;
        let base = attribute(xml, s, address)?.unwrap_or_default();
        let normalized = super::parse_address(&base)
            .and_then(|(sheet, rect)| Some(super::address(&sheet?, rect)));
        let id = format!("{test}\0{}", normalized.as_deref().unwrap_or(&base));
        if from_map {
            copies.insert(id, format!("{q}{raw}{q}"));
        } else if let std::collections::btree_map::Entry::Vacant(entry) = copies.entry(id) {
            let value = if test.starts_with("cell-content()") {
                format!("cell-content(){raw}")
            } else if let Some(value) = expression(raw) {
                value
            } else {
                continue;
            };
            entry.insert(format!("{q}of:{value}{q}"));
        }
    }
    Ok(copies)
}

// The Calc writer runs before the sheet projection. Check what it wrote
// against the original typed conditions, especially for map-only promotion.
pub(in crate::advanced::sheet_features) fn check(
    markup: &str,
    formats: &[cf::Format],
) -> Result<()> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_str(markup);
    let mut expected = formats.iter().flat_map(cf::Format::conditions);
    let error =
        || super::super::invalid_error("ODS calcext:value differs from the requested condition");
    loop {
        match reader.read_event().map_err(|_| error())? {
            Event::Empty(t) | Event::Start(t) if t.name().as_ref() == b"calcext:condition" => {
                let attr = t
                    .try_get_attribute("calcext:value")
                    .map_err(|_| error())?
                    .ok_or_else(error)?;
                let actual = attr
                    .decoded_and_normalized_value(
                        quick_xml::XmlVersion::Explicit1_0,
                        reader.decoder(),
                    )
                    .map_err(|_| error())?;
                if expected.next().is_none_or(|rule| rule.condition != actual) {
                    return Err(error());
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    if expected.next().is_some() {
        return Err(error());
    }
    Ok(())
}
