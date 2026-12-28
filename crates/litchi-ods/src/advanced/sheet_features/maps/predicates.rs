//! Preserve the spelling of a predicate across the two ODS syntaxes.
//! Keys are decoded conditions. Only a source attribute whose decoded
//! form agrees with that key can supply the quoted bytes for publication.
use super::{CALCEXT, Result, Span, attribute, cf, condition, expression};
use crate::advanced::lexical_attribute_value_range;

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

// Prefer the cell's original occurrence. When creating a new map, take
// the payload of the corresponding rule in the same sheet's catalog.
pub(super) fn for_map(
    xml: &str,
    map: Option<&Span>,
    calc: Option<&Span>,
    test: &str,
) -> Result<Option<String>> {
    if let Some(s) = map
        && attribute(xml, s, b"style:condition")?
            .and_then(|v| condition(&v))
            .and_then(|c| expression(&c))
            .as_deref()
            == Some(test)
    {
        let (q, raw) = payload(xml, s, "style:condition")?;
        return Ok(Some(format!("{q}{raw}{q}")));
    }
    let Some(s) = calc else { return Ok(None) };
    let (q, raw) = payload(xml, s, "calcext:value")?;
    let value = if test.starts_with("cell-content()") {
        format!("cell-content(){raw}")
    } else if let Some(value) = expression(raw) {
        value
    } else {
        return Ok(None);
    };
    Ok(Some(format!("{q}of:{value}{q}")))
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
