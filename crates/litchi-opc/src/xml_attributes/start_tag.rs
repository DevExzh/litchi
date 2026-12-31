//! Attribute spans and edits on a single validated XML start tag.
use std::ops::Range;

/// Read the next key and value, keeping offsets into the original tag.
#[inline(never)]
fn next(tag: &[u8], at: &mut usize) -> Option<(Range<usize>, Range<usize>)> {
    let spaces = |i: &mut usize| {
        while tag.get(*i).is_some_and(u8::is_ascii_whitespace) {
            *i += 1;
        }
    };
    spaces(at);
    let start = *at;
    while !matches!(*tag.get(*at)?, b'=' | b'/' | b'>') && !tag[*at].is_ascii_whitespace() {
        *at += 1;
    }
    let key = start..*at;
    spaces(at);
    if *tag.get(*at)? != b'=' {
        return None;
    }
    *at += 1;
    spaces(at);
    let quote = *tag.get(*at)?;
    if !matches!(quote, b'"' | b'\'') {
        return None;
    }
    *at += 1;
    let start = *at;
    while *tag.get(*at)? != quote {
        *at += 1;
    }
    let value = start..*at;
    *at += 1;
    Some((key, value))
}

fn name_end(tag: &[u8]) -> usize {
    tag.iter()
        .position(|b| b.is_ascii_whitespace() || matches!(*b, b'/' | b'>'))
        .unwrap_or(tag.len())
}

/// The raw value of one attribute in an XML start tag, excluding quotes.
pub fn attribute_value(tag: &[u8], name: &[u8]) -> Option<Range<usize>> {
    let mut at = name_end(tag);
    while let Some((key, value)) = next(tag, &mut at) {
        if &tag[key] == name {
            return Some(value);
        }
    }
    None
}

/// Set or remove numeric attributes in source order. New attributes follow
/// in request order. The scratch entries are consumed as they are applied.
pub fn set_numbers(tag: &[u8], changes: &mut [(&[u8], Option<u32>)]) -> Vec<u8> {
    #[inline(never)]
    fn number(out: &mut Vec<u8>, value: u32) {
        use std::io::Write as _;
        write!(out, "=\"{value}\"").expect("writing to a Vec");
    }
    let mut out = Vec::with_capacity(tag.len() + 32);
    let mut start = 0;
    let close = tag
        .len()
        .saturating_sub(if tag.ends_with(b"/>") { 2 } else { 1 });
    let mut at = name_end(tag);
    while at < close {
        let whitespace = at;
        let Some((key, value)) = next(tag, &mut at) else {
            break;
        };
        let Some((_, new)) = changes
            .iter_mut()
            .find(|(name, _)| *name == &tag[key.clone()])
        else {
            continue;
        };
        if let Some(n) = new.take() {
            let equals = tag[key.end..value.start]
                .iter()
                .position(|&b| b == b'=')
                .unwrap_or(0);
            out.extend_from_slice(&tag[start..key.end + equals]);
            number(&mut out, n);
        } else {
            out.extend_from_slice(&tag[start..whitespace]);
        }
        start = at;
    }
    if start > close {
        return tag.to_vec();
    }
    out.extend_from_slice(&tag[start..close]);
    for (name, value) in changes {
        if let Some(n) = *value {
            out.push(b' ');
            out.extend_from_slice(name);
            number(&mut out, n);
        }
    }
    out.extend_from_slice(&tag[close..]);
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn changing_grid_attributes_preserves_foreign_names_and_quoted_values() {
        assert!(attribute_value(br#"<a:tr><a:tc h="11"/></a:tr>"#, b"h").is_none());
        let tag = br#"<d:tc x:rowSpan='7' gridSpan = '2' x:ref="a>b" hMerge="1"/>"#;
        let next = set_numbers(
            tag,
            &mut [
                (b"gridSpan", Some(3)),
                (b"rowSpan", Some(4)),
                (b"hMerge", None),
            ],
        );
        assert_eq!(
            next,
            br#"<d:tc x:rowSpan='7' gridSpan ="3" x:ref="a>b" rowSpan="4"/>"#
        );
        assert_eq!(&tag[attribute_value(tag, b"x:ref").unwrap()], b"a>b");
    }
}
