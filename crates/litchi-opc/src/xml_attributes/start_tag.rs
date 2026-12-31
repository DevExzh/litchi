//! Attribute spans and edits on a single validated XML start tag.
use std::ops::Range;

/// Rewrite a raw start tag, setting (`Some`) or removing (`None`) unprefixed
/// attributes; every other attribute keeps its bytes, and set attributes
/// that were absent are appended.
pub fn set_attributes(tag: &[u8], changes: &[(&[u8], Option<String>)]) -> Vec<u8> {
    let mut out = tag.to_vec();
    // Apply from the last existing attribute to the first so earlier spans
    // stay valid.
    let mut present: Vec<(Range<usize>, Option<&String>)> = Vec::new();
    let mut appended: Vec<(&[u8], &String)> = Vec::new();
    for (name, value) in changes {
        match attribute_span(tag, name) {
            Some(span) => present.push((span, value.as_ref())),
            None => {
                if let Some(value) = value {
                    appended.push((name, value));
                }
            },
        }
    }
    litchi_core::private::sort_by_key(&mut present, |(span, _)| std::cmp::Reverse(span.start));
    for (span, value) in present {
        match value {
            Some(value) => {
                let name_end = tag[span.clone()]
                    .iter()
                    .position(|byte| *byte == b'=')
                    .unwrap_or(0);
                let name = tag[span.start..span.start + name_end].to_vec();
                let mut replacement = name;
                replacement.extend_from_slice(b"=\"");
                replacement.extend_from_slice(value.as_bytes());
                replacement.push(b'"');
                out.splice(span, replacement);
            },
            None => {
                // Drop the attribute with the whitespace before it.
                let mut start = span.start;
                while start > 0 && tag[start - 1].is_ascii_whitespace() {
                    start -= 1;
                }
                out.splice(start..span.end, std::iter::empty());
            },
        }
    }
    if !appended.is_empty() {
        let close = if out.ends_with(b"/>") {
            out.len() - 2
        } else {
            out.len() - 1
        };
        let mut extra = Vec::new();
        for (name, value) in appended {
            extra.push(b' ');
            extra.extend_from_slice(name);
            extra.extend_from_slice(b"=\"");
            extra.extend_from_slice(value.as_bytes());
            extra.push(b'"');
        }
        out.splice(close..close, extra);
    }
    out
}

/// The span of a whole attribute (`name="value"`) of a raw start tag.
fn attribute_span(tag: &[u8], name: &[u8]) -> Option<Range<usize>> {
    let mut at = 1;
    while at < tag.len() && !tag[at].is_ascii_whitespace() && tag[at] != b'>' && tag[at] != b'/' {
        at += 1;
    }
    loop {
        while at < tag.len() && tag[at].is_ascii_whitespace() {
            at += 1;
        }
        let start = at;
        while at < tag.len() && tag[at] != b'=' && !tag[at].is_ascii_whitespace() {
            if tag[at] == b'>' || tag[at] == b'/' {
                return None;
            }
            at += 1;
        }
        let key = &tag[start..at];
        while at < tag.len() && tag[at].is_ascii_whitespace() {
            at += 1;
        }
        if tag.get(at) != Some(&b'=') {
            return None;
        }
        at += 1;
        while at < tag.len() && tag[at].is_ascii_whitespace() {
            at += 1;
        }
        let quote = *tag.get(at)?;
        if quote != b'"' && quote != b'\'' {
            return None;
        }
        at += 1;
        while at < tag.len() && tag[at] != quote {
            at += 1;
        }
        if at >= tag.len() {
            return None;
        }
        at += 1;
        if key == name {
            return Some(start..at);
        }
    }
}

/// The value span of attribute `name` in one raw start tag, relative to the
/// tag.
pub fn attribute_value(tag: &[u8], name: &[u8]) -> Option<Range<usize>> {
    let mut at = 1;
    while at < tag.len() && !tag[at].is_ascii_whitespace() && tag[at] != b'>' && tag[at] != b'/' {
        at += 1;
    }
    loop {
        while at < tag.len() && tag[at].is_ascii_whitespace() {
            at += 1;
        }
        let start = at;
        while at < tag.len() && tag[at] != b'=' && !tag[at].is_ascii_whitespace() {
            if tag[at] == b'>' || tag[at] == b'/' {
                return None;
            }
            at += 1;
        }
        let key = &tag[start..at];
        while at < tag.len() && tag[at].is_ascii_whitespace() {
            at += 1;
        }
        if tag.get(at) != Some(&b'=') {
            return None;
        }
        at += 1;
        while at < tag.len() && tag[at].is_ascii_whitespace() {
            at += 1;
        }
        let quote = *tag.get(at)?;
        if quote != b'"' && quote != b'\'' {
            return None;
        }
        at += 1;
        let value = at;
        while at < tag.len() && tag[at] != quote {
            at += 1;
        }
        if at >= tag.len() {
            return None;
        }
        if key == name {
            return Some(value..at);
        }
        at += 1;
    }
}
