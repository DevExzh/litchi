//! Avoid loading untouched worksheets that have no formula inputs.

use crate::raw::namespace::is_spreadsheetml_name;
use litchi_ooxml_common::mce::process_ooxml;
use quick_xml::{events::Event, reader::NsReader};

pub(crate) fn candidate(mut xml: &[u8]) -> bool {
    while let Some(i) = memchr::memchr(b'f', xml) {
        let start = matches!(xml[..i].last(), Some(b'<' | b':'));
        xml = &xml[i + 1..];
        if start
            && xml
                .first()
                .is_some_and(|b| b.is_ascii_whitespace() || matches!(b, b'>' | b'/'))
        {
            return true;
        }
    }
    false
}

pub(crate) fn has_formula(xml: &[u8]) -> bool {
    use crate::raw::worksheet::encoding;
    let Ok(decoded) = encoding::utf8(xml) else {
        return false;
    };
    let xml = decoded.as_ref();
    if !candidate(xml) || encoding::unsupported(xml) || encoding::unreadable(xml) {
        return false;
    }
    let Ok(processed) = process_ooxml(xml) else {
        return false;
    };
    let mut reader = NsReader::from_reader(processed.as_ref());
    let path: [&[u8]; 5] = [b"worksheet", b"sheetData", b"row", b"c", b"f"];
    let mut depth = 0;
    loop {
        let Ok((ns, event)) = reader.read_resolved_event() else {
            return false;
        };
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                if is_spreadsheetml_name(&ns, tag.name(), path[depth]) {
                    if depth == path.len() - 1 {
                        // An unescaped string literal has no dependencies.
                        if matches!(event, Event::Start(_)) {
                            let tail = reader.get_ref();
                            if tail.first() == Some(&b'"')
                                && let Some(end) = memchr::memchr(b'<', tail)
                                && tail[end..].starts_with(b"</")
                                && end >= 2
                                && tail[end - 1] == b'"'
                                && memchr::memchr2(b'"', b'&', &tail[1..end - 1]).is_none()
                            {
                                reader.read_to_end(tag.name()).ok();
                                continue;
                            }
                        }
                        return true;
                    }
                    if matches!(event, Event::Start(_)) {
                        depth += 1;
                        continue;
                    }
                }
                if matches!(event, Event::Start(_)) && reader.read_to_end(tag.name()).is_err() {
                    return false;
                }
            },
            Event::End(_) if depth > 0 => depth -= 1,
            Event::Eof => return false,
            _ => {},
        }
    }
}

pub(super) enum Binding {
    Sheet,
    Name,
    Function,
}

// A copied formula often occurs down an entire column. Bind its inputs
// once and check the remaining occurrences against the same XML, allowing
// only row digits of ordinary local A1 operands to vary.
#[derive(Default)]
struct Pattern<'a> {
    pieces: Vec<&'a [u8]>,
    end: &'a [u8],
}

impl<'a> Pattern<'a> {
    fn bind(&mut self, raw: &'a [u8], stable: &dyn Fn(&str, Binding) -> bool) -> bool {
        // Only simple expressions are candidates. Shared/array formulas,
        // external books and ambiguous tokens use the worksheet reader.
        static ARGUMENT_FUNCTIONS: &[&str] = &[
            "LEN", "LEFT", "RIGHT", "MID", "TEXT", "INT", "INDEX", "MATCH", "COUNTIF",
        ];
        let mut range = false;
        let mut variable = 0..raw.len();
        let mut start = 0;
        let mut p = 0;
        while p < raw.len() {
            let at = p;
            let c = raw[p];
            p += 1;
            match c {
                b'"' => {
                    let Some(close) = memchr::memchr(b'"', &raw[p..]) else {
                        return false;
                    };
                    if raw[p..p + close].contains(&b'&') {
                        return false;
                    }
                    p += close + 1;
                },
                b'\'' => {
                    let Some(len) = memchr::memchr(b'\'', &raw[p..]) else {
                        return false;
                    };
                    let Ok(name) = std::str::from_utf8(&raw[p..p + len]) else {
                        return false;
                    };
                    p += len + 1;
                    if raw.get(p) != Some(&b'!')
                        || range
                        || name.contains(':')
                        || name.contains(['&', '[', ']', '\r'])
                        || !stable(name, Binding::Sheet)
                    {
                        return false;
                    }
                    p += 1;
                },
                b'&' => {
                    if raw[p..].starts_with(b"gt;") || raw[p..].starts_with(b"lt;") {
                        p += 3;
                    } else if raw[p..].starts_with(b"amp;") {
                        p += 4;
                    } else {
                        return false;
                    }
                },
                b'0'..=b'9'
                | b'+'
                | b'-'
                | b'*'
                | b'/'
                | b'^'
                | b'%'
                | b'.'
                | b'('
                | b')'
                | b','
                | b'='
                | b' '
                | b'>' => {},
                // A range with a computed endpoint needs the full binder.
                b':' if at > 0
                    && raw[at - 1].is_ascii_digit()
                    && raw
                        .get(p)
                        .is_some_and(|b| b.is_ascii_alphanumeric() || *b == b'$') =>
                {
                    range = true;
                },
                b'$' | b'A'..=b'Z' | b'a'..=b'z' => {
                    while p < raw.len()
                        && (raw[p].is_ascii_alphanumeric() || matches!(raw[p], b'$' | b'_' | b'.'))
                    {
                        p += 1;
                    }
                    let Ok(word) = std::str::from_utf8(&raw[at..p]) else {
                        return false;
                    };
                    if raw.get(p) == Some(&b'(') {
                        use litchi_core::sheet::shift::{self, Sensitivity};
                        if word == "SUMIF" && at == 0 && stable(word, Binding::Function) {
                            // The sum range may extend beyond its written end. Bind
                            // both local ranges exactly, varying only the criterion.
                            let Some(criterion) = sumif_criterion(&raw[p..]) else {
                                return false;
                            };
                            variable = p + criterion.start..p + criterion.end;
                        } else if ARGUMENT_FUNCTIONS.contains(&word) {
                            if !stable(word, Binding::Function) || raw[..at].ends_with(b":") {
                                return false;
                            }
                        } else if shift::sensitivity(word, true) != Sensitivity::Aggregate
                            && !matches!(word, "ROUND" | "IF" | "IFERROR" | "VLOOKUP" | "HLOOKUP")
                        {
                            return false;
                        }
                    } else if raw.get(p) == Some(&b'!') {
                        // A colon before a sheet qualifier can introduce a
                        // span, whose intermediate sheets matter too.
                        if range || !stable(word, Binding::Sheet) {
                            return false;
                        }
                        p += 1;
                    } else if !matches!(word, "TRUE" | "FALSE") {
                        if crate::Address::from_a1(word).is_ok() {
                            let mut first = p;
                            while first > at && raw[first - 1].is_ascii_digit() {
                                first -= 1;
                            }
                            if p - first <= 6
                                && first < p
                                && variable.contains(&first)
                                && raw[first - 1] != b'$'
                            {
                                self.pieces.push(&raw[start..first]);
                                start = p;
                            }
                        } else if at > 0 && raw[at - 1] == b'!' || !stable(word, Binding::Name) {
                            return false;
                        }
                    }
                },
                _ => return false,
            }
        }
        self.end = &raw[start..];
        true
    }

    fn skip<'b>(&self, mut text: &'b [u8]) -> Option<&'b [u8]> {
        for piece in &self.pieces {
            text = text.strip_prefix(*piece)?;
            let [b'1'..=b'9', rest @ ..] = text else {
                return None;
            };
            let n = rest.iter().take_while(|b| b.is_ascii_digit()).count();
            if n > 5 {
                return None;
            }
            text = &rest[n..];
        }
        text.strip_prefix(self.end)?.strip_prefix(b"</f>")
    }
}

fn sumif_criterion(args: &[u8]) -> Option<std::ops::Range<usize>> {
    let args = std::str::from_utf8(args)
        .ok()?
        .strip_suffix(')')?
        .strip_prefix('(')?;
    let (first, rest) = args.split_once(',')?;
    let (criterion, last) = rest.split_once(',')?;
    let a = crate::Rect::from_a1(first).ok()?;
    let b = crate::Rect::from_a1(last).ok()?;
    let start = first.len() + 2;
    (a.rows() == b.rows() && a.columns() == b.columns() && !criterion.contains(['!', ',']))
        .then_some(start..start + criterion.len())
}

pub(super) fn local_only(
    mut xml: &[u8],
    presence: &std::sync::OnceLock<bool>,
    stable: &dyn Fn(&str, Binding) -> bool,
) -> bool {
    let mut patterns = Vec::<Pattern<'_>>::new();
    while let Some(at) = memchr::memchr(b'f', xml) {
        match xml[..at].last() {
            Some(b'<') => {},
            Some(b':') => return false,
            _ => {
                xml = &xml[at + 1..];
                continue;
            },
        }
        let Some(text) = xml[at + 1..].strip_prefix(b">") else {
            return false;
        };
        if let Some(tail) = patterns.iter().find_map(|pattern| pattern.skip(text)) {
            xml = tail;
            continue;
        }
        // Stop early in heterogeneous worksheets and use the full binder.
        if patterns.len() == 8 {
            return false;
        }
        let Some(n) = memchr::memchr(b'<', text) else {
            return false;
        };
        let Some(tail) = text[n..].strip_prefix(b"</f>") else {
            return false;
        };
        let mut pattern = Pattern::default();
        if n == 0 || !pattern.bind(&text[..n], stable) {
            return false;
        }
        patterns.push(pattern);
        xml = tail;
    }
    if patterns.is_empty() {
        presence.get_or_init(|| false);
    }
    true
}

#[cfg(test)]
mod tests {
    fn local_only(xml: &[u8], presence: &std::sync::OnceLock<bool>) -> bool {
        super::local_only(xml, presence, &|_, _| false)
    }

    #[test]
    fn ordinary_local_formulas_skip_the_worksheet_reader() {
        for text in [
            "A1*B1",
            "SUM(A1:C1)",
            "ROUND(A1*B1,2)",
            r#"IF(B1&gt;0,VLOOKUP(A1,$E$1:$F$50,2,FALSE)*1.2,"none")"#,
        ] {
            let xml = format!(
                "<c><f>{text}</f></c><c><f>{}</f></c>",
                text.replace('1', "12")
            );
            assert!(local_only(xml.as_bytes(), &Default::default()), "{text}");
        }
    }

    #[test]
    fn alternating_copies_check_every_sheet_qualifier() {
        let mut xml = String::new();
        for n in 1..=50 {
            for f in [
                format!("LEN(A{n})&amp;TEXT(INT(B{n}),\"0\")"),
                format!("SUMIF($A$1:$A$50,A{n},$B$1:$B$50)"),
                format!("INDEX($F$1:$F$50,MATCH(B{n},$E$1:$E$50,0))"),
                format!("A{n}*'My Par'!$A$1"),
            ] {
                xml.push_str(&format!("<f>{f}</f>"));
            }
        }
        let independent = |s: &str| {
            super::local_only(s.as_bytes(), &Default::default(), &|name, binding| {
                matches!(binding, super::Binding::Function) || name == "My Par"
            })
        };
        assert!(independent(&xml));
        for last in [
            "'Notes'!A1",
            "'My Par:Notes'!A1",
            "SUMIF(A1:A3,B2,'My Par'!A1:A3)",
            "INDEX(A1:A3,1):B4",
            "B4:(INDEX(A1:A3,1))",
            "A1&amp;NOW()",
        ] {
            assert!(!independent(&format!("{xml}<f>{last}</f>")), "{last}");
        }
        assert!(!super::local_only(
            b"<f>TEXT(A1,\"0\")</f>",
            &Default::default(),
            &|_, _| false
        ));
    }

    #[test]
    fn a_mixed_sheet_or_unresolved_operand_needs_binding() {
        for text in [
            "UNKNOWN",
            "A11111111",
            "XFE1",
            "SUM(Other!A1:B2)",
            "SUM(Rate)",
            "SUM(A1:C3!A1)",
            "SUM(A1:C1)+RAND()",
            "SUM(Table1[Qty])",
            "NOW()",
            "RAND()",
            "INDIRECT(A1)",
            "OFFSET(A1,B1,2)",
            "SUM(A1:C1)+NOW()",
            "SUM(A1:C1)+A1_NAME",
        ] {
            let xml = format!("<c><f>SUM(A1:C1)</f></c><c><f>{text}</f></c>");
            assert!(!local_only(xml.as_bytes(), &Default::default()), "{text}");
        }
        for xml in ["<x:f>A1</x:f>", r#"<f t="shared" si="1"/>"#] {
            assert!(!local_only(xml.as_bytes(), &Default::default()));
        }
    }
}
