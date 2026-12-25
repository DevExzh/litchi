//! The tags of a timing fragment, without a full XML reader. The slide's own
//! reader has admitted the markup; this one only finds where each tag starts
//! and ends, and refuses what it cannot place.
use super::index::{Issue, Plan};
use std::ops::Range;

pub(super) enum Kind {
    Start,
    Empty,
    End,
}

/// One tag: its bytes from `<` to `>`, and its qualified name.
pub(super) struct Markup<'a> {
    pub(super) kind: Kind,
    pub(super) name: &'a [u8],
    pub(super) range: Range<usize>,
}

/// The first tag of `xml` at or after `at`. Comments, character data
/// sections and processing instructions are passed over.
pub(super) fn next(xml: &[u8], mut at: usize) -> Plan<Option<Markup<'_>>> {
    loop {
        // Most tags follow the one before at once.
        let lo = match xml.get(at) {
            Some(b'<') => at,
            Some(_) => match memchr::memchr(b'<', &xml[at..]) {
                Some(found) => at + found,
                None => return Ok(None),
            },
            None => return Ok(None),
        };
        let rest = &xml[lo + 1..];
        let (skip, end): (usize, &[u8]) = match rest.first() {
            Some(b'/') => {
                let close = memchr::memchr(b'>', rest).ok_or(Issue::Structure)?;
                return Ok(Some(Markup {
                    kind: Kind::End,
                    name: rest[1..close].trim_ascii_end(),
                    range: lo..lo + close + 2,
                }));
            },
            Some(b'?') => (1, b"?>"),
            _ if rest.starts_with(b"!--") => (3, b"-->"),
            _ if rest.starts_with(b"![CDATA[") => (8, b"]]>"),
            _ => return start(xml, lo).map(Some),
        };
        let end_at = memchr::memmem::find(&rest[skip..], end).ok_or(Issue::Structure)?;
        at = lo + 1 + skip + end_at + end.len();
    }
}

/// The start tag or empty element at `lo`, past its quoted values.
fn start(xml: &[u8], lo: usize) -> Plan<Markup<'_>> {
    let length = xml[lo + 1..]
        .iter()
        .position(|b| *b <= b' ' || matches!(b, b'/' | b'>'))
        .ok_or(Issue::Structure)?;
    let name = &xml[lo + 1..lo + 1 + length];
    if name.is_empty() || name[0] == b'!' {
        return Err(Issue::Structure);
    }
    let mut at = lo + 1 + length;
    loop {
        let found = memchr::memchr3(b'>', b'"', b'\'', &xml[at..]);
        let mark = at + found.ok_or(Issue::Structure)?;
        if xml[mark] == b'>' {
            let empty = xml[mark - 1] == b'/';
            return Ok(Markup {
                kind: if empty { Kind::Empty } else { Kind::Start },
                name,
                range: lo..mark + 1,
            });
        }
        let quoted = memchr::memchr(xml[mark], &xml[mark + 1..]).ok_or(Issue::Structure)?;
        at = mark + quoted + 2;
    }
}

/// The values of the attributes `names` of the start tag `tag`, in one walk.
/// Of a repeated attribute the first counts, and markup that is no attribute
/// ends the walk.
pub(super) fn values<'a, const N: usize>(
    tag: &'a [u8],
    names: [&[u8]; N],
) -> [Option<&'a [u8]>; N] {
    let mut found = [None; N];
    let space = |b: &u8| matches!(b, b' ' | b'\t' | b'\r' | b'\n');
    let Some(mut at) = tag.iter().position(space) else {
        return found;
    };
    while let Some(start) = tag[at..].iter().position(|b| !space(b)) {
        let key = at + start;
        let Some(length) = memchr::memchr(b'=', &tag[key..]) else {
            break;
        };
        let equals = key + length;
        let Some(gap) = tag[equals + 1..].iter().position(|b| !space(b)) else {
            break;
        };
        let value = equals + 2 + gap;
        let quote = tag[value - 1];
        if !matches!(quote, b'"' | b'\'') {
            break;
        }
        let Some(size) = memchr::memchr(quote, &tag[value..]) else {
            break;
        };
        let name = tag[key..equals].trim_ascii_end();
        for (slot, wanted) in found.iter_mut().zip(names) {
            if slot.is_none() && name == wanted {
                *slot = Some(&tag[value..value + size]);
            }
        }
        at = value + size + 1;
    }
    found
}

#[cfg(test)]
mod tests {
    use super::super::index::Index;
    use super::values;

    #[test]
    fn values_are_found_in_one_walk() {
        let tag = br#"<p:cTn id = "7"	x:id="8" a='"id="9"' nodeType='mainSeq' id="6"/>"#;
        let found = values(tag, [b"nodeType", b"id", b"none", b"a"]);
        let wanted = [Some(&b"mainSeq"[..]), Some(b"7"), None, Some(b"\"id=\"9\"")];
        assert_eq!(found, wanted);
        for tag in [
            "<p:cTn>",
            "<p:cTn/>",
            "<p:cTn />",
            "<p:cTn id>",
            "<p:cTn id=7>",
        ] {
            assert_eq!(values(tag.as_bytes(), [b"id"]), [None], "{tag}");
        }
    }

    #[test]
    fn tags_are_placed_past_quotes_comments_and_data() {
        let xml = br#"<p:timing a='>"' ><!-- <p:x> --><?x <p:y>?><p:tnLst><![CDATA[</p:z>]]>text</p:tnLst ><p:bldLst b="/>"/></p:timing>"#;
        let index = Index::read(xml).ok().unwrap();
        let names: Vec<_> = index.tags[1..].iter().map(|tag| tag.name).collect();
        assert_eq!(names, [&b"p:timing"[..], b"p:tnLst", b"p:bldLst"]);
        let list = index.tags[2];
        assert_eq!(&xml[list.body()], b"<![CDATA[</p:z>]]>text");
        assert_eq!(&xml[index.tags[3].range()], br#"<p:bldLst b="/>"/>"#);
        assert_eq!(index.tags[1].range(), 0..xml.len());
    }

    #[test]
    fn markup_that_does_not_nest_is_refused() {
        for xml in [
            "<p:timing>",
            "<p:timing></p:timin>",
            "<p:timing></p:timing></p:timing>",
            "<p:timing><p:a></p:timing></p:a>",
            "<p:timing a=\"></p:timing>",
            "<p:timing><!-- </p:timing>",
            "<p:timing><!DOCTYPE x></p:timing>",
            "<p:timing>< a></p:timing>",
            "<p:timing",
            "text",
        ] {
            assert!(Index::read(xml.as_bytes()).is_err(), "{xml}");
        }
    }
}
