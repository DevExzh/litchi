//! External worksheet range references in DConFile ([MS-XLS] 2.5.69 and 2.5.277).

use std::fmt::Write as _;

use super::{Mapped, unsupported};

pub(super) fn range_source(encoded: &str) -> Mapped<(String, &str)> {
    let (target, sheet) = source(encoded)?;
    Ok((
        target,
        sheet.ok_or_else(|| unsupported("external PivotCache range has no worksheet name"))?,
    ))
}

pub(super) fn source(encoded: &str) -> Mapped<(String, Option<&str>)> {
    let bad = || unsupported("invalid external PivotCache workbook or sheet path");
    let encoded = encoded.strip_prefix('\u{1}').ok_or_else(bad)?;
    let (path, sheet) = if let Some((book, tail)) = encoded.rsplit_once(']') {
        let (prefix, file) = book.rsplit_once('[').ok_or_else(bad)?;
        if file.is_empty()
            || tail.encode_utf16().count() > 31
            || tail
                .chars()
                .any(|c| c.is_control() || "[]:*?/\\".contains(c))
        {
            return Err(bad());
        }
        (
            format!("{prefix}{file}"),
            (!tail.is_empty()).then_some(tail),
        )
    } else {
        if encoded.is_empty() || encoded.contains('[') {
            return Err(bad());
        }
        (encoded.to_owned(), None)
    };
    let mut root = String::new();
    let mut rest = path.as_str();
    let mut protocol = false;
    if let Some(drive_path) = rest.strip_prefix('\u{1}') {
        let mut chars = drive_path.chars();
        match chars.next() {
            Some('@') => root.push_str("file://"),
            Some(drive) if drive.is_ascii_alphabetic() => {
                let _ = write!(root, "file:///{drive}:/");
            },
            _ => return Err(bad()),
        }
        rest = chars.as_str();
    } else if let Some(tail) = rest.strip_prefix('\u{2}') {
        root.push('/');
        rest = tail;
    } else if let Some(url) = rest.strip_prefix('\u{5}') {
        let mut chars = url.chars();
        let count = chars.next().ok_or_else(bad)? as usize;
        // The length includes the brackets and sheet name of the transfer path.
        if count != encoded.chars().skip(2).map(char::len_utf16).sum::<usize>() {
            return Err(bad());
        }
        rest = chars.as_str();
        if !["http://", "https://", "ftp://"].iter().any(|scheme| {
            rest.get(..scheme.len())
                .is_some_and(|s| s.eq_ignore_ascii_case(scheme))
        }) {
            return Err(bad());
        }
        protocol = true;
    } else if rest.starts_with(['\u{6}', '\u{7}', '\u{8}']) {
        return Err(unsupported(
            "external PivotCache path depends on an Excel installation directory",
        ));
    }
    let mut bytes = rest.as_bytes().iter().copied().peekable();
    while let Some(b) = bytes.next() {
        match b {
            3 | b'\\' => root.push('/'),
            4 => root.push_str("../"),
            0..=31 | 127 => return Err(bad()),
            b if b.is_ascii_alphanumeric()
                || b"-._~/".contains(&b)
                || (protocol && b":?#@!$&'()*+,;=".contains(&b)) =>
            {
                root.push(char::from(b))
            },
            b'%' if protocol => {
                let a = bytes.next().filter(u8::is_ascii_hexdigit).ok_or_else(bad)?;
                let b = bytes.next().filter(u8::is_ascii_hexdigit).ok_or_else(bad)?;
                root.extend(['%', char::from(a), char::from(b)]);
            },
            b => {
                let _ = write!(root, "%{b:02X}");
            },
        }
    }
    Ok((root, sheet))
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn virtual_path_keeps_volume_sheet_and_uri_escaping() {
        for (path, target) in [
            (
                "\u{1}\u{1}CMy Files\u{3}[#ré.xls]Data",
                "file:///C:/My%20Files/%23r%C3%A9.xls",
            ),
            (
                "\u{1}\u{1}@[server\u{3}share\u{3}data.xls]Data",
                "file://server/share/data.xls",
            ),
            ("\u{1}\u{2}folder\u{3}[data.xls]Data", "/folder/data.xls"),
            ("\u{1}\u{4}[a%25.xls]Data", "../a%2525.xls"),
        ] {
            assert_eq!(range_source(path).unwrap(), (target.to_owned(), "Data"));
        }
        let url = "https://host/p/[Book.xls?key=1]Data";
        let encoded = format!(
            "\u{1}\u{5}{}{url}",
            char::from_u32(url.len() as u32).unwrap()
        );
        assert_eq!(
            range_source(&encoded).unwrap().0,
            "https://host/p/Book.xls?key=1"
        );
        assert!(range_source("\u{1}\u{8}[Book.xls]Data").is_err());
        assert_eq!(
            source("\u{1}[List.xls]").unwrap(),
            ("List.xls".into(), None)
        );
        assert_eq!(source("\u{1}List.xls").unwrap(), ("List.xls".into(), None));
    }
}
