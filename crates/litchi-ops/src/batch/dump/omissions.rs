//! Name each kind of worksheet content that a dump leaves out, once per sheet.

use super::{Code, Error, FileFormat, Out};
use litchi_sheet::content::Content;

fn push(out: &mut Out, what: &str, path: &str) {
    let prefix = if out.format == FileFormat::Xlsb && what == "conditional formatting" {
        "XLSB "
    } else {
        ""
    };
    out.warnings.push(Error::new(
        Code::UnsupportedElement,
        format!("dump skipped {prefix}{what} on {path}"),
    ));
}

/// Warn when a merged range of an XLSX worksheet is not in `written`, the
/// items of its rows and cells. A blank first cell has no item.
#[cfg(feature = "xlsx")]
pub(super) fn merges(
    warnings: &mut Vec<Error>,
    written: &[super::BatchItem<'_>],
    stored: usize,
    index: usize,
) {
    if stored == 0 {
        return;
    }
    let ranges: std::collections::HashSet<_> = written
        .iter()
        .filter_map(|item| {
            item.props
                .as_ref()?
                .get(crate::Key::wire("merge"))?
                .as_text()
        })
        .collect();
    if ranges.len() < stored {
        warnings.push(Error::new(
            Code::UnsupportedElement,
            format!("dump skipped merged cells on /sheet[{index}]"),
        ));
    }
}

/// Warn about the kinds in `content` that a dump of this format leaves out.
pub(super) fn warn(out: &mut Out, path: &str, content: &Content) {
    let (xls, xlsb) = (
        out.format == FileFormat::Xls,
        out.format == FileFormat::Xlsb,
    );
    if xlsb && (content.page || content.breaks || content.protection || content.view) {
        out.warnings.push(Error::new(
            Code::UnsupportedProperty,
            format!("dump skipped XLSB worksheet setup on {path}"),
        ));
    }
    for (present, what) in [
        (content.panes, "frozen or split panes"),
        (content.view && !xls && !xlsb, "view settings"),
        (content.merges && !xls, "merged cells"),
        (content.notes, "notes"),
        (content.threads, "threaded comments"),
        (content.conditional_formatting, "conditional formatting"),
        (content.validation, "data validation"),
        (
            content.hyperlinks && out.format != FileFormat::Xlsx,
            "hyperlinks",
        ),
        (content.protection && !xls && !xlsb, "protection"),
        (content.page && !xls && !xlsb, "page settings"),
        (content.breaks && !xlsb, "page breaks"),
        (content.shapes, "drawing shapes"),
    ] {
        if present {
            push(out, what, path);
        }
    }
}

/// Warn about the sheets of an XLS workbook. `settings` are the properties
/// the dump writes per sheet path: a frozen pane is among them, a split one
/// is not.
#[cfg(feature = "xls")]
pub(super) fn xls(
    out: &mut Out,
    book: &crate::format::xls::Xls,
    sheets: usize,
    settings: &[(String, crate::Props<'static>)],
) {
    let Ok(reader) = book.owner().sheet_feature_reader() else {
        return;
    };
    for sheet in 0..sheets {
        let mut content = reader.content(sheet);
        if content == Content::default() {
            continue;
        }
        let path = format!("/sheet[{}]", sheet + 1);
        content.panes &= !settings
            .iter()
            .any(|(at, props)| *at == path && props.get(crate::Key::wire("freeze")).is_some());
        warn(out, &path, &content);
    }
}

/// Warn about the names a user defined in an XLS workbook. The dump writes
/// print areas and titles as sheet properties.
#[cfg(feature = "xls")]
pub(super) fn xls_names(out: &mut Out, book: &crate::format::xls::Xls) {
    if let Ok(reader) = book.owner().reader_ref() {
        let user = |name: &&litchi_xls::DefinedName| {
            matches!(name.kind, litchi_xls::DefinedNameKind::User)
        };
        let all = reader.defined_names().iter().filter(user);
        names(out, &mut all.map(|name| name.name.as_str()));
    }
}

/// Warn about defined names, print areas and print titles, which belong to
/// the workbook. Names that start with `_xl` are Excel's own, and the dump
/// writes the filter that `_FilterDatabase` belongs to.
pub(super) fn names(out: &mut Out, names: &mut dyn Iterator<Item = &str>) {
    let (mut user, mut area, mut titles) = (false, false, false);
    for name in names {
        // XLSB stores its built-in names without the prefix.
        let plain = name.strip_prefix("_xlnm.").unwrap_or(name);
        if plain.eq_ignore_ascii_case("Print_Area") {
            area = true;
        } else if plain.eq_ignore_ascii_case("Print_Titles") {
            titles = true;
        } else if !plain.eq_ignore_ascii_case("_FilterDatabase") {
            user |= !name.starts_with("_xl");
        }
    }
    for (present, what) in [
        (user, "defined names"),
        (area, "print areas"),
        (titles, "print titles"),
    ] {
        if present {
            push(out, what, "/");
        }
    }
}
