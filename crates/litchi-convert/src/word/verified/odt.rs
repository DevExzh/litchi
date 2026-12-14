//! The ODT paragraph, run and inline picture cases in word_contexts.py.
//! The owning XML part and parent are part of every rule.
use litchi_odf_common::namespace::*;
use litchi_odf_common::value::{LengthUnit, parse_color, parse_length};
use roxmltree::{Attribute, Node};

fn flat_or_packaged(n: Node<'_, '_>) -> bool {
    if n != n.document().root_element() {
        return false;
    }
    if n.has_tag_name((OFFICENS, "document-content")) {
        return true;
    }
    // Some consumers open flat XML as literal text without both markers.
    let xml = n.document().input_text();
    n.has_tag_name((OFFICENS, "document"))
        && xml.starts_with("<?xml ")
        && xml
            .get(n.range())
            .is_some_and(|s| s.starts_with("<office:document "))
        && n.attribute((OFFICENS, "mimetype")) == Some("application/vnd.oasis.opendocument.text")
}

fn layout_part(n: Node<'_, '_>) -> bool {
    n == n.document().root_element()
        && (n.has_tag_name((OFFICENS, "document-styles"))
            || (n.has_tag_name((OFFICENS, "document")) && flat_or_packaged(n)))
}

// The general converter tolerates a sign, whitespace and unit aliases.
// Check the original attribute against the ODF grammar before treating
// its converted value as evidence. Limit the spelling before constructing
// a parse error, and stay within the converter's decimal precision.
fn absolute(attribute: &str, value: &str) -> bool {
    // These three attributes use ODF nonNegativeLength, which excludes
    // even a minus on zero. Horizontal margins use the signed length type.
    if matches!(attribute, "margin" | "margin-top" | "margin-bottom") && value.starts_with('-') {
        return false;
    }
    const DIGITS: usize = 9;
    if value.len() > DIGITS + 4 || value.bytes().filter(u8::is_ascii_digit).count() > DIGITS {
        return false;
    }
    parse_length(value).is_ok_and(|length| {
        // Use the common representable range for Word page geometry.
        const TWIPS_PER_INCH: f64 = 1440.0;
        matches!(
            length.unit(),
            LengthUnit::Point | LengthUnit::Inch | LengthUnit::Centimeter | LengthUnit::Millimeter
        ) && length.to_inches().is_ok_and(|inches| {
            (0.0..=f64::from(u16::MAX)).contains(&(inches.value() * TWIPS_PER_INCH))
        })
    })
}

fn font_size(value: &str) -> bool {
    // Only whole-point sizes in the tested range. A leading plus is
    // accepted by Rust's unsigned parser, but is not an ODF length.
    value.strip_suffix("pt").is_some_and(|digits| {
        digits.len() <= 2
            && digits.bytes().all(|b| b.is_ascii_digit())
            && digits.parse::<u8>().is_ok_and(|v| (8..=24).contains(&v))
    })
}

fn family(value: &str) -> bool {
    let unquoted = value.strip_prefix('\'').and_then(|s| s.strip_suffix('\''));
    super::face(unquoted.unwrap_or(value))
}

pub(super) fn allowed(n: Node<'_, '_>, a: Option<Attribute<'_, '_>>, binary: bool) -> bool {
    let Some(parent) = n.parent_element() else {
        return false;
    };
    let tag = (
        n.tag_name().namespace().unwrap_or_default(),
        n.tag_name().name(),
    );
    let key = a.map(|v| (v.namespace().unwrap_or_default(), v.name()));
    let value = a.map(|v| v.value()).unwrap_or_default();
    let text = parent.has_tag_name((TEXTNS, "p"));
    match tag {
        (OFFICENS, "master-styles") => a.is_none() && layout_part(parent),
        (OFFICENS, "automatic-styles") if parent.has_tag_name((OFFICENS, "document-styles")) => {
            a.is_none()
                && layout_part(parent)
                && n.children()
                    .filter(Node::is_element)
                    .all(|c| c.has_tag_name((STYLENS, "page-layout")))
        },
        (OFFICENS, "body" | "automatic-styles" | "font-face-decls") => {
            a.is_none() && flat_or_packaged(parent)
        },
        (STYLENS, "master-page") => {
            parent.has_tag_name((OFFICENS, "master-styles"))
                && matches!(key, None | Some((STYLENS, "name" | "page-layout-name")))
        },
        (STYLENS, "page-layout") => {
            parent.has_tag_name((OFFICENS, "automatic-styles"))
                && parent.parent_element().is_some_and(layout_part)
                && matches!(key, None | Some((STYLENS, "name")))
        },
        (STYLENS, "page-layout-properties") if parent.has_tag_name((STYLENS, "page-layout")) => {
            match key {
                None => true,
                Some((
                    FONS,
                    name @ ("page-width" | "page-height" | "margin" | "margin-top"
                    | "margin-bottom" | "margin-left" | "margin-right"),
                )) => absolute(name, value),
                Some((STYLENS, "writing-mode")) => value == "lr-tb",
                _ => false,
            }
        },
        (OFFICENS, "text") => a.is_none() && parent.has_tag_name((OFFICENS, "body")),
        (TEXTNS, "p") => {
            (parent.has_tag_name((OFFICENS, "text"))
                || parent.has_tag_name((TEXTNS, "list-item"))
                || (!binary && parent.has_tag_name((TABLENS, "table-cell"))))
                && matches!(key, None | Some((TEXTNS, "style-name")))
        },
        (TEXTNS, "span") => text && matches!(key, None | Some((TEXTNS, "style-name"))),
        (TEXTNS, "line-break" | "tab") => text && a.is_none(),
        (STYLENS, "font-face") => {
            parent.has_tag_name((OFFICENS, "font-face-decls"))
                && match key {
                    None | Some((STYLENS, "name")) => true,
                    Some((SVGNS, "font-family")) => family(value),
                    _ => false,
                }
        },
        // The list samples use one level and an explicit hanging indent
        // with a matching tab. Omitted geometry has different defaults.
        (TEXTNS, "list-style") => {
            parent.has_tag_name((OFFICENS, "automatic-styles"))
                && matches!(key, None | Some((STYLENS, "name")))
        },
        (TEXTNS, "list") => {
            parent.has_tag_name((OFFICENS, "text"))
                && n.attribute((TEXTNS, "style-name")).is_some()
                && matches!(key, None | Some((TEXTNS, "style-name")))
        },
        (TEXTNS, "list-item") => {
            parent.has_tag_name((TEXTNS, "list"))
                && a.is_none()
                && n.children().filter(Node::is_element).count() == 1
        },
        (TEXTNS, "list-level-style-bullet" | "list-level-style-number") => {
            let number = n.has_tag_name((TEXTNS, "list-level-style-number"));
            parent.has_tag_name((TEXTNS, "list-style"))
                && n.attribute((TEXTNS, "level")) == Some("1")
                && n.children()
                    .any(|c| c.has_tag_name((STYLENS, "list-level-properties")))
                && (if number {
                    n.attribute((STYLENS, "num-format")) == Some("1")
                        && n.attribute((STYLENS, "num-suffix")) == Some(".")
                } else {
                    !binary && n.attribute((TEXTNS, "bullet-char")) == Some("•")
                })
                && matches!(
                    key,
                    None | Some(
                        (TEXTNS, "level" | "bullet-char") | (STYLENS, "num-format" | "num-suffix")
                    )
                )
        },
        (STYLENS, "list-level-properties") => {
            n.attribute((TEXTNS, "list-level-position-and-space-mode")) == Some("label-alignment")
                && n.children()
                    .any(|c| c.has_tag_name((STYLENS, "list-level-label-alignment")))
                && matches!(
                    key,
                    None | Some((TEXTNS, "list-level-position-and-space-mode"))
                )
        },
        (STYLENS, "list-level-label-alignment") => {
            parent.has_tag_name((STYLENS, "list-level-properties"))
                && n.attribute((TEXTNS, "label-followed-by")) == Some("listtab")
                && matches!(
                    n.attribute((TEXTNS, "list-tab-stop-position")),
                    Some("0.5in" | "36pt")
                )
                && matches!(n.attribute((FONS, "margin-left")), Some("0.5in" | "36pt"))
                && matches!(n.attribute((FONS, "text-indent")), Some("-0.5in" | "-36pt"))
                && matches!(
                    key,
                    None | Some(
                        (TEXTNS, "label-followed-by" | "list-tab-stop-position")
                            | (FONS, "margin-left" | "text-indent")
                    )
                )
        },
        (STYLENS, "style") => {
            // A style can have at most one set of each property kind.
            // Combining duplicates could establish a value that the
            // consumer never reads. Check once, on the element itself.
            if key.is_none()
                && ["text-properties", "paragraph-properties"]
                    .into_iter()
                    .any(|kind| {
                        n.children()
                            .filter(|c| c.has_tag_name((STYLENS, kind)))
                            .nth(1)
                            .is_some()
                    })
            {
                return false;
            }
            parent.has_tag_name((OFFICENS, "automatic-styles"))
                && matches!(n.attribute((STYLENS, "family")), Some("paragraph" | "text"))
                && (matches!(key, None | Some((STYLENS, "name" | "family")))
                    || (key == Some((STYLENS, "master-page-name"))
                        && n.attribute((STYLENS, "family")) == Some("paragraph")
                        && !value.is_empty()))
        },
        (STYLENS, "text-properties") if parent.has_tag_name((STYLENS, "style")) => match key {
            None => true,
            Some((STYLENS, "letter-kerning")) => {
                value == "true" && parent.attribute((STYLENS, "family")) == Some("paragraph")
            },
            Some((FONS, "language" | "country")) => {
                n.attribute((FONS, "language")) == Some("en")
                    && n.attribute((FONS, "country")) == Some("US")
            },
            Some((FONS, "font-style")) => matches!(value, "normal" | "italic"),
            Some((FONS, "font-weight")) => matches!(value, "normal" | "bold" | "400" | "700"),
            Some((FONS, "font-size")) => font_size(value),
            Some((FONS, "color")) => value.len() == 7 && parse_color(value).is_ok(),
            Some((STYLENS, "text-underline-style")) => matches!(value, "solid" | "none"),
            Some((FONS, "font-family")) => family(value),
            Some((STYLENS, "font-name")) => super::face(value),
            _ => false,
        },
        (STYLENS, "paragraph-properties") if parent.has_tag_name((STYLENS, "style")) => match key {
            None => true,
            Some((STYLENS, "writing-mode")) => value == "lr-tb",
            Some((FONS, "text-align")) => {
                matches!(value, "left" | "right" | "center" | "start" | "end")
            },
            Some((
                FONS,
                name @ ("margin-top" | "margin-bottom" | "margin-left" | "margin-right"
                | "text-indent"),
            )) => absolute(name, value),
            Some((FONS, "break-before")) => value == "page",
            Some((FONS, "widows" | "orphans")) => {
                matches!(value, "1" | "2")
                    && n.attribute((FONS, "widows")) == n.attribute((FONS, "orphans"))
            },
            _ => false,
        },
        (DRAWNS, "frame") => {
            text && n.attribute((TEXTNS, "anchor-type")) == Some("as-char")
                && ["width", "height"]
                    .iter()
                    .all(|&k| n.attribute((SVGNS, k)).is_some_and(|v| absolute(k, v)))
                && matches!(
                    key,
                    None | Some((TEXTNS, "anchor-type") | (SVGNS, "width" | "height"))
                )
        },
        (DRAWNS, "image") => {
            parent.has_tag_name((DRAWNS, "frame")) && matches!(key, None | Some((XLINKNS, "href")))
        },
        (OFFICENS, "binary-data") => a.is_none() && parent.has_tag_name((DRAWNS, "image")),
        (TABLENS, "table") => !binary && a.is_none() && parent.has_tag_name((OFFICENS, "text")),
        (TABLENS, "table-row" | "table-column") => {
            !binary && a.is_none() && parent.has_tag_name((TABLENS, "table"))
        },
        (TABLENS, "table-cell") => {
            !binary && a.is_none() && parent.has_tag_name((TABLENS, "table-row"))
        },
        _ => false,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn length_grammar_precedes_numeric_conversion() {
        for value in [
            "1.in",
            ".5in",
            "01.0000in",
            "-0in",
            "72pt",
            "2.54cm",
            "25.4mm",
        ] {
            assert!(absolute("margin-left", value), "{value}");
        }
        for name in ["margin", "margin-top", "margin-bottom"] {
            assert!(!absolute(name, "-0in"));
            assert!(absolute(name, "0in"));
        }
        for value in [
            "+1in",
            "+.5in",
            " 1in",
            "1in ",
            "1 in",
            "1e0in",
            "1IN",
            "in",
            ".in",
            "1",
            "-1in",
            "infpt",
            "NaNpt",
            "6pc",
            "96px",
            "1inch",
            "50%",
            "00000000000001in",
            "999999in",
            "1.0000000001in",
        ] {
            assert!(!absolute("margin-left", value), "{value}");
        }
        for value in [
            "+8pt", "+12pt", "12PT", "12pt ", "1e1pt", "12.pt", "12%", "0012pt",
        ] {
            assert!(!font_size(value), "{value}");
        }
        assert!(font_size("8pt") && font_size("24pt"));
        assert!(!family("'Arial") && !family("Arial'") && family("'Arial'"));
    }
}
