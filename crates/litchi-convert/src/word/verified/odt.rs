//! The ODT paragraph, run and inline picture cases in word_contexts.py.
//! The owning XML part and parent are part of every rule.
use litchi_odf_common::namespace::*;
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

fn absolute(value: &str) -> bool {
    ["pt", "in", "cm", "mm"].iter().any(|unit| {
        value
            .strip_suffix(unit)
            .and_then(|v| v.parse::<f64>().ok())
            .is_some_and(|v| v.is_finite() && v >= 0.0)
    })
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
                    "page-width" | "page-height" | "margin" | "margin-top" | "margin-bottom"
                    | "margin-left" | "margin-right",
                )) => absolute(value),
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
                && matches!(key, None | Some((STYLENS, "name") | (SVGNS, "font-family")))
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
            Some((FONS, "font-size")) => value
                .strip_suffix("pt")
                .and_then(|v| v.parse::<u8>().ok())
                .is_some_and(|v| (8..=24).contains(&v)),
            Some((FONS, "color")) => value.len() == 7 && value.starts_with('#'),
            Some((STYLENS, "text-underline-style")) => matches!(value, "solid" | "none"),
            Some((FONS, "font-family") | (STYLENS, "font-name")) => {
                super::face(value.trim_matches('\''))
            },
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
                "margin-top" | "margin-bottom" | "margin-left" | "margin-right" | "text-indent",
            )) => absolute(value),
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
                    .all(|&k| n.attribute((SVGNS, k)).is_some_and(absolute))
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
