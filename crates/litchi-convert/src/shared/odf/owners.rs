//! XML ownership of values translated by the two readers. These rules describe
//! adapter inputs. A familiar attribute on another owner remains unaccounted for.

use crate::FileFormat;
use litchi_odf_common::namespace::*;
use roxmltree::{Attribute, Node};

pub(super) fn accepts(
    part: &str,
    format: FileFormat,
    node: Node<'_, '_>,
    a: Attribute<'_, '_>,
) -> bool {
    let owner = node.tag_name();
    let (ns, tag) = (owner.namespace(), owner.name());
    let key = (a.namespace(), a.name());
    if part == "settings.xml" {
        return format == FileFormat::Ods
            && ns == Some(CONFIGNS)
            && match key {
                (Some(CONFIGNS), "type") => tag == "config-item",
                (Some(CONFIGNS), "name") => matches!(
                    tag,
                    "config-item"
                        | "config-item-set"
                        | "config-item-map-named"
                        | "config-item-map-indexed"
                        | "config-item-map-entry"
                ),
                _ => false,
            };
    }
    if part == "meta.xml" {
        return false;
    }
    if part == "embedded content.xml" {
        return match (ns, tag) {
            (Some(CHARTNS), "chart") => key == (Some(CHARTNS), "class"),
            (Some(CHARTNS), "categories") => key == (Some(TABLENS), "cell-range-address"),
            (Some(CHARTNS), "series") => matches!(
                key,
                (
                    Some(CHARTNS),
                    "label-cell-address" | "values-cell-range-address"
                )
            ),
            (Some(TABLENS), "table") => key == (Some(TABLENS), "name"),
            (Some(TABLENS), "table-cell") => key == (Some(OFFICENS), "value"),
            (Some(TEXTNS), "s") => key == (Some(TEXTNS), "c"),
            _ => false,
        };
    }
    let content = part == "content.xml";
    let sheet = format == FileFormat::Ods;
    match (ns, tag) {
        (Some(OFFICENS), "spreadsheet") => {
            sheet && content && key == (Some(TABLENS), "structure-protected")
        },
        (Some(OFFICENS), "annotation") => {
            !sheet && content && matches!(key, (Some(SVGNS), "x" | "y"))
        },
        (Some(TABLENS), _) => (!sheet || content) && table(tag, key, sheet),
        (Some(CALCEXTNS), "conditional-format") => {
            sheet && content && key == (Some(CALCEXTNS), "target-range-address")
        },
        (Some(CALCEXTNS), "condition") => {
            sheet && content && matches!(key, (Some(CALCEXTNS), "apply-style-name" | "value"))
        },
        (Some(NUMBERNS), _) => sheet && number(tag, key),
        (Some(STYLENS), _) => style(tag, key, part, sheet),
        (Some(TEXTNS), _) => match tag {
            "p" | "h" | "list" => !sheet && key == (Some(TEXTNS), "style-name"),
            "s" => key == (Some(TEXTNS), "c"),
            "span" => key == (Some(TEXTNS), "style-name"),
            "a" => matches!(key, (Some(XLINKNS), "href") | (Some(TEXTNS), "style-name")),
            "list-style" => !sheet && key == (Some(STYLENS), "name"),
            "list-level-style-bullet" => {
                !sheet && matches!(key, (Some(TEXTNS), "level" | "bullet-char"))
            },
            "list-level-style-number" => {
                !sheet
                    && matches!(
                        key,
                        (Some(TEXTNS), "level" | "start-value")
                            | (Some(STYLENS), "num-format" | "num-suffix")
                    )
            },
            _ => false,
        },
        (Some(DRAWNS), _) => !sheet && drawing(tag, key, content),
        (Some(PRESENTATIONNS), "notes") => {
            !sheet && part == "styles.xml" && key == (Some(STYLENS), "page-layout-name")
        },
        (Some(PRESENTATIONNS), "placeholder") => {
            !sheet
                && matches!(
                    key,
                    (Some(PRESENTATIONNS), "object")
                        | (Some(SVGNS), "x" | "y" | "width" | "height")
                )
        },
        (Some(PRESENTATIONNS), "show") => {
            !sheet && content && matches!(key, (Some(PRESENTATIONNS), "name" | "pages"))
        },
        (Some(PRESENTATIONNS), "date-time-decl" | "header-decl" | "footer-decl") => {
            !sheet && content && key == (Some(PRESENTATIONNS), "name")
        },
        (Some(ANIMNS), _) => {
            !sheet
                && content
                && match tag {
                    "par" | "seq" => matches!(
                        key,
                        (
                            Some(PRESENTATIONNS),
                            "node-type" | "preset-class" | "preset-id"
                        ) | (Some(SMILNS), "begin" | "fill")
                    ),
                    "set" => matches!(
                        key,
                        (
                            Some(SMILNS),
                            "targetElement" | "attributeName" | "to" | "begin" | "dur" | "fill"
                        )
                    ),
                    "transitionFilter" => matches!(
                        key,
                        (
                            Some(SMILNS),
                            "targetElement" | "type" | "subtype" | "mode" | "direction" | "dur"
                        )
                    ),
                    _ => false,
                }
        },
        _ => false,
    }
}

type Key<'a> = (Option<&'a str>, &'a str);

fn table(tag: &str, key: Key<'_>, sheet: bool) -> bool {
    match tag {
        "table" => {
            sheet
                && matches!(
                    key,
                    (
                        Some(TABLENS),
                        "name" | "protected" | "style-name" | "print" | "print-ranges"
                    )
                )
        },
        "table-column" | "table-row" => match key {
            (Some(TABLENS), "style-name") => true,
            (Some(TABLENS), "number-rows-repeated") => tag == "table-row",
            (Some(TABLENS), "number-columns-repeated") => tag == "table-column",
            (Some(TABLENS), "visibility" | "default-cell-style-name") => sheet,
            _ => false,
        },
        "table-column-group" | "table-row-group" => sheet && key == (Some(TABLENS), "display"),
        "table-cell" => match key {
            (
                Some(TABLENS),
                "style-name"
                | "number-columns-repeated"
                | "number-rows-spanned"
                | "number-columns-spanned",
            )
            | (Some(OFFICENS), "value-type") => true,
            (
                Some(OFFICENS),
                "value" | "string-value" | "date-value" | "time-value" | "boolean-value",
            )
            | (Some(CALCEXTNS), "value-type")
            | (
                Some(TABLENS),
                "formula" | "number-matrix-columns-spanned" | "number-matrix-rows-spanned",
            ) => sheet,
            _ => false,
        },
        "covered-table-cell" => {
            key == (Some(TABLENS), "number-columns-repeated")
                || (!sheet && key == (Some(TABLENS), "style-name"))
        },
        "calculation-settings" => {
            sheet
                && matches!(
                    key,
                    (
                        Some(TABLENS),
                        "case-sensitive"
                            | "use-regular-expressions"
                            | "use-wildcards"
                            | "search-criteria-must-apply-to-whole-cell"
                    )
                )
        },
        "null-date" => sheet && key == (Some(TABLENS), "date-value"),
        "iteration" => sheet && key == (Some(TABLENS), "status"),
        "named-range" | "named-expression" => {
            sheet
                && match key {
                    (Some(TABLENS), "name" | "base-cell-address") => true,
                    (Some(TABLENS), "cell-range-address") => tag == "named-range",
                    (Some(TABLENS), "expression") => tag == "named-expression",
                    _ => false,
                }
        },
        _ => false,
    }
}

fn number(tag: &str, key: Key<'_>) -> bool {
    match key {
        (Some(STYLENS), "name") => matches!(
            tag,
            "number-style"
                | "date-style"
                | "time-style"
                | "percentage-style"
                | "currency-style"
                | "text-style"
                | "boolean-style"
        ),
        (Some(NUMBERNS), "decimal-places") => {
            matches!(tag, "number" | "scientific-number" | "seconds")
        },
        (Some(NUMBERNS), "grouping" | "min-integer-digits" | "min-decimal-places") => {
            matches!(tag, "number" | "scientific-number")
        },
        (Some(NUMBERNS), "forced-exponent-sign" | "min-exponent-digits") => {
            tag == "scientific-number"
        },
        (Some(NUMBERNS), "style") => matches!(
            tag,
            "day" | "month" | "year" | "day-of-week" | "hours" | "minutes" | "seconds"
        ),
        (Some(NUMBERNS), "textual") => tag == "month",
        (Some(NUMBERNS), "truncate-on-overflow") => tag == "time-style",
        _ => false,
    }
}

fn style(tag: &str, key: Key<'_>, part: &str, sheet: bool) -> bool {
    match tag {
        "style" if sheet && key == (Some(STYLENS), "master-page-name") => part == "content.xml",
        "style" => matches!(
            key,
            (
                Some(STYLENS),
                "name" | "family" | "parent-style-name" | "data-style-name" | "display-name"
            )
        ),
        "default-style" => key == (Some(STYLENS), "family"),
        "font-face" => matches!(key, (Some(STYLENS), "name") | (Some(SVGNS), "font-family")),
        "table-cell-properties" => match key {
            (
                Some(FONS),
                "border" | "border-top" | "border-bottom" | "border-left" | "border-right"
                | "background-color",
            ) => true,
            (Some(FONS), "wrap-option")
            | (
                Some(STYLENS),
                "cell-protect" | "rotation-angle" | "vertical-align" | "shrink-to-fit"
                | "direction",
            ) => sheet,
            _ => false,
        },
        "table-column-properties" => key == (Some(STYLENS), "column-width"),
        "table-row-properties" => key == (Some(STYLENS), "row-height"),
        "table-properties" => sheet && key == (Some(TABLENS), "display"),
        "map" => sheet && matches!(key, (Some(STYLENS), "condition" | "apply-style-name")),
        "text-properties" => matches!(
            key,
            (
                Some(FONS),
                "font-family" | "font-size" | "font-weight" | "font-style" | "color"
            ) | (
                Some(STYLENS),
                "font-name"
                    | "font-name-asian"
                    | "font-name-complex"
                    | "font-family-asian"
                    | "font-family-complex"
                    | "text-position"
                    | "text-underline-style"
                    | "text-underline-type"
                    | "text-line-through-style"
            )
        ),
        "paragraph-properties" => matches!(
            key,
            (
                Some(FONS),
                "text-align"
                    | "line-height"
                    | "margin-top"
                    | "margin-bottom"
                    | "margin-left"
                    | "text-indent"
            ) | (Some(STYLENS), "writing-mode")
        ),
        "list-level-properties" => {
            !sheet && matches!(key, (Some(TEXTNS), "space-before" | "min-label-width"))
        },
        "list-level-label-alignment" => {
            !sheet && matches!(key, (Some(FONS), "margin-left" | "text-indent"))
        },
        "master-page" if sheet => {
            part == "styles.xml" && matches!(key, (Some(STYLENS), "name" | "page-layout-name"))
        },
        "page-layout" if sheet => part == "styles.xml" && key == (Some(STYLENS), "name"),
        "page-layout-properties" if sheet => {
            part == "styles.xml"
                && matches!(key, (Some(FONS), "page-width" | "page-height" | "margin"))
        },
        "master-page" => {
            !sheet
                && part == "styles.xml"
                && matches!(
                    key,
                    (Some(STYLENS), "name" | "page-layout-name") | (Some(DRAWNS), "style-name")
                )
        },
        "page-layout" | "presentation-page-layout" => {
            !sheet && matches!(key, (Some(STYLENS), "name" | "display-name"))
        },
        "page-layout-properties" => {
            !sheet && matches!(key, (Some(FONS), "page-width" | "page-height"))
        },
        "graphic-properties" | "drawing-page-properties" if !sheet => match key {
            (
                Some(DRAWNS),
                "fill" | "fill-color" | "fill-image-name" | "fill-gradient-name" | "opacity",
            ) => true,
            (Some(DRAWNS), "stroke" | "textarea-vertical-align")
            | (
                Some(FONS),
                "wrap-option" | "padding" | "padding-left" | "padding-right" | "padding-top"
                | "padding-bottom",
            )
            | (Some(SVGNS), "stroke-color" | "stroke-width") => tag == "graphic-properties",
            (
                Some(PRESENTATIONNS),
                "display-date-time"
                | "display-page-number"
                | "display-header"
                | "display-footer"
                | "background-objects-visible"
                | "visibility"
                | "duration"
                | "transition-type"
                | "transition-speed"
                | "transition-style",
            )
            | (Some(SMILNS), "type" | "subtype" | "direction") => tag == "drawing-page-properties",
            _ => false,
        },
        _ => false,
    }
}

fn drawing(tag: &str, key: Key<'_>, content: bool) -> bool {
    match tag {
        "page" => {
            content
                && matches!(
                    key,
                    (Some(DRAWNS), "name" | "style-name" | "master-page-name")
                        | (
                            Some(PRESENTATIONNS),
                            "presentation-page-layout-name"
                                | "visibility"
                                | "use-header-name"
                                | "use-footer-name"
                                | "use-date-time-name"
                        )
                )
        },
        "a" | "image" | "object" | "object-ole" => key == (Some(XLINKNS), "href"),
        "gradient" => matches!(
            key,
            (
                Some(DRAWNS),
                "name" | "angle" | "style" | "start-color" | "end-color"
            )
        ),
        "fill-image" => matches!(key, (Some(DRAWNS), "name") | (Some(XLINKNS), "href")),
        "layer" => matches!(key, (Some(DRAWNS), "name" | "display")),
        "enhanced-geometry" => matches!(
            key,
            (
                Some(DRAWNS),
                "type" | "modifiers" | "enhanced-path" | "mirror-horizontal" | "mirror-vertical"
            ) | (Some(SVGNS), "viewBox")
        ),
        "g" | "rect" | "ellipse" | "circle" | "custom-shape" | "polygon" | "polyline" | "path"
        | "caption" | "line" | "connector" | "frame" | "page-thumbnail" => match key {
            (
                Some(DRAWNS),
                "id" | "name" | "display" | "layer" | "style-name" | "z-index" | "transform",
            )
            | (Some(XMLNS), "id")
            | (Some(PRESENTATIONNS), "style-name" | "class") => true,
            (Some(DRAWNS), "type") => tag == "connector",
            (Some(DRAWNS), "kind") => matches!(tag, "circle" | "ellipse"),
            (Some(DRAWNS), "corner-radius") => tag == "rect",
            (Some(SVGNS), "x" | "y" | "width" | "height") => {
                !matches!(tag, "g" | "line" | "connector")
            },
            (Some(SVGNS), "x1" | "x2" | "y1" | "y2") => matches!(tag, "line" | "connector"),
            (Some(SVGNS), "cx" | "cy") => matches!(tag, "circle" | "ellipse"),
            (Some(SVGNS), "r") => tag == "circle",
            (Some(SVGNS), "rx" | "ry") => tag == "ellipse",
            _ => false,
        },
        _ => false,
    }
}
