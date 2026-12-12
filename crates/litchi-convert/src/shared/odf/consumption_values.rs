//! Value domains for attributes actually read by the adapters. Looking up a
//! switch does not consume an unrecognised setting. Open-ended strings below
//! are copied into the model or parsed by a handler with its own loss path.
use super::units::parse_length;
use litchi_odf_common::namespace::*;
use roxmltree::Attribute;

pub(super) fn mapped(n: roxmltree::Node<'_, '_>, a: Attribute<'_, '_>) -> bool {
    let v = a.value();
    let flag = matches!(v, "true" | "false");
    let length = || parse_length(v).and_then(|l| l.emu()).is_some();
    let color =
        || v.len() == 7 && v.starts_with('#') && v[1..].bytes().all(|b| b.is_ascii_hexdigit());
    match (a.namespace(), a.name()) {
        (
            Some(OFFICENS),
            "value-type" | "value" | "date-value" | "time-value" | "boolean-value" | "string-value",
        ) => true,
        (Some(CHARTNS), "class" | "label-cell-address" | "values-cell-range-address") => true,
        (Some(CALCEXTNS), "value-type" | "value" | "apply-style-name" | "target-range-address") => {
            true
        },
        (
            Some(TABLENS),
            "name"
            | "style-name"
            | "default-cell-style-name"
            | "formula"
            | "base-cell-address"
            | "cell-range-address"
            | "expression"
            | "print-ranges"
            | "date-value",
        ) => true,
        (
            Some(TABLENS),
            "number-rows-repeated"
            | "number-columns-repeated"
            | "number-rows-spanned"
            | "number-columns-spanned"
            | "number-matrix-rows-spanned"
            | "number-matrix-columns-spanned",
        ) => v.parse::<u32>().is_ok_and(|n| n > 0),
        (Some(TABLENS), "protected" | "structure-protected" | "print") => {
            flag || matches!(v, "0" | "1")
        },
        (Some(TABLENS), "display") => flag,
        (Some(TABLENS), "visibility") => matches!(v, "visible" | "collapse" | "filter"),
        (Some(TABLENS), "status") => matches!(v, "enable" | "disable"),
        (
            Some(TABLENS),
            "case-sensitive"
            | "use-regular-expressions"
            | "use-wildcards"
            | "search-criteria-must-apply-to-whole-cell",
        ) => flag || matches!(v, "0" | "1"),
        (
            Some(STYLENS),
            "family"
            | "name"
            | "parent-style-name"
            | "font-name"
            | "font-name-asian"
            | "font-name-complex"
            | "data-style-name"
            | "page-layout-name"
            | "master-page-name"
            | "display-name"
            | "condition"
            | "apply-style-name"
            | "font-family-asian"
            | "font-family-complex",
        ) => true,
        (Some(STYLENS), "column-width" | "row-height") => length(),
        (Some(STYLENS), "rotation-angle" | "cell-protect") => true, // Audited at cell-format creation.
        (Some(STYLENS), "direction") => matches!(v, "ltr" | "ttb"),
        (Some(STYLENS), "vertical-align") => matches!(v, "top" | "bottom" | "middle"),
        (Some(STYLENS), "writing-mode") => matches!(v, "rl-tb" | "lr-tb"),
        (Some(STYLENS), "shrink-to-fit") => flag,
        (Some(STYLENS), "text-underline-style" | "text-line-through-style") => {
            matches!(v, "none" | "solid")
        },
        (Some(STYLENS), "text-underline-type") => matches!(v, "single" | "double"),
        (Some(STYLENS), "text-position") => matches!(v, "0%" | "0% 100%"),
        (Some(STYLENS), "num-format") => matches!(v, "1" | "a" | "A" | "i" | "I"),
        (Some(STYLENS), "num-suffix") => matches!(v, "." | ")"),
        (Some(FONS), "font-size")
            if v.ends_with('%')
                && n.parent()
                    .is_some_and(|p| p.has_tag_name((TEXTNS, "list-level-style-bullet"))) =>
        {
            v.strip_suffix('%')
                .and_then(|s| s.parse::<u32>().ok())
                .is_some_and(|n| n.checked_mul(1000).is_some())
        },
        (Some(FONS), "margin") if n.has_tag_name((STYLENS, "page-layout-properties")) => length(),
        (Some(FONS), "font-family") => !v.contains(','),
        (Some(FONS), "font-size") => parse_length(v)
            .and_then(|l| l.twips())
            .is_some_and(|n| (1..=i64::from(u16::MAX)).contains(&n.value)),
        (
            Some(FONS),
            "padding" | "padding-top" | "padding-bottom" | "padding-left" | "padding-right"
            | "margin-left" | "margin-top" | "margin-bottom" | "text-indent" | "page-width"
            | "page-height",
        ) => length(),
        (Some(FONS), "line-height") => {
            length()
                || v.strip_suffix('%')
                    .is_some_and(|n| n.parse::<u32>().is_ok())
        },
        (Some(FONS), "font-weight") => matches!(v, "bold" | "normal" | "400" | "700"),
        (Some(FONS), "font-style") => matches!(v, "italic" | "normal"),
        (Some(FONS), "background-color") => v == "transparent" || color(),
        (Some(FONS), "color") => color(),
        (
            Some(FONS),
            "border" | "border-left" | "border-right" | "border-top" | "border-bottom",
        ) => {
            if v == "none" {
                return true;
            }
            let mut words = v.split_whitespace();
            words
                .next()
                .and_then(parse_length)
                .and_then(|v| v.emu())
                .is_some()
                && matches!(
                    words.next(),
                    Some("none" | "solid" | "double" | "dotted" | "dashed")
                )
                && words.next().is_some_and(|s| {
                    s.len() == 7
                        && s.starts_with('#')
                        && s[1..].bytes().all(|b| b.is_ascii_hexdigit())
                })
                && words.next().is_none()
        },
        (Some(FONS), "wrap-option") => matches!(v, "wrap" | "no-wrap"),
        (Some(FONS), "text-align") => {
            matches!(v, "start" | "left" | "end" | "right" | "center" | "justify")
        },
        (
            Some(NUMBERNS),
            "decimal-places" | "min-decimal-places" | "min-integer-digits" | "min-exponent-digits",
        ) => v.parse::<usize>().is_ok_and(|n| n <= 30),
        (Some(NUMBERNS), "forced-exponent-sign") => flag || matches!(v, "1" | "0"),
        (Some(NUMBERNS), "grouping" | "textual" | "truncate-on-overflow") => flag,
        (Some(NUMBERNS), "style") => matches!(v, "long" | "short"),
        (Some(TEXTNS), "min-label-width" | "space-before") => length(),
        (Some(TEXTNS), "c" | "level" | "start-value") => v.parse::<u32>().is_ok_and(|n| n > 0),
        (Some(TEXTNS), "bullet-char") => v.chars().count() == 1,
        (Some(TEXTNS), "style-name") => true,
        (
            Some(SVGNS),
            "x" | "y" | "x1" | "x2" | "y1" | "y2" | "width" | "height" | "cx" | "cy" | "r" | "rx"
            | "ry" | "stroke-width",
        ) => length(),
        (Some(SVGNS), "stroke-color") => color(),
        (Some(SVGNS), "viewBox" | "font-family") => true,
        (
            Some(DRAWNS),
            "name" | "id" | "style-name" | "master-page-name" | "fill-image-name"
            | "fill-gradient-name" | "transform" | "enhanced-path" | "modifiers" | "corner-radius",
        ) => true,
        (Some(DRAWNS), "fill") => matches!(v, "none" | "solid" | "gradient" | "bitmap"),
        (Some(DRAWNS), "stroke") => matches!(v, "none" | "solid"),
        (Some(DRAWNS), "display") => matches!(v, "always" | "none"),
        (Some(DRAWNS), "layer") => false, // Visibility is retained; layer membership is not.
        (Some(DRAWNS), "fill-color" | "start-color" | "end-color") => color(),
        (Some(DRAWNS), "opacity") => v
            .strip_suffix('%')
            .and_then(|v| v.parse::<f64>().ok())
            .is_some_and(|n| (0.0..=100.0).contains(&n)),
        (Some(DRAWNS), "z-index") => v.parse::<i64>().is_ok(),
        (Some(DRAWNS), "textarea-vertical-align") => matches!(v, "top" | "middle" | "bottom"),
        (Some(DRAWNS), "mirror-horizontal" | "mirror-vertical") => flag,
        (Some(DRAWNS), "kind") => v == "full",
        (Some(DRAWNS), "type") if n.has_tag_name((DRAWNS, "connector")) => {
            matches!(v, "standard" | "line" | "lines" | "curve")
        },
        (Some(DRAWNS), "type" | "angle" | "style") => true, // Geometry and gradient handlers report unsupported values.
        (
            Some(PRESENTATIONNS),
            "name"
            | "pages"
            | "style-name"
            | "presentation-page-layout-name"
            | "use-header-name"
            | "use-footer-name"
            | "use-date-time-name",
        ) => true,
        (Some(PRESENTATIONNS), "class" | "object") => matches!(
            v,
            "title"
                | "subtitle"
                | "outline"
                | "notes"
                | "date-time"
                | "footer"
                | "header"
                | "page-number"
                | "graphic"
                | "object"
                | "chart"
                | "table"
                | "page"
        ),
        (
            Some(PRESENTATIONNS),
            "background-objects-visible"
            | "display-header"
            | "display-footer"
            | "display-date-time"
            | "display-page-number",
        ) => flag,
        (Some(PRESENTATIONNS), "visibility") => matches!(v, "visible" | "hidden"),
        (Some(PRESENTATIONNS), "transition-type") => matches!(v, "automatic" | "manual"),
        (Some(PRESENTATIONNS), "transition-speed") => matches!(v, "fast" | "medium" | "slow"),
        (Some(PRESENTATIONNS), "node-type") => matches!(
            v,
            "on-click" | "with-previous" | "after-previous" | "timing-root" | "main-sequence"
        ),
        (Some(PRESENTATIONNS), "preset-class" | "transition-style") => true,
        (Some(PRESENTATIONNS), "duration") => litchi_odf_common::datatype::Duration::decode(v)
            .is_ok_and(|d| u32::try_from(d.num_milliseconds()).is_ok()),
        (Some(PRESENTATIONNS), "preset-id") => true, // Matched against the translated effect.
        (Some(SMILNS), "fill") => v == "hold",
        (Some(SMILNS), "begin" | "dur") => {
            (v == "next"
                && a.name() == "begin"
                && n.has_tag_name((ANIMNS, "par"))
                && n.attribute((PRESENTATIONNS, "node-type")).is_none())
                || (v == "indefinite" && a.name() == "dur")
                || v.strip_suffix("ms")
                    .is_some_and(|raw| raw.parse::<u32>().is_ok())
                || v.strip_suffix('s')
                    .and_then(|raw| raw.parse::<f64>().ok())
                    .is_some_and(|secs| {
                        (0.0..=f64::from(u32::MAX)).contains(&(secs * 1000.).round())
                    })
        },
        (Some(SMILNS), "direction") => matches!(v, "forward" | "reverse"),
        (Some(SMILNS), "targetElement" | "type" | "to" | "attributeName") => true,
        (Some(SMILNS), "subtype") => matches!(
            v,
            "fromRight"
                | "fromLeft"
                | "leftToRight"
                | "fromBottom"
                | "fromTop"
                | "topToBottom"
                | "crossfade"
                | "horizontal"
                | "vertical"
        ),
        (Some(SMILNS), "mode") => matches!(v, "in" | "out"),
        (Some(XMLNS), "id") | (Some(XLINKNS), "href") | (Some(CONFIGNS), "name" | "type") => true,
        _ => false,
    }
}
