//! Contracts for delegated metadata and presentation-independent ODF syntax.
//! All other source items must be consumed by the lowering that uses them.
use super::*;
use roxmltree::{Attribute, Node as Raw};

fn key<'a>(n: Raw<'a, 'a>) -> (&'a str, &'a str) {
    (n.tag_name().namespace().unwrap_or(""), n.tag_name().name())
}

pub(super) fn irrelevant_element(n: Raw<'_, '_>) -> bool {
    match key(n) {
        // Namespace/version containers, cached pagination and empty script containers.
        (
            OFFICENS,
            "document" | "document-content" | "document-styles" | "document-meta"
            | "document-settings",
        ) => n.parent().is_some_and(|v| v.is_root()),
        (OFFICENS, "scripts") => !n.children().any(|v| v.is_element()),
        (TEXTNS, "soft-page-break") => true,
        // The row itself carries the repeating header flag.
        (TABLENS, "table-header-rows" | "table-rows" | "table-columns") => true,
        _ => false,
    }
}

pub(super) fn irrelevant_attribute(n: Raw<'_, '_>, a: Attribute<'_, '_>) -> bool {
    matches!(
        (key(n), a.namespace(), a.name(), a.value()),
        (
            (
                OFFICENS,
                "document"
                    | "document-content"
                    | "document-styles"
                    | "document-meta"
                    | "document-settings",
            ),
            Some(OFFICENS),
            "version",
            "1.0" | "1.1" | "1.2" | "1.3" | "1.4",
        ) | (
            (OFFICENS, "document"),
            Some(OFFICENS),
            "mimetype",
            "application/vnd.oasis.opendocument.text"
                | "application/vnd.oasis.opendocument.text-template",
        ) | (
            (DRAWNS, "image" | "object") | (TEXTNS, "a"),
            Some(XLINKNS),
            "type",
            "simple"
        ) | ((DRAWNS, "image" | "object"), Some(XLINKNS), "show", "embed")
            | (
                (DRAWNS, "image" | "object"),
                Some(XLINKNS),
                "actuate",
                "onLoad"
            )
            | (
                (TABLENS, "table-cell"),
                Some(OFFICENS),
                "value-type",
                "string"
            )
            | (
                (TEXTNS, "page-number"),
                Some(TEXTNS),
                "select-page",
                "current"
            )
    )
}

// Looking up an enum with a fallback does not consume an unrecognized value.
pub(super) fn mapped_value(n: Raw<'_, '_>, a: Attribute<'_, '_>) -> bool {
    match (key(n), a.namespace(), a.name()) {
        ((STYLENS, "graphic-properties"), Some(STYLENS), "wrap") => {
            matches!(a.value(), "none" | "parallel" | "run-through")
        },
        ((STYLENS, "graphic-properties"), Some(STYLENS), "horizontal-rel") => {
            matches!(a.value(), "page" | "page-content" | "char" | "paragraph")
        },
        ((STYLENS, "graphic-properties"), Some(STYLENS), "vertical-rel") => {
            matches!(a.value(), "page" | "page-content" | "line" | "paragraph")
        },
        (
            (STYLENS, "paragraph-properties" | "page-layout-properties"),
            Some(STYLENS),
            "writing-mode",
        ) => matches!(a.value(), "lr-tb" | "rl-tb"),
        ((STYLENS, "paragraph-properties"), Some(FONS), "text-align") => matches!(
            a.value(),
            "left" | "right" | "start" | "end" | "center" | "justify"
        ),
        ((STYLENS, "table-properties"), Some(TABLENS), "align") => {
            matches!(a.value(), "left" | "right" | "center")
        },
        ((STYLENS, "table-cell-properties"), Some(STYLENS), "vertical-align") => {
            matches!(a.value(), "middle" | "top" | "bottom")
        },
        ((STYLENS, "table-cell-properties"), Some(STYLENS), "writing-mode") => {
            matches!(a.value(), "lr-tb" | "tb-rl")
        },
        ((STYLENS, "page-layout-properties"), Some(STYLENS), "layout-grid-mode") => {
            matches!(a.value(), "none" | "line")
        },
        ((STYLENS, "table-properties"), Some(STYLENS), "rel-width") => a.value().ends_with('%'),
        ((STYLENS, "tab-stop"), Some(STYLENS), "type") => {
            matches!(a.value(), "left" | "right" | "center" | "char")
        },
        ((STYLENS, "tab-stop"), Some(STYLENS), "leader-style") => {
            matches!(a.value(), "none" | "dotted" | "dash" | "solid")
        },
        ((STYLENS, "text-properties"), Some(FONS), "color") => styles::rgb(a.value()).is_some(),
        ((STYLENS, "text-properties"), Some(FONS), "letter-spacing") => twips(a.value())
            .and_then(|n| i16::try_from(n).ok())
            .is_some(),
        ((STYLENS, "text-properties"), Some(STYLENS), "text-scale") => a
            .value()
            .strip_suffix('%')
            .and_then(|v| v.parse::<u16>().ok())
            .is_some(),
        ((STYLENS, "text-properties"), Some(STYLENS), "text-underline-style") => matches!(
            a.value(),
            "none"
                | "solid"
                | "dotted"
                | "dash"
                | "long-dash"
                | "dot-dash"
                | "dot-dot-dash"
                | "wave"
        ),
        ((STYLENS, "text-properties"), Some(STYLENS), "text-line-through-style") => {
            matches!(a.value(), "none" | "solid")
        },
        ((STYLENS, "text-properties"), Some(TEXTNS), "display") => {
            matches!(a.value(), "none" | "true")
        },
        (
            (STYLENS, "table-cell-properties" | "paragraph-properties" | "text-properties"),
            Some(FONS | LOEXTNS),
            "border" | "border-top" | "border-bottom" | "border-left" | "border-right",
        ) => a.value() == "none" || styles::border(a.value()).is_some(),
        (
            (STYLENS, "table-cell-properties" | "paragraph-properties" | "text-properties"),
            Some(FONS),
            "background-color",
        ) => a.value() == "transparent" || styles::shade(a.value()).is_some(),
        (
            (
                STYLENS,
                "table-row-properties"
                | "table-column-properties"
                | "table-properties"
                | "page-layout-properties"
                | "table-cell-properties"
                | "columns"
                | "list-level-label-alignment"
                | "tab-stop"
                | "header-footer-properties",
            ),
            Some(FONS | STYLENS | TEXTNS | LOEXTNS),
            "margin"
            | "margin-left"
            | "margin-right"
            | "margin-top"
            | "margin-bottom"
            | "width"
            | "column-width"
            | "row-height"
            | "min-row-height"
            | "page-width"
            | "page-height"
            | "margin-gutter"
            | "padding"
            | "padding-left"
            | "padding-right"
            | "padding-top"
            | "padding-bottom"
            | "position"
            | "column-gap"
            | "min-height"
            | "list-tab-stop-position",
        ) => twips(a.value()).is_some(),
        ((TEXTNS, "note"), Some(TEXTNS), "note-class") => {
            matches!(a.value(), "footnote" | "endnote")
        },
        ((DRAWNS, "frame"), Some(TEXTNS), "anchor-type") => {
            matches!(a.value(), "as-char" | "char" | "page" | "paragraph")
        },
        _ => true,
    }
}

fn qualified(ns: Option<&str>, local: &str) -> String {
    let prefix = match ns.unwrap_or("") {
        OFFICENS => "office",
        TEXTNS => "text",
        TABLENS => "table",
        STYLENS => "style",
        FONS => "fo",
        SVGNS => "svg",
        DRAWNS => "draw",
        DCNS => "dc",
        METANS => "meta",
        CONFIGNS => "config",
        XLINKNS => "xlink",
        XMLNS => "xml",
        MATHNS => "math",
        LOEXTNS => "loext",
        v => v,
    };
    let name: String = local.chars().take(96).collect();
    if prefix.is_empty() {
        name
    } else {
        format!("{}:{name}", prefix.chars().take(96).collect::<String>())
    }
}

pub(super) fn unmapped(
    n: Raw<'_, '_>,
    a: Option<Attribute<'_, '_>>,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let (ns, local) = key(n);
    let category = match ns {
        TEXTNS if local.starts_with("change") => Category::TrackedChanges,
        TEXTNS if local.starts_with("list") => Category::Numbering,
        TEXTNS if local.starts_with("note") => Category::FootnotesEndnotes,
        TEXTNS if matches!(local, "p" | "h" | "section") => Category::ParagraphFormatting,
        TEXTNS if local == "span" => Category::CharacterFormatting,
        TEXTNS => Category::Fields,
        MATHNS => Category::Equations,
        TABLENS => Category::Tables,
        DRAWNS | SVGNS => Category::Shapes,
        CONFIGNS => Category::Settings,
        METANS | DCNS => Category::Metadata,
        STYLENS if local == "text-properties" => Category::CharacterFormatting,
        STYLENS if local == "paragraph-properties" => Category::ParagraphFormatting,
        STYLENS => Category::Styles,
        _ => Category::Other,
    };
    let mut name = qualified(Some(ns), local);
    if let Some(a) = a {
        name.push_str("/@");
        name.push_str(&qualified(a.namespace(), a.name()));
    }
    if ns == CONFIGNS
        && let Some(item) = n.attribute((CONFIGNS, "name"))
    {
        name.push(' ');
        name.extend(item.chars().take(96));
    }
    rec.dropped(
        category,
        Location::Document,
        Reason::UnmappedSourceItem { name },
    )
}

pub(super) fn measures(n: Element<'_>, rec: &mut Recorder<'_>) -> Result<()> {
    for a in n.raw.attributes() {
        if let Some(length) = parse_length(a.value()) {
            let (category, rounded) = match (tag(n), a.namespace(), a.name()) {
                ((DRAWNS, "frame"), Some(SVGNS), _) => (Category::Shapes, length.emu()),
                ((STYLENS, "text-properties"), _, "font-size" | "font-size-complex") => {
                    (Category::CharacterFormatting, length.half_points())
                },
                _ => (Category::Styles, length.twips()),
            };
            if rounded.is_some_and(|v| v.rounded) {
                rec.degraded(category, Location::Document, Reason::Rounded)?;
            }
        }
    }
    Ok(())
}

pub(super) fn auxiliary(root: Element<'_>, m: &mut Metadata, rec: &mut Recorder<'_>) -> Result<()> {
    if let Some(meta) = child(root, OFFICENS, "meta") {
        for n in meta.children().filter(Element::is_element) {
            let value = n.raw.text().unwrap_or("");
            let scalar = match tag(n) {
                (DCNS, "title") => m.title.as_deref() == Some(value),
                (DCNS, "subject") => m.subject.as_deref() == Some(value),
                (DCNS, "description") => m.description.as_deref() == Some(value),
                (DCNS, "language") => m.language.as_deref() == Some(value),
                (DCNS, "creator") => m.last_modified_by.as_deref() == Some(value),
                (METANS, "initial-creator") => m.author.as_deref() == Some(value),
                (METANS, "generator") => m.application.as_deref() == Some(value),
                (METANS, "keyword") => m.keywords.iter().any(|v| v == value),
                (METANS, "creation-date") => {
                    m.created.is_some()
                        && m.created == litchi_core::metadata::Timestamp::parse(value).ok()
                },
                (DCNS, "date") => {
                    m.modified.is_some()
                        && m.modified == litchi_core::metadata::Timestamp::parse(value).ok()
                },
                (METANS, "print-date") => {
                    m.last_printed.is_some()
                        && m.last_printed == litchi_core::metadata::Timestamp::parse(value).ok()
                },
                (METANS, "editing-duration") => {
                    if let Ok(time) = litchi_odf_common::datatype::Duration::decode(value)
                        && time.as_secs() >= 0
                        && let Ok(minutes) = u32::try_from(time.as_mins())
                    {
                        m.editing_time_minutes = Some(minutes);
                        if time.as_secs() % 60 != 0 || time.subsec_nanos() != 0 {
                            rec.degraded(Category::Metadata, Location::Document, Reason::Rounded)?;
                        }
                        true
                    } else {
                        false
                    }
                },
                (METANS, "editing-cycles") => m.revision.as_deref() == Some(value),
                (METANS, "template") => {
                    if m.template.as_deref() == n.raw.attribute((XLINKNS, "href")) {
                        n.consume().attribute((XLINKNS, "href"));
                    }
                    false
                },
                (METANS, "document-statistic") => {
                    n.consume();
                    if let Some(non_space) = n
                        .raw
                        .attribute((METANS, "non-whitespace-character-count"))
                        .and_then(|v| v.parse::<u32>().ok())
                        && let Some(total) = m.character_count
                        && total >= non_space
                    {
                        n.attribute((METANS, "non-whitespace-character-count"));
                        m.character_count_with_spaces = Some(total);
                        m.character_count = Some(non_space);
                    }
                    for (name, count) in [
                        ("page-count", m.page_count),
                        ("word-count", m.word_count),
                        (
                            "character-count",
                            m.character_count_with_spaces.or(m.character_count),
                        ),
                    ] {
                        if let Some(count) = count
                            && n.raw
                                .attribute((METANS, name))
                                .and_then(|v| v.parse::<u32>().ok())
                                == Some(count)
                        {
                            n.attribute((METANS, name));
                        }
                    }
                    false
                },
                (METANS, "user-defined") => {
                    rec.dropped(
                        Category::Metadata,
                        Location::Document,
                        Reason::NotYetSupported,
                    )?;
                    false
                },
                _ => false,
            };
            if scalar {
                n.consume().text();
            }
        }
    }
    if let Some(settings) = child(root, OFFICENS, "settings") {
        for n in settings.descendants().filter(Element::is_element) {
            match tag(n) {
                (
                    CONFIGNS,
                    "config-item-set"
                    | "config-item-map-indexed"
                    | "config-item-map-named"
                    | "config-item-map-entry",
                ) => {
                    n.consume().attribute((CONFIGNS, "name"));
                },
                (CONFIGNS, "config-item") if view_setting(n.raw, settings.raw) => {
                    n.consume().attribute((CONFIGNS, "name"));
                    n.attribute((CONFIGNS, "type"));
                    n.text();
                },
                _ => {},
            }
        }
    }
    Ok(())
}

fn view_setting<'a>(n: Raw<'a, 'a>, settings: Raw<'a, 'a>) -> bool {
    let Some(mut group) = n.parent_element() else {
        return false;
    };
    if key(group) == (CONFIGNS, "config-item-map-entry") {
        let Some(views) = group.parent_element() else {
            return false;
        };
        if key(views) != (CONFIGNS, "config-item-map-indexed")
            || views.attribute((CONFIGNS, "name")) != Some("Views")
        {
            return false;
        }
        let Some(set) = views.parent_element() else {
            return false;
        };
        group = set;
    }
    if group.parent_element() != Some(settings)
        || key(group) != (CONFIGNS, "config-item-set")
        || group.attribute((CONFIGNS, "name")) != Some("ooo:view-settings")
    {
        return false;
    }
    let Some(value) = n.text().map(str::trim) else {
        return false;
    };
    match (
        n.attribute((CONFIGNS, "name")),
        n.attribute((CONFIGNS, "type")),
    ) {
        (Some("ViewId"), Some("string")) => !value.is_empty(),
        (Some("ZoomType" | "ZoomFactor" | "ViewLayoutColumns"), Some("short")) => {
            value.parse::<i16>().is_ok()
        },
        (Some("ViewLayoutBookMode"), Some("boolean")) => {
            matches!(value, "true" | "false" | "0" | "1")
        },
        (
            Some(
                "ViewAreaTop" | "ViewAreaLeft" | "ViewAreaWidth" | "ViewAreaHeight" | "VisibleTop"
                | "VisibleLeft" | "VisibleWidth" | "VisibleHeight" | "VisibleBottom"
                | "VisibleRight" | "CursorPositionX" | "CursorPositionY",
            ),
            Some(ty),
        ) => match ty {
            "int" => value.parse::<i32>().is_ok(),
            "long" => value.parse::<i64>().is_ok(),
            _ => false,
        },
        _ => false,
    }
}
