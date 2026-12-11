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
        (
            TABLENS,
            "table-header-rows" | "table-rows" | "table-columns" | "table-header-columns",
        ) => true,
        _ => false,
    }
}

pub(super) fn irrelevant_attribute(n: Raw<'_, '_>, a: Attribute<'_, '_>) -> bool {
    match (key(n), a.namespace(), a.name(), a.value()) {
        (
            (
                OFFICENS,
                "document" | "document-content" | "document-styles" | "document-meta"
                | "document-settings",
            ),
            Some(OFFICENS),
            "version",
            _,
        ) => true,
        (
            (OFFICENS, "document"),
            Some(OFFICENS),
            "mimetype",
            "application/vnd.oasis.opendocument.text"
            | "application/vnd.oasis.opendocument.text-template",
        ) => true,
        ((DRAWNS, "image" | "object") | (TEXTNS, "a"), Some(XLINKNS), "type", "simple") => true,
        ((DRAWNS, "image" | "object"), Some(XLINKNS), "show", "embed")
        | ((DRAWNS, "image" | "object"), Some(XLINKNS), "actuate", "onLoad") => true,
        ((TABLENS, "table-cell"), Some(OFFICENS), "value-type", "string") => true,
        _ => false,
    }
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

pub(super) fn auxiliary(root: Element<'_>, m: &Metadata, rec: &mut Recorder<'_>) -> Result<()> {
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
                (METANS, "editing-cycles") => m.revision.as_deref() == Some(value),
                (METANS, "template") => {
                    if m.template.as_deref() == n.raw.attribute((XLINKNS, "href")) {
                        n.consume().attribute((XLINKNS, "href"));
                    }
                    false
                },
                (METANS, "document-statistic") => {
                    n.consume();
                    for (name, count) in [
                        ("page-count", m.page_count),
                        ("word-count", m.word_count),
                        ("character-count", m.character_count),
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
                (CONFIGNS, "config-item")
                    if matches!(
                        n.raw.attribute((CONFIGNS, "name")),
                        Some(
                            "ViewId"
                                | "ViewAreaTop"
                                | "ViewAreaLeft"
                                | "ViewAreaWidth"
                                | "ViewAreaHeight"
                                | "VisibleTop"
                                | "VisibleLeft"
                                | "VisibleWidth"
                                | "VisibleHeight"
                                | "CursorPositionX"
                                | "CursorPositionY"
                        )
                    ) =>
                {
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
