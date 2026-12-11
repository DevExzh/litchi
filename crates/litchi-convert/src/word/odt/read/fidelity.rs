//! Attribute-level losses on nodes whose text or geometry is otherwise retained.

use super::*;

pub(super) fn attributes(n: Element<'_>, rec: &mut Recorder<'_>) -> Result<()> {
    let (ns, local) = tag(n);
    let category = match ns {
        TEXTNS if matches!(local, "span" | "p" | "h") => Category::ParagraphFormatting,
        TEXTNS if local.starts_with("list") => Category::Numbering,
        TEXTNS if local.starts_with("bookmark") || local.starts_with("reference-mark") => {
            Category::Bookmarks
        },
        TEXTNS if local.starts_with("change") || local == "tracked-changes" => {
            Category::TrackedChanges
        },
        TEXTNS if local.starts_with("note") => Category::FootnotesEndnotes,
        TEXTNS if local == "section" => Category::Sections,
        TEXTNS => Category::Fields,
        DRAWNS => Category::Shapes,
        TABLENS => Category::Tables,
        STYLENS if local == "graphic-properties" => Category::Shapes,
        STYLENS if local.starts_with("table-") => Category::Tables,
        STYLENS if local.starts_with("page-") || local == "columns" || local == "master-page" => {
            Category::Sections
        },
        STYLENS => Category::Styles,
        OFFICENS if local.starts_with("annotation") => Category::Comments,
        _ => return Ok(()),
    };
    for a in n.attributes() {
        let key = (a.namespace().unwrap_or(""), a.name());
        let carried = match (ns, local) {
            // These are checked by the formatting readers while interpreting
            // each individual value.
            (STYLENS, "text-properties" | "paragraph-properties") => true,
            (STYLENS, "style") => matches!(
                key,
                (
                    STYLENS,
                    "name"
                        | "display-name"
                        | "family"
                        | "parent-style-name"
                        | "next-style-name"
                        | "master-page-name"
                )
            ),
            (STYLENS, "default-style") => key == (STYLENS, "family"),
            (STYLENS, "font-face") => matches!(key, (STYLENS, "name") | (SVGNS, "font-family")),
            (STYLENS, "page-layout-properties") => matches!(
                key,
                (
                    FONS,
                    "margin"
                        | "margin-top"
                        | "margin-bottom"
                        | "margin-left"
                        | "margin-right"
                        | "page-width"
                        | "page-height"
                ) | (STYLENS, "print-orientation" | "writing-mode" | "num-format")
            ),
            (STYLENS, "page-layout") => key == (STYLENS, "name"),
            (STYLENS, "master-page") => matches!(key, (STYLENS, "name" | "page-layout-name")),
            (STYLENS, "table-column-properties") => key == (STYLENS, "column-width"),
            (STYLENS, "table-properties") => matches!(key, (STYLENS, "width") | (TABLENS, "align")),
            (STYLENS, "table-row-properties") => {
                matches!(key, (STYLENS, "row-height" | "min-row-height"))
            },
            (STYLENS, "table-cell-properties") => matches!(
                key,
                (
                    FONS,
                    "border"
                        | "border-top"
                        | "border-bottom"
                        | "border-right"
                        | "border-left"
                        | "background-color"
                        | "padding"
                        | "padding-top"
                        | "padding-bottom"
                        | "padding-left"
                        | "padding-right"
                ) | (STYLENS, "vertical-align")
            ),
            (STYLENS, "graphic-properties") => {
                matches!(
                    key,
                    (
                        STYLENS,
                        "wrap" | "run-through" | "horizontal-rel" | "vertical-rel" | "wrap-contour"
                    )
                ) || matches!(key,(STYLENS,"horizontal-pos") if a.value()=="from-left")
                    || matches!(key,(STYLENS,"vertical-pos") if a.value()=="from-top")
            },
            (STYLENS, "columns") => matches!(key, (FONS, "column-count" | "column-gap")),
            (STYLENS, "header-footer-properties") => key == (FONS, "min-height"),
            (STYLENS, "tab-stop") => matches!(key, (STYLENS, "position" | "type" | "leader-style")),
            (STYLENS, "list-level-properties") => matches!(
                key,
                (FONS, "text-align") | (TEXTNS, "list-level-position-and-space-mode")
            ),
            (STYLENS, "list-level-label-alignment") => matches!(
                key,
                (TEXTNS, "label-followed-by") | (FONS, "margin-left" | "text-indent")
            ),
            (TEXTNS, "p" | "h" | "span") => matches!(key, (TEXTNS, "style-name" | "outline-level")),
            (TEXTNS, "s") => key == (TEXTNS, "c"),
            (TEXTNS, "a") => {
                key == (XLINKNS, "href") || (key == (XLINKNS, "type") && a.value() == "simple")
            },
            (
                TEXTNS,
                "bookmark"
                | "bookmark-start"
                | "bookmark-end"
                | "reference-mark"
                | "reference-mark-start"
                | "reference-mark-end",
            ) => key == (TEXTNS, "name"),
            (TEXTNS, "bookmark-ref" | "reference-ref") => {
                matches!(key, (TEXTNS, "ref-name" | "reference-format"))
            },
            (TEXTNS, "list-item") => key == (TEXTNS, "start-value"),
            (TEXTNS, "list-style") => key == (STYLENS, "name"),
            (TEXTNS, "list") => matches!(
                key,
                (XMLNS, "id")
                    | (
                        TEXTNS,
                        "style-name" | "continue-numbering" | "continue-list"
                    )
            ),
            (TEXTNS, "list-level-style-number" | "list-level-style-bullet") => matches!(
                key,
                (
                    TEXTNS,
                    "level" | "bullet-char" | "start-value" | "display-levels"
                ) | (STYLENS, "num-prefix" | "num-suffix" | "num-format")
            ),
            (TEXTNS, "note") => key == (TEXTNS, "note-class"),
            (TEXTNS, "change" | "change-start" | "change-end") => key == (TEXTNS, "change-id"),
            (TEXTNS, "changed-region") => matches!(key, (TEXTNS, "id") | (XMLNS, "id")),
            (TEXTNS, "tracked-changes") => key == (TEXTNS, "track-changes"),
            (TEXTNS, "section") => key == (TEXTNS, "style-name"),
            (TEXTNS, "sequence") => key == (TEXTNS, "name"),
            (OFFICENS, "annotation" | "annotation-end") => key == (OFFICENS, "name"),
            (
                TABLENS,
                "table" | "table-row" | "table-cell" | "table-column" | "covered-table-cell",
            ) => {
                matches!(
                    key,
                    (
                        TABLENS,
                        "style-name"
                            | "number-rows-repeated"
                            | "number-columns-repeated"
                            | "number-columns-spanned"
                            | "number-rows-spanned"
                    )
                ) || (key == (OFFICENS, "value-type") && a.value() == "string")
            },
            (DRAWNS, "frame") => matches!(
                key,
                (SVGNS, "x" | "y" | "width" | "height")
                    | (TEXTNS, "anchor-type")
                    | (DRAWNS, "style-name")
            ),
            (DRAWNS, "image" | "object") => {
                matches!(key, (XLINKNS, "href"))
                    || matches!(key,(XLINKNS,"type") if a.value()=="simple")
                    || matches!(key,(XLINKNS,"show") if a.value()=="embed")
                    || matches!(key,(XLINKNS,"actuate") if a.value()=="onLoad")
            },
            _ => false,
        };
        if !carried {
            rec.degraded(category, Location::Document, Reason::NotYetSupported)?;
        } else if let Some(length) = parse_length(a.value()) {
            let rounded = match (ns, local, key) {
                (DRAWNS, "frame", (SVGNS, _)) => length.emu(),
                (STYLENS, "text-properties", (_, "font-size" | "font-size-complex")) => {
                    length.half_points()
                },
                _ => length.twips(),
            };
            if rounded.is_some_and(|v| v.rounded) {
                rec.degraded(category, Location::Document, Reason::Rounded)?;
            }
        }
    }
    Ok(())
}
