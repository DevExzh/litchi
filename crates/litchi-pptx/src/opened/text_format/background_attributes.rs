//! Edit the image placement or opacity in a background's existing fill.
use super::{
    ChildChange, DrawingFormat, Splices, child, drawing_children, drawing_format, element_scope,
    percent_lexical, rewrite_scoped_properties, root, unsupported_property,
};
use crate::{Result, backgrounds::PictureStyle, opened::BackgroundEdit};
use quick_xml::name::NamespaceResolver;

pub(super) fn apply(
    xml: &[u8],
    change: &BackgroundEdit,
    scope: &NamespaceResolver,
    strict: bool,
    drawing: &str,
) -> Result<Vec<u8>> {
    let unsupported = || {
        unsupported_property(
            "background mode and scale need a picture, alpha needs a picture or solid fill",
        )
    };
    let fill = root(xml)?;
    let items = drawing_children(xml, &fill, Some(scope))?;
    let inherited = element_scope(xml, &fill, scope)?;
    let mut edits = Splices::new();
    match fill.local(xml) {
        b"blipFill" => {
            if let Some(alpha) = change.alpha {
                let format = DrawingFormat {
                    opacity: Some(alpha),
                    ..Default::default()
                };
                drawing_format::image(
                    xml,
                    std::slice::from_ref(&fill),
                    &format,
                    strict,
                    &mut edits,
                    scope,
                )?;
            }
            if change.mode.is_some() || change.scale.is_some() {
                let tile = child(xml, &items, b"tile");
                let stretch = child(xml, &items, b"stretch");
                if tile.is_some() && stretch.is_some() {
                    return Err(unsupported());
                }
                let placement = tile.or(stretch);
                let mode = change.mode.unwrap_or(if tile.is_some() {
                    PictureStyle::Tile
                } else {
                    PictureStyle::Stretch
                });
                let scale = change
                    .scale
                    .map(|s| percent_lexical(i64::from(s) * 1000, strict));
                let replacement = match mode {
                    PictureStyle::Stretch if scale.is_none() && stretch.is_some() => {
                        // Preserve fillRect offsets when only the opacity changes.
                        return edits.apply(xml);
                    },
                    PictureStyle::Stretch if scale.is_none() => {
                        format!(r#"<a:stretch xmlns:a="{drawing}"><a:fillRect/></a:stretch>"#)
                            .into_bytes()
                    },
                    PictureStyle::Tile => {
                        let base = format!(r#"<a:tile xmlns:a="{drawing}"/>"#);
                        let raw = tile.map_or(base.as_bytes(), |node| &xml[node.span.clone()]);
                        if let Some(scale) = scale {
                            rewrite_scoped_properties(
                                raw,
                                &[
                                    (b"sx", Some(scale.as_bytes())),
                                    (b"sy", Some(scale.as_bytes())),
                                ],
                                &[],
                                |_| 0,
                                Some(&inherited),
                            )?
                        } else {
                            raw.to_vec()
                        }
                    },
                    _ => {
                        return Err(unsupported_property(
                            "background.scale requires a tiled image",
                        ));
                    },
                };
                if let Some(old) = placement {
                    edits.replace(old.span.clone(), replacement);
                } else if !fill.empty {
                    edits.insert(fill.close_start, replacement);
                } else {
                    return Err(unsupported());
                }
            }
        },
        b"solidFill" if change.mode.is_none() && change.scale.is_none() => {
            let [color] = items.as_slice() else {
                return Err(unsupported());
            };
            if !matches!(
                color.local(xml),
                b"srgbClr" | b"schemeClr" | b"prstClr" | b"sysClr" | b"scrgbClr" | b"hslClr"
            ) {
                return Err(unsupported());
            }
            let alpha = percent_lexical(i64::from(change.alpha.ok_or_else(unsupported)?), strict);
            let raw = &xml[color.span.clone()];
            let updated = rewrite_scoped_properties(
                raw,
                &[],
                &[ChildChange {
                    rank: 1,
                    bytes: Some(
                        format!(r#"<a:alpha xmlns:a="{drawing}" val="{alpha}"/>"#).into_bytes(),
                    ),
                }],
                |name| u8::from(name == b"alpha"),
                Some(&inherited),
            )?;
            edits.replace(color.span.clone(), updated);
        },
        _ => return Err(unsupported()),
    }
    edits.apply(xml)
}
