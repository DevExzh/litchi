//! Standalone fills for an existing background, without replacing its effects.
use super::{PictureStyle, SlideBackground, codec::write_color};
use crate::{Error, Result};
use std::fmt::Write;

impl SlideBackground {
    pub(crate) fn background_fill(
        &self,
        id: Option<&str>,
        svg: Option<&str>,
        strict: bool,
        unscaled: bool,
    ) -> Result<String> {
        let mut xml = String::new();
        match self {
            Self::None => {},
            Self::Solid { color } => {
                xml.push_str("<a:solidFill>");
                write_color(&mut xml, color);
                xml.push_str("</a:solidFill>");
            },
            Self::Gradient {
                angle: Some(angle),
                stops,
                ..
            } => {
                use super::BackgroundColor;
                use litchi_drawingml::chart::edit::formatting::Color;
                let mut colors = Vec::with_capacity(stops.len());
                let mut positions = Vec::with_capacity(stops.len());
                for stop in stops {
                    positions.push((stop.position() * 100_000.).round() as u32);
                    colors.push(match stop.color() {
                        BackgroundColor::Rgb(v) => Color::Rgb(v.rgb()),
                        BackgroundColor::Scheme(v) => Color::Scheme(*v),
                        _ => return Err(Error::Write),
                    });
                }
                xml = if unscaled {
                    litchi_drawingml::fill::unscaled_linear_xml(
                        b"a",
                        &colors,
                        &positions,
                        *angle as u16,
                        strict,
                    )?
                } else {
                    litchi_drawingml::fill::linear_xml(
                        b"a",
                        &colors,
                        &positions,
                        *angle as u16,
                        strict,
                        false,
                    )?
                };
            },
            Self::Picture { style, .. } => {
                let id = id.ok_or(Error::Write)?;
                write!(
                    xml,
                    r#"<a:blipFill><a:blip r:embed="{}""#,
                    litchi_core::xml::escape_xml(id)
                )
                .map_err(|_| Error::Write)?;
                if let Some(id) = svg {
                    xml.push('>');
                    xml.push_str(&litchi_ooxml_common::picture::extension_list(id));
                    xml.push_str("</a:blip>");
                } else {
                    xml.push_str("/>");
                }
                if *style == PictureStyle::Tile {
                    xml.push_str("<a:tile/>");
                } else {
                    litchi_drawingml::fill::write_stretch_rect(&mut xml);
                }
                xml.push_str("</a:blipFill>");
            },
            _ => return Err(Error::Write),
        }
        Ok(xml)
    }
}
