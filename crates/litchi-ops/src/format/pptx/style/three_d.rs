//! The words of a shape's bevels, depth, material and light rig.
use super::Key;
use crate::format::paint::{points, pt};
use crate::value::Length;
use litchi_pptx::opened::shape_3d::{Bevel, ThreeD, light_rig, material};

/// `PRESET[-WIDTH[-HEIGHT]]` in points, 6 when left out. The height repeats
/// a given width. The sizes may follow a semicolon instead.
pub(in crate::format::pptx) fn bevel(text: &str) -> Option<Bevel> {
    let mut parts = text.split(['-', ';']).map(str::trim);
    let name = parts.next()?;
    let width = parts.next().map_or(Some(76_200), points)?;
    let height = parts.next().map_or(Some(width), points)?;
    if parts.next().is_some() {
        return None;
    }
    Bevel::new(name, width, height)
}

pub(in crate::format::pptx) fn bevel_text(bevel: Bevel) -> String {
    let (width, height) = (bevel.width(), bevel.height());
    let mut text = bevel.preset().to_owned();
    if (width, height) != (76_200, 76_200) {
        text.push('-');
        text.push_str(&pt(width));
        if height != width {
            text.push('-');
            text.push_str(&pt(height));
        }
    }
    text
}

fn depth(text: &str) -> Option<Option<u32>> {
    let emu = match points(text) {
        Some(emu) => emu,
        None => u32::try_from(Length::parse(text).ok()?.emu()).ok()?,
    };
    Some((emu != 0).then_some(emu))
}

/// Assign the property `key`, `None` to remove it.
pub(super) fn parse(format: &mut ThreeD, key: Key, text: Option<&str>) -> Option<()> {
    // A word an assignment cannot use is refused, not read as a removal.
    let named = |find: fn(&str) -> Option<&'static str>, short: &[(&str, &'static str)]| {
        let Some(text) = text else {
            return Some(None);
        };
        let alias = short
            .iter()
            .find(|(name, _)| name.eq_ignore_ascii_case(text));
        alias
            .map(|(_, name)| *name)
            .or_else(|| find(text))
            .map(Some)
    };
    match key {
        Key::Bevel | Key::BevelBottom => {
            let value = match text {
                Some(text) => Some(bevel(text)?),
                None => None,
            };
            if key == Key::Bevel {
                format.bevel = Some(value);
            } else {
                format.bevel_bottom = Some(value);
            }
        },
        Key::Depth => {
            format.depth = Some(match text {
                Some(text) => depth(text)?,
                None => None,
            });
        },
        Key::Lighting => {
            format.lighting = Some(named(light_rig, &[("3pt", "threePt"), ("2pt", "twoPt")])?);
        },
        Key::Material => {
            let short = [
                ("darkEdge", "dkEdge"),
                ("wire", "legacyWireframe"),
                ("wireframe", "legacyWireframe"),
            ];
            format.material = Some(named(material, &short)?);
        },
        _ => return None,
    }
    Some(())
}

pub(super) fn text(format: &ThreeD, key: Key) -> Option<String> {
    Some(match key {
        Key::Bevel => bevel_text(format.bevel??),
        Key::BevelBottom => bevel_text(format.bevel_bottom??),
        Key::Depth => pt(format.depth??),
        Key::Lighting => format.lighting??.to_owned(),
        Key::Material => format.material??.to_owned(),
        _ => return None,
    })
}
