//! Preset shape geometry: OfficeArt shape types (`MSOSPT`, [MS-ODRAW]
//! 2.4.6) and DrawingML presets (`ST_ShapeType`, ECMA-376 §20.1.10.56).

use std::str::FromStr as _;

use super::model::Preset;
use crate::shared::presets::MAP;

/// The DrawingML preset named by an `ST_ShapeType` token.
fn preset(token: &str) -> Option<Preset> {
    Preset::from_str(token).ok()
}

/// The OfficeArt shape type drawing `preset`, if one exists.
pub(crate) fn officeart(preset: Preset) -> Option<u16> {
    let token = preset.token();
    MAP.iter()
        .find(|(_, mapped)| *mapped == token)
        .map(|(spt, _)| *spt)
}

/// The preset an OfficeArt shape type draws, if one exists.
pub(crate) fn from_officeart(spt: u16) -> Option<Preset> {
    match spt {
        TEXT_BOX | PICTURE_FRAME => return Some(Preset::Rect),
        // Balloon, seal and thick arrow have no preset of their own.
        17 => return preset("wedgeRoundRectCallout"),
        18 => return preset("irregularSeal1"),
        14 => return preset("rightArrow"),
        _ => {},
    }
    MAP.iter()
        .find(|(code, _)| *code == spt)
        .and_then(|(_, token)| preset(token))
}

/// The nearest shape type OfficeArt can draw, for a preset it cannot.
pub(crate) fn nearest_officeart(preset: Preset) -> u16 {
    if let Some(spt) = officeart(preset) {
        return spt;
    }
    let token = preset.token();
    if token.starts_with("round") || token.starts_with("snip") {
        2
    } else if matches!(token, "pie" | "chord" | "teardrop" | "pieWedge" | "cloud") {
        3
    } else if token.starts_with("star") {
        12
    } else if token.contains("Connector") {
        32
    } else {
        1
    }
}

/// Whether the preset is a line or connector, drawn without a fill.
pub(crate) fn is_linear(preset: Preset) -> bool {
    let token = preset.token();
    matches!(token, "line" | "lineInv") || token.contains("Connector")
}

/// The OfficeArt text-box shape type.
pub(crate) const TEXT_BOX: u16 = 202;
/// The OfficeArt picture-frame shape type.
pub(crate) const PICTURE_FRAME: u16 = 75;
/// The OfficeArt freeform (non-primitive) shape type.
pub(crate) const NOT_PRIMITIVE: u16 = 0;

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn every_mapped_token_is_a_schema_token() {
        for (_, token) in MAP {
            assert!(preset(token).is_some(), "{token}");
        }
    }

    #[test]
    fn common_shapes_round_trip() {
        for spt in [1u16, 2, 3, 4, 5, 13, 20, 32, 109, 183] {
            let preset = from_officeart(spt).unwrap();
            assert_eq!(officeart(preset), Some(spt));
        }
        assert_eq!(from_officeart(TEXT_BOX), Some(Preset::Rect));
        assert_eq!(officeart(preset("gear6").unwrap()), None);
        assert_eq!(nearest_officeart(preset("snip1Rect").unwrap()), 2);
        assert!(is_linear(preset("bentConnector3").unwrap()));
    }
}
