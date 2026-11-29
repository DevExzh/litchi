//! Preset shape geometry: OfficeArt shape types (`MSOSPT`, [MS-ODRAW]
//! 2.4.6) and DrawingML presets (`ST_ShapeType`, ECMA-376 §20.1.10.56).

use std::str::FromStr as _;

use super::model::Preset;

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

/// OfficeArt shape types and the DrawingML preset each draws.
const MAP: &[(u16, &str)] = &[
    (1, "rect"),
    (2, "roundRect"),
    (3, "ellipse"),
    (4, "diamond"),
    (5, "triangle"),
    (6, "rtTriangle"),
    (7, "parallelogram"),
    (8, "trapezoid"),
    (9, "hexagon"),
    (10, "octagon"),
    (11, "plus"),
    (12, "star5"),
    (13, "rightArrow"),
    (15, "homePlate"),
    (16, "cube"),
    (19, "arc"),
    (20, "line"),
    (21, "plaque"),
    (22, "can"),
    (23, "donut"),
    (32, "straightConnector1"),
    (33, "bentConnector2"),
    (34, "bentConnector3"),
    (35, "bentConnector4"),
    (36, "bentConnector5"),
    (37, "curvedConnector2"),
    (38, "curvedConnector3"),
    (39, "curvedConnector4"),
    (40, "curvedConnector5"),
    (41, "callout1"),
    (42, "callout2"),
    (43, "callout3"),
    (44, "accentCallout1"),
    (45, "accentCallout2"),
    (46, "accentCallout3"),
    (47, "borderCallout1"),
    (48, "borderCallout2"),
    (49, "borderCallout3"),
    (50, "accentBorderCallout1"),
    (51, "accentBorderCallout2"),
    (52, "accentBorderCallout3"),
    (53, "ribbon"),
    (54, "ribbon2"),
    (55, "chevron"),
    (56, "pentagon"),
    (57, "noSmoking"),
    (58, "star8"),
    (59, "star16"),
    (60, "star32"),
    (61, "wedgeRectCallout"),
    (62, "wedgeRoundRectCallout"),
    (63, "wedgeEllipseCallout"),
    (64, "wave"),
    (65, "foldedCorner"),
    (66, "leftArrow"),
    (67, "downArrow"),
    (68, "upArrow"),
    (69, "leftRightArrow"),
    (70, "upDownArrow"),
    (71, "irregularSeal1"),
    (72, "irregularSeal2"),
    (73, "lightningBolt"),
    (74, "heart"),
    (76, "quadArrow"),
    (77, "leftArrowCallout"),
    (78, "rightArrowCallout"),
    (79, "upArrowCallout"),
    (80, "downArrowCallout"),
    (81, "leftRightArrowCallout"),
    (82, "upDownArrowCallout"),
    (83, "quadArrowCallout"),
    (84, "bevel"),
    (85, "leftBracket"),
    (86, "rightBracket"),
    (87, "leftBrace"),
    (88, "rightBrace"),
    (89, "leftUpArrow"),
    (90, "bentUpArrow"),
    (91, "bentArrow"),
    (92, "star24"),
    (93, "stripedRightArrow"),
    (94, "notchedRightArrow"),
    (95, "blockArc"),
    (96, "smileyFace"),
    (97, "verticalScroll"),
    (98, "horizontalScroll"),
    (99, "circularArrow"),
    (101, "uturnArrow"),
    (102, "curvedRightArrow"),
    (103, "curvedLeftArrow"),
    (104, "curvedUpArrow"),
    (105, "curvedDownArrow"),
    (106, "cloudCallout"),
    (107, "ellipseRibbon"),
    (108, "ellipseRibbon2"),
    (109, "flowChartProcess"),
    (110, "flowChartDecision"),
    (111, "flowChartInputOutput"),
    (112, "flowChartPredefinedProcess"),
    (113, "flowChartInternalStorage"),
    (114, "flowChartDocument"),
    (115, "flowChartMultidocument"),
    (116, "flowChartTerminator"),
    (117, "flowChartPreparation"),
    (118, "flowChartManualInput"),
    (119, "flowChartManualOperation"),
    (120, "flowChartConnector"),
    (121, "flowChartPunchedCard"),
    (122, "flowChartPunchedTape"),
    (123, "flowChartSummingJunction"),
    (124, "flowChartOr"),
    (125, "flowChartCollate"),
    (126, "flowChartSort"),
    (127, "flowChartExtract"),
    (128, "flowChartMerge"),
    (129, "flowChartOfflineStorage"),
    (130, "flowChartOnlineStorage"),
    (131, "flowChartMagneticTape"),
    (132, "flowChartMagneticDisk"),
    (133, "flowChartMagneticDrum"),
    (134, "flowChartDisplay"),
    (135, "flowChartDelay"),
    (176, "flowChartAlternateProcess"),
    (177, "flowChartOffpageConnector"),
    (182, "leftRightUpArrow"),
    (183, "sun"),
    (184, "moon"),
    (185, "bracketPair"),
    (186, "bracePair"),
    (187, "star4"),
    (188, "doubleWave"),
    (189, "actionButtonBlank"),
    (190, "actionButtonHome"),
    (191, "actionButtonHelp"),
    (192, "actionButtonInformation"),
    (193, "actionButtonForwardNext"),
    (194, "actionButtonBackPrevious"),
    (195, "actionButtonEnd"),
    (196, "actionButtonBeginning"),
    (197, "actionButtonReturn"),
    (198, "actionButtonDocument"),
    (199, "actionButtonSound"),
    (200, "actionButtonMovie"),
];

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
