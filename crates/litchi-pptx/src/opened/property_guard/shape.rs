//! Shape paint and effect slots consumed by a local property edit.
use super::{Drawing, color, slot};

// Check effect and opacity slots only when editing them. Other edits
// need not interpret these subtrees.
pub(super) fn edited_slot<'a>(parent: &[u8], name: &'a [u8]) -> Option<&'a [u8]> {
    match (parent, name) {
        (b"spPr", b"effectLst")
        | (b"effectLst", b"glow" | b"innerShdw" | b"outerShdw" | b"reflection" | b"softEdge") => {
            Some(name)
        },
        (b"spPr", b"scene3d" | b"sp3d")
        | (b"bodyPr", b"prstTxWarp")
        | (b"rPr" | b"endParaRPr", b"ln")
        | (b"tcPr", b"cell3D")
        | (b"cell3D", b"bevel")
        | (b"scene3d", b"camera" | b"lightRig")
        | (b"sp3d", b"bevelT" | b"bevelB") => Some(name),
        (p, b"alpha") if color(p) => Some(name),
        _ => slot(parent, name, Drawing),
    }
}

pub(super) fn effect_attribute(name: &[u8], key: &[u8]) -> bool {
    match name {
        b"glow" | b"softEdge" => key == b"rad",
        b"innerShdw" => matches!(key, b"blurRad" | b"dist" | b"dir"),
        b"outerShdw" | b"reflection" => {
            matches!(
                key,
                b"blurRad"
                    | b"dist"
                    | b"dir"
                    | b"sx"
                    | b"sy"
                    | b"kx"
                    | b"ky"
                    | b"algn"
                    | b"rotWithShape"
            ) || (name == b"reflection"
                && matches!(key, b"stA" | b"stPos" | b"endA" | b"endPos" | b"fadeDir"))
        },
        b"prstTxWarp" => key == b"prst",
        b"bevelT" | b"bevelB" | b"bevel" => matches!(key, b"w" | b"h" | b"prst"),
        b"cell3D" => key == b"prstMaterial",
        b"sp3d" => matches!(key, b"extrusionH" | b"prstMaterial"),
        b"camera" => key == b"prst",
        b"lightRig" => matches!(key, b"rig" | b"dir"),
        b"rot" => matches!(key, b"lat" | b"lon" | b"rev"),
        _ => false,
    }
}

pub(super) fn scene_child(parent: &[u8], name: &[u8]) -> bool {
    matches!(
        (parent, name),
        (b"scene3d", b"camera" | b"lightRig")
            | (b"cell3D", b"bevel" | b"lightRig")
            | (b"lightRig", b"rot")
            | (b"prstTxWarp", b"avLst")
            | (b"sp3d", b"bevelT" | b"bevelB")
    )
}
