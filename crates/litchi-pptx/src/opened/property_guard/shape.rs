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
        _ => false,
    }
}
