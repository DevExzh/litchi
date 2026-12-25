//! Outline presets shared by presentation formats.

use crate::value::Tokens;

pub(super) static LINE_DASH: Tokens = Tokens::new(
    "stroke dash",
    &[
        "solid",
        "dot",
        "dash",
        "lgDash",
        "dashDot",
        "lgDashDot",
        "lgDashDotDot",
        "sysDash",
        "sysDot",
        "sysDashDot",
        "sysDashDotDot",
    ],
    &[("longdash", 3), ("longdashdot", 5)],
);

pub(super) static LINE_END: Tokens = Tokens::new(
    "arrowhead",
    &["none", "triangle", "stealth", "diamond", "oval", "arrow"],
    &[],
);
