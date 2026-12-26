//! Transition tokens shared by presentation adapters.

/// The direction words OfficeCLI accepts after the type token.
pub(super) static DIRECTIONS: &[&str] = &[
    "l",
    "left",
    "r",
    "right",
    "u",
    "up",
    "d",
    "down",
    "lu",
    "leftup",
    "upleft",
    "ru",
    "rightup",
    "upright",
    "ld",
    "leftdown",
    "downleft",
    "rd",
    "rightdown",
    "downright",
    "in",
    "out",
    "h",
    "horiz",
    "horz",
    "horizontal",
    "v",
    "vert",
    "vertical",
    "byobject",
    "object",
    "bypage",
    "byword",
    "word",
    "bychar",
    "char",
    "character",
    "byletter",
];

/// PowerPoint 2013 "Exciting" presets (`p15:prstTrans`), OfficeCLI token to
/// native preset name.
pub(super) static PRESETS: &[&str] = &[
    "box",
    "fallOver",
    "drape",
    "curtains",
    "wind",
    "prestige",
    "fracture",
    "crush",
    "peelOff",
    "pageCurlDouble",
    "pageCurlSingle",
    "airplane",
    "origami",
];

// An ODP-only build has no PowerPoint types. Recognise the same input
// vocabulary so enabling another format does not change warning mode.
#[cfg(any(
    feature = "ppt",
    all(feature = "odp", any(test, not(feature = "pptx")))
))]
pub(super) fn recognised(text: &str) -> bool {
    let lower = text.trim().to_ascii_lowercase();
    let mut parts = lower.split('-');
    let kind = parts.next().unwrap_or_default();
    let mut direction = None;
    let mut duration = None;
    while let Some(token) = parts.next() {
        match token {
            "thru" | "through" if kind == "fade" && parts.next() == Some("black") => {},
            "thrublack" | "throughblack" | "thrublk" if kind == "fade" => {},
            "slow" | "fast" | "medium" | "med" => {},
            n if !n.is_empty() && n.bytes().all(|b| b.is_ascii_digit()) => {
                let Ok(ms) = n.parse::<u32>() else {
                    return false;
                };
                duration = Some(ms);
            },
            d if DIRECTIONS.contains(&d) => {
                if kind == "split"
                    && matches!(
                        d,
                        "in" | "out"
                            | "h"
                            | "horiz"
                            | "horz"
                            | "horizontal"
                            | "v"
                            | "vert"
                            | "vertical"
                    )
                {
                    continue;
                }
                if direction.replace(d).is_some() {
                    return false;
                }
            },
            _ => return false,
        }
    }
    if duration.is_some_and(|ms| ms > i32::MAX as u32) {
        return false;
    }
    let d = direction.unwrap_or_default();
    let side = matches!(d, "l" | "left" | "r" | "right" | "u" | "up" | "d" | "down");
    let corner = matches!(
        d,
        "lu" | "leftup"
            | "upleft"
            | "ru"
            | "rightup"
            | "upright"
            | "ld"
            | "leftdown"
            | "downleft"
            | "rd"
            | "rightdown"
            | "downright"
    );
    match kind {
        "fade" | "cut" | "dissolve" | "newsflash" | "random" | "flash" | "honeycomb" | "cube" => {
            true
        },
        "circle" | "diamond" | "plus" | "wedge" | "clock" | "ripple" | "prism" | "rotate"
        | "orbit" | "split" => d.is_empty(),
        "wheel" => d.is_empty() && !matches!(duration, Some(5..=7 | 9..=32)),
        "wipe" | "push" | "vortex" | "glitter" | "pan" => d.is_empty() || side,
        "cover" | "pull" | "uncover" => d.is_empty() || side || corner,
        "strips" | "diagonal" => d.is_empty() || corner,
        "switch" | "flip" | "ferris" | "gallery" | "conveyor" | "reveal" => {
            matches!(d, "" | "l" | "left" | "r" | "right")
        },
        "blinds" | "venetian" | "checker" | "checkerboard" | "comb" | "bars" | "randombar"
        | "doors" | "window" => matches!(
            d,
            "" | "h" | "horiz" | "horz" | "horizontal" | "v" | "vert" | "vertical"
        ),
        "morph" => matches!(
            d,
            "" | "byobject" | "object" | "byword" | "word" | "bychar" | "char" | "character"
        ),
        _ => {
            matches!(d, "" | "in" | "out")
                && (matches!(kind, "zoom" | "shred" | "flythrough" | "warp")
                    || PRESETS.iter().any(|p| p.eq_ignore_ascii_case(kind)))
        },
    }
}
