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

/// Native adapters interpret directions and numeric modifiers per effect.
#[cfg(any(feature = "ppt", feature = "pptx"))]
pub(super) struct Tokens<'a> {
    pub(super) kind: &'a str,
    pub(super) through_black: bool,
    pub(super) speed: Option<&'static str>,
    pub(super) number: Option<u32>,
    pub(super) directions: Vec<&'a str>,
}

#[cfg(any(feature = "ppt", feature = "pptx"))]
pub(super) fn parse(text: &str) -> Result<Tokens<'_>, &'static str> {
    let mut parts = text.split('-');
    let kind = parts.next().unwrap_or_default();
    if kind.is_empty() {
        return Err("a transition needs a type");
    }
    let mut through_black = false;
    let mut speed = None;
    let mut number: Option<u32> = None;
    let mut directions: Vec<&str> = Vec::new();
    let mut rest = parts.peekable();
    while let Some(part) = rest.next() {
        let lower = part.to_ascii_lowercase();
        if kind.eq_ignore_ascii_case("fade") {
            if matches!(lower.as_str(), "thru" | "through")
                && rest
                    .peek()
                    .is_some_and(|next| next.eq_ignore_ascii_case("black"))
            {
                rest.next();
                through_black = true;
                continue;
            }
            if matches!(lower.as_str(), "thrublack" | "throughblack" | "thrublk") {
                through_black = true;
                continue;
            }
        }
        if !part.is_empty() && part.bytes().all(|byte| byte.is_ascii_digit()) {
            number = Some(
                part.parse()
                    .map_err(|_| "the transition duration is out of range")?,
            );
        } else if lower == "slow" {
            speed = Some("slow");
        } else if lower == "fast" {
            speed = Some("fast");
        } else if lower == "medium" || lower == "med" {
            speed = Some("medium");
        } else if DIRECTIONS.contains(&lower.as_str()) {
            directions.try_reserve(1).map_err(|_| "allocation failed")?;
            directions.push(part);
        } else {
            return Err("unknown transition modifier");
        }
    }
    Ok(Tokens {
        kind,
        through_black,
        speed,
        number,
        directions,
    })
}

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
