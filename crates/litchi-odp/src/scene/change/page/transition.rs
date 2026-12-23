//! Presentation transition presets and their SMIL direction components.
use super::PageSettings;

static PRESETS: &[(&str, &str, &str)] = &[
    ("none", "", ""),
    ("fade", "fade", "crossfade"),
    ("wipe", "barWipe", "leftToRight"),
    ("push", "pushWipe", "fromLeft"),
    ("cover", "slideWipe", "fromLeft"),
    ("split", "barnDoorWipe", "horizontal"),
    ("dissolve", "dissolve", "default"),
];

pub(super) fn preset(kind: &str) -> Option<&'static str> {
    PRESETS.iter().find(|p| p.1 == kind).map(|p| p.0)
}

impl PageSettings {
    /// Set a transition preset with an optional direction, such as
    /// `push-right`, `wipe-up` or `split-vertical-in`.
    ///
    /// # Errors
    ///
    /// Returns a description of the accepted presets for unsupported input.
    pub fn set_transition(&mut self, name: &str) -> Result<(), &'static str> {
        let name = name.trim();
        let name = if name.eq_ignore_ascii_case("false") {
            "none"
        } else {
            name
        };
        effect(name)?;
        self.transition = Some(name.to_ascii_lowercase());
        Ok(())
    }
}

pub(super) fn effect(name: &str) -> Result<(&'static str, &'static str, bool), &'static str> {
    const INVALID: &str = "invalid ODP transition. Use none, fade, dissolve, push, cover, wipe or split, optionally with a direction such as push-right, wipe-up or split-vertical-in";
    let name = name.to_ascii_lowercase();
    let (base, direction) = name.split_once('-').unwrap_or((&name, ""));
    let &(_, kind, default) = PRESETS.iter().find(|p| p.0 == base).ok_or(INVALID)?;
    if direction.is_empty() {
        return if name == base {
            Ok((kind, default, base == "wipe"))
        } else {
            Err(INVALID)
        };
    }
    let (subtype, reverse) = match base {
        "split" => {
            let mut axis = None;
            let mut inward = None;
            for token in direction.split('-') {
                match token {
                    "h" | "horz" | "horiz" | "horizontal" if axis.is_none() => {
                        axis = Some("horizontal")
                    },
                    "v" | "vert" | "vertical" if axis.is_none() => axis = Some("vertical"),
                    "in" | "out" if inward.is_none() => inward = Some(token == "in"),
                    _ => return Err(INVALID),
                }
            }
            (axis.unwrap_or(default), inward.unwrap_or(true))
        },
        "wipe" => match direction {
            "l" | "left" => ("leftToRight", true),
            "r" | "right" => ("leftToRight", false),
            "u" | "up" => ("topToBottom", true),
            "d" | "down" => ("topToBottom", false),
            _ => return Err(INVALID),
        },
        "push" | "cover" => {
            let side = match direction {
                "l" | "left" => "fromLeft",
                "r" | "right" => "fromRight",
                "u" | "up" => "fromBottom",
                "d" | "down" => "fromTop",
                "lu" | "leftup" | "upleft" if base == "cover" => "fromBottomRight",
                "ru" | "rightup" | "upright" if base == "cover" => "fromBottomLeft",
                "ld" | "leftdown" | "downleft" if base == "cover" => "fromTopRight",
                "rd" | "rightdown" | "downright" if base == "cover" => "fromTopLeft",
                _ => return Err(INVALID),
            };
            (side, false)
        },
        _ => return Err(INVALID),
    };
    Ok((kind, subtype, reverse))
}
