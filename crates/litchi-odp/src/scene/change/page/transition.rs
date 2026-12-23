//! Presentation transition presets and their SMIL direction components.
use super::PageSettings;

static PRESETS: &[(&str, &str, &str)] = &[
    ("none", "", ""),
    ("fade", "fade", "crossfade"),
    ("wipe", "barWipe", "leftToRight"),
    ("push", "pushWipe", "fromLeft"),
    ("cover", "slideWipe", "fromLeft"),
    ("pull", "slideWipe", "fromRight"),
    ("comb", "pushWipe", "combHorizontal"),
    ("split", "barnDoorWipe", "horizontal"),
    ("dissolve", "dissolve", "default"),
];

// Impress uses reversed slide wipes for uncover and special push
// subtypes for comb. Only project effects we can write back.
pub(super) fn preset(
    kind: &str,
    subtype: Option<&str>,
    direction: Option<&str>,
) -> Option<&'static str> {
    let reverse = match direction {
        None | Some("forward") => false,
        Some("reverse") => true,
        _ => return None,
    };
    match (kind, subtype, reverse) {
        (
            "slideWipe",
            None
            | Some(
                "fromLeft" | "fromRight" | "fromTop" | "fromBottom" | "fromBottomRight"
                | "fromBottomLeft" | "fromTopRight" | "fromTopLeft",
            ),
            _,
        ) => Some(if reverse { "pull" } else { "cover" }),
        ("pushWipe", Some("combHorizontal" | "combVertical"), false) => Some("comb"),
        ("pushWipe", None | Some("fromLeft" | "fromRight" | "fromTop" | "fromBottom"), false) => {
            Some("push")
        },
        ("barWipe", None | Some("leftToRight" | "topToBottom"), _) => Some("wipe"),
        ("barnDoorWipe", None | Some("horizontal" | "vertical"), _) => Some("split"),
        ("fade", None | Some("crossfade"), false) => Some("fade"),
        ("dissolve", None | Some("default"), false) => Some("dissolve"),
        _ => None,
    }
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
    const INVALID: &str = "invalid ODP transition. Use none, fade, dissolve, push, cover, pull, comb, wipe or split, optionally with a direction such as push-right, wipe-up or split-vertical-in";
    let name = name.to_ascii_lowercase();
    let (base, direction) = name.split_once('-').unwrap_or((&name, ""));
    let &(_, kind, default) = PRESETS.iter().find(|p| p.0 == base).ok_or(INVALID)?;
    if direction.is_empty() {
        return if name == base {
            Ok((kind, default, matches!(base, "wipe" | "pull")))
        } else {
            Err(INVALID)
        };
    }
    let (subtype, reverse) = match base {
        "comb" => match direction {
            "h" | "horz" | "horiz" | "horizontal" => ("combHorizontal", false),
            "v" | "vert" | "vertical" => ("combVertical", false),
            _ => return Err(INVALID),
        },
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
        "push" | "cover" | "pull" => {
            let side = match direction {
                "l" | "left" => "fromLeft",
                "r" | "right" => "fromRight",
                "u" | "up" => "fromBottom",
                "d" | "down" => "fromTop",
                "lu" | "leftup" | "upleft" if base != "push" => "fromBottomRight",
                "ru" | "rightup" | "upright" if base != "push" => "fromBottomLeft",
                "ld" | "leftdown" | "downleft" if base != "push" => "fromTopRight",
                "rd" | "rightdown" | "downright" if base != "push" => "fromTopLeft",
                _ => return Err(INVALID),
            };
            (side, base == "pull")
        },
        _ => return Err(INVALID),
    };
    Ok((kind, subtype, reverse))
}
