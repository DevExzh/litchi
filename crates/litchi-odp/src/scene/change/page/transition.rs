//! Presentation transition presets and their SMIL direction components.
use super::PageSettings;

static SIDES: [&str; 8] = [
    "fromLeft",
    "fromRight",
    "fromBottom",
    "fromTop",
    "fromBottomRight",
    "fromBottomLeft",
    "fromTopRight",
    "fromTopLeft",
];
static COMB: [&str; 2] = ["combHorizontal", "combVertical"];
static AXIS: [&str; 2] = ["horizontal", "vertical"];
static WIPE: [&str; 2] = ["leftToRight", "topToBottom"];

static PRESETS: &[(&str, &str, &str)] = &[
    ("none", "", ""),
    ("fade", "fade", "crossfade"),
    ("wipe", "barWipe", WIPE[0]),
    ("push", "pushWipe", SIDES[0]),
    ("cover", "slideWipe", SIDES[0]),
    ("pull", "slideWipe", SIDES[1]),
    ("comb", "pushWipe", COMB[0]),
    ("split", "barnDoorWipe", AXIS[0]),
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
    PRESETS.iter().find_map(|&(name, effect, default)| {
        if kind != effect || kind.is_empty() {
            return None;
        }
        let sub = subtype.unwrap_or(default);
        let supported = match name {
            "pull" | "cover" => reverse == (name == "pull") && SIDES.contains(&sub),
            "push" => !reverse && SIDES[..4].contains(&sub),
            "comb" => !reverse && subtype.is_some() && COMB.contains(&sub),
            "wipe" => WIPE.contains(&sub),
            "split" => AXIS.contains(&sub),
            _ => !reverse && sub == default,
        };
        supported.then_some(name)
    })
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
            "h" | "horz" | "horiz" | "horizontal" => (COMB[0], false),
            "v" | "vert" | "vertical" => (COMB[1], false),
            _ => return Err(INVALID),
        },
        "split" => {
            let mut axis = None;
            let mut inward = None;
            for token in direction.split('-') {
                match token {
                    "h" | "horz" | "horiz" | "horizontal" if axis.is_none() => axis = Some(AXIS[0]),
                    "v" | "vert" | "vertical" if axis.is_none() => axis = Some(AXIS[1]),
                    "in" | "out" if inward.is_none() => inward = Some(token == "in"),
                    _ => return Err(INVALID),
                }
            }
            (axis.unwrap_or(default), inward.unwrap_or(true))
        },
        "wipe" => match direction {
            "l" | "left" => (WIPE[0], true),
            "r" | "right" => (WIPE[0], false),
            "u" | "up" => (WIPE[1], true),
            "d" | "down" => (WIPE[1], false),
            _ => return Err(INVALID),
        },
        "push" | "cover" | "pull" => {
            let side = match direction {
                "l" | "left" => SIDES[0],
                "r" | "right" => SIDES[1],
                "u" | "up" => SIDES[2],
                "d" | "down" => SIDES[3],
                "lu" | "leftup" | "upleft" if base != "push" => SIDES[4],
                "ru" | "rightup" | "upright" if base != "push" => SIDES[5],
                "ld" | "leftdown" | "downleft" if base != "push" => SIDES[6],
                "rd" | "rightdown" | "downright" if base != "push" => SIDES[7],
                _ => return Err(INVALID),
            };
            (side, base == "pull")
        },
        _ => return Err(INVALID),
    };
    Ok((kind, subtype, reverse))
}
