//! Identify playback settings the slide model does not carry to PPT.

use super::Element;
use std::collections::HashMap;

type Settings = Vec<&'static str>;

fn add(settings: &mut Settings, name: &'static str) {
    if !settings.contains(&name) {
        settings.push(name);
    }
}

fn attributes(node: &Element, keys: &[(&str, &'static str)], settings: &mut Settings) {
    for &(key, name) in keys {
        if node.attr(key).is_some() {
            add(settings, name);
        }
    }
}

pub(super) fn picture(media: &Element, settings: &mut Settings) {
    if let Some(trim) = media.child("trim") {
        attributes(trim, &[("st", "trimStart"), ("end", "trimEnd")], settings);
    }
    if let Some(fade) = media.child("fade") {
        attributes(fade, &[("in", "fadeIn"), ("out", "fadeOut")], settings);
    }
    if media.path(&["bmkLst", "bmk"]).is_some() {
        add(settings, "bookmarks");
    }
}

fn target(node: &Element) -> Option<u32> {
    node.path(&["tgtEl", "spTgt"])?.attr("spid")?.parse().ok()
}

// PowerPoint stores automatic starts as commands in the main sequence,
// separate from the audio time node. Join both by the source shape ID.
pub(super) fn timing(
    node: &Element,
    main: bool,
    click: bool,
    by_shape: &mut HashMap<u32, Settings>,
) {
    let kind = node.attr("nodeType");
    let main = main || kind == Some("mainSeq");
    let click = click || kind == Some("clickEffect");
    if node.name == "audio"
        && let Some(media) = node.child("cMediaNode")
        && let Some(id) = target(media)
    {
        let settings = by_shape.entry(id).or_default();
        attributes(node, &[("isNarration", "narration")], settings);
        attributes(
            media,
            &[
                ("vol", "volume"),
                ("mute", "mute"),
                ("numSld", "numSld"),
                ("showWhenStopped", "showWhenStopped"),
            ],
            settings,
        );
        if let Some(time) = media.child("cTn") {
            attributes(
                time,
                &[
                    ("repeatCount", "loop"),
                    ("repeatDur", "loop"),
                    ("dur", "duration"),
                    ("spd", "speed"),
                    ("autoRev", "autoReverse"),
                    ("fill", "fill"),
                    ("restart", "restart"),
                    ("accel", "acceleration"),
                    ("decel", "deceleration"),
                ],
                settings,
            );
        }
    }
    if node.name == "cmd"
        && let Some(command) = node.attr("cmd")
        && let Some(id) = node.child("cBhvr").and_then(target)
    {
        let name = match command {
            cmd if cmd.starts_with("playFrom") || cmd == "play" => {
                if cmd.starts_with("playFrom") {
                    add(by_shape.entry(id).or_default(), "playFrom");
                }
                if main && !click {
                    "autoPlay"
                } else {
                    "play command"
                }
            },
            "pause" => "pause",
            "stop" => "stop",
            "togglePause" => "togglePause",
            _ => return,
        };
        add(by_shape.entry(id).or_default(), name);
    }
    for child in &node.children {
        timing(child, main, click, by_shape);
    }
}
