use super::{Color, Length, Props, paragraph_frame};

pub(super) fn revision_value(key: &str) -> Option<&'static str> {
    match key {
        "revision.author" => Some("Ada"),
        "revision.date" => Some("2026-05-25T10:20:00Z"),
        "revision.id" => Some("70"),
        "revision.type" => Some("format"),
        _ => None,
    }
}

/// Every writable paragraph/run registry row gets a non-default value.  This
/// keeps the capability report and the handler table coupled: adding a
/// writable row without a working conversion makes this test fail at the
/// named property instead of silently advertising an inert setter.
pub(super) fn sample_props(kind: &str, key: &'static str) -> Props<'static> {
    if let Some(value) = revision_value(key) {
        let change = if kind == "paragraph" {
            ("align", "right")
        } else {
            ("bold", "true")
        };
        return Props::from_wire([change, (key, value)]);
    }
    if kind == "paragraph" {
        return match key {
            "text" => Props::new().with(litchi_ops::Key::wire(key), "live paragraph"),
            // `styleId` and `styleName` write the style too.
            "style" | "styleId" | "styleName" => {
                Props::new().with(litchi_ops::Key::wire(key), "Title")
            },
            _ if key == "border" || key.starts_with("border.") || key.starts_with("pbdr.") => {
                Props::new().with(litchi_ops::Key::wire(key), "double;12;226699;3")
            },
            "shading" | "fill" | "shading.fill" | "shading.color" | "shading.foreground" => {
                Props::new().with(litchi_ops::Key::wire(key), Color::rgb(34, 102, 153))
            },
            "shading.val" => Props::new().with(litchi_ops::Key::wire(key), "pct20"),
            "shading.pattern" => Props::new().with(litchi_ops::Key::wire(key), 4),
            "shd" => Props::new().with(litchi_ops::Key::wire(key), "pct20;226699;990011"),
            "align" => Props::new().with(litchi_ops::Key::wire(key), "right"),
            "spaceBefore" | "spaceAfter" => {
                Props::new().with(litchi_ops::Key::wire(key), Length::from_points(6))
            },
            "lineSpacing" => Props::new().with(litchi_ops::Key::wire(key), "1.15x"),
            "lineRule" => Props::new().with(litchi_ops::Key::wire(key), "exact"),
            "spaceBeforeLines" | "spaceAfterLines" => {
                Props::new().with(litchi_ops::Key::wire(key), 1)
            },
            "spaceBeforeAuto" | "spaceAfterAuto" => {
                Props::new().with(litchi_ops::Key::wire(key), true)
            },
            "firstLineIndent" | "hangingIndent" | "indent" | "rightIndent" => {
                Props::new().with(litchi_ops::Key::wire(key), Length::from_points(1))
            },
            "firstLineChars" | "hangingChars" | "leftChars" | "rightChars" => {
                Props::new().with(litchi_ops::Key::wire(key), 1)
            },
            "tabs" => Props::new().with(litchi_ops::Key::wire(key), "720,1440"),
            "textAlignment" => Props::new().with(litchi_ops::Key::wire(key), "center"),
            "textDirection" => Props::new().with(litchi_ops::Key::wire(key), "tbRl"),
            "textboxTightWrap" => Props::new().with(litchi_ops::Key::wire(key), "allLines"),
            _ if key.starts_with("framePr.") => paragraph_frame::sample(key),
            "markRPr.kern" => Props::new().with(litchi_ops::Key::wire(key), 22),
            "markRPr.rtl"
            | "suppressLineNumbers"
            | "suppressAutoHyphens"
            | "kinsoku"
            | "wordWrap"
            | "overflowPunct"
            | "topLinePunct"
            | "autoSpaceDE"
            | "autoSpaceDN"
            | "adjustRightInd"
            | "snapToGrid"
            | "mirrorIndents"
            | "suppressOverlap"
            | "keepNext"
            | "keepLines"
            | "pageBreakBefore"
            | "widowControl" => Props::new().with(litchi_ops::Key::wire(key), true),
            "direction" => Props::new().with(litchi_ops::Key::wire(key), "rtl"),
            "contextualSpacing" => Props::new().with(litchi_ops::Key::wire(key), true),
            "numId" => Props::new().with(litchi_ops::Key::wire(key), "9"),
            "numLevel" => Props::new().with(litchi_ops::Key::wire(key), "1"),
            "outlineLvl" => Props::new().with(litchi_ops::Key::wire(key), 1),
            // Both join the paragraph to a new list, visible
            // through its numId.
            "listStyle" => Props::new().with(litchi_ops::Key::wire(key), "bullet"),
            "start" => Props::new().with(litchi_ops::Key::wire(key), 3),
            "font" | "bold" | "italic" | "size" | "color" | "underline" | "strike"
            | "highlight" | "textOutline" | "textFill" | "w14shadow" | "w14glow"
            | "w14reflection" => sample_run_props(key),
            // These a paragraph also reads, when all its runs agree.
            "font.latin" | "font.ea" | "font.cs" | "font.asciiTheme" | "font.hAnsiTheme"
            | "font.eaTheme" | "font.csTheme" | "size.cs" | "bold.cs" | "italic.cs"
            | "underline.color" | "rStyle" => sample_run_props(key),
            _ if key.starts_with("markRPr.") => sample_run_props(key),
            _ => panic!("unhandled writable DOCX paragraph property {key}"),
        };
    }
    assert_eq!(
        kind, "run",
        "the liveness table only covers paragraph and run"
    );
    sample_run_props(key)
}

fn sample_run_props(key: &'static str) -> Props<'static> {
    match key.strip_prefix("markRPr.").unwrap_or(key) {
        "text" => Props::new().with(litchi_ops::Key::wire(key), "live run"),
        "kern" => Props::new().with(litchi_ops::Key::wire(key), 28),
        "em" => Props::new().with(litchi_ops::Key::wire(key), "dot"),
        "vertAlign" => Props::new().with(litchi_ops::Key::wire(key), "sub"),
        "bdr" => Props::new().with(litchi_ops::Key::wire(key), "single;8;667788"),
        "textOutline" => Props::new().with(litchi_ops::Key::wire(key), "1pt;#FF0000"),
        "textFill" => Props::new().with(litchi_ops::Key::wire(key), "#FF0000;#0000FF;90"),
        "w14shadow" => Props::new().with(litchi_ops::Key::wire(key), "#000000;4;45;3;40"),
        "w14glow" => Props::new().with(litchi_ops::Key::wire(key), "#4472C4;8;75"),
        "w14reflection" => Props::new().with(litchi_ops::Key::wire(key), "half"),
        "fill" | "shading" => Props::new().with(litchi_ops::Key::wire(key), "#112233"),
        "rtl" | "snapToGrid" | "specVanish" => Props::new().with(litchi_ops::Key::wire(key), true),
        "font" | "font.latin" | "font.ascii" | "font.hAnsi" | "font.ea" | "font.cs" => {
            Props::new().with(litchi_ops::Key::wire(key), "Arial")
        },
        "font.asciiTheme" | "font.hAnsiTheme" | "font.eaTheme" | "font.csTheme" => {
            Props::new().with(litchi_ops::Key::wire(key), "minorAscii")
        },
        "font.hint" => Props::new().with(litchi_ops::Key::wire(key), "default"),
        "lang.latin" | "lang.ea" | "lang.cs" => {
            Props::new().with(litchi_ops::Key::wire(key), "en-US")
        },
        "size" | "size.cs" => {
            Props::new().with(litchi_ops::Key::wire(key), Length::from_points(14))
        },
        "bold" | "italic" | "bold.cs" | "italic.cs" | "strike" | "caps" | "smallcaps"
        | "dstrike" | "vanish" | "outline" | "shadow" | "emboss" | "imprint" | "noproof"
        | "superscript" | "subscript" => Props::new().with(litchi_ops::Key::wire(key), true),
        "color" | "underline.color" => {
            Props::new().with(litchi_ops::Key::wire(key), Color::rgb(0x1F, 0x4E, 0x79))
        },
        "underline" => Props::new().with(litchi_ops::Key::wire(key), "single"),
        "highlight" => Props::new().with(litchi_ops::Key::wire(key), "yellow"),
        "direction" => Props::new().with(litchi_ops::Key::wire(key), "rtl"),
        "position" | "charSpacing" => {
            Props::new().with(litchi_ops::Key::wire(key), Length::from_points(1))
        },
        "rStyle" => Props::new().with(litchi_ops::Key::wire(key), "Emphasis"),
        _ => panic!("unhandled writable DOCX run property {key}"),
    }
}
