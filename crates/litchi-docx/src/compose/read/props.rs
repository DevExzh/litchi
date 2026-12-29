//! WordprocessingML property containers as model values.

use std::collections::HashMap;

use litchi_core::RGBColor;

use super::dom::Node;
use crate::compose::lang;
use crate::compose::model::{
    Border, CellMargins, CellProps, CellTextDirection, CellVerticalAlign, Columns, DocumentGrid,
    FontHint, LineNumberRestart, LineNumbering, LineSpacing, NumberingRef, ParaProps,
    ParagraphBorders, RowHeight, RowProps, RunProps, SectionProps, SectionStart,
    SectionVerticalAlign, Shading, TabAlignment, TabLeader, TabStop, TableAlignment, TableBorders,
    TableProps, VerticalAlign, VerticalMerge, Width,
};
use crate::compose::notice::{Aspect, Cause, Place, Recorder};
use crate::compose::parse_hex;
use crate::compose::vocab;

/// Style and list identifiers to model indices.
pub(super) struct Ids {
    pub(super) styles: HashMap<String, usize>,
    pub(super) lists: HashMap<u32, usize>,
    pub(super) theme: super::theme::ThemeFonts,
    pub(super) unread: super::unread::Unread,
}

/// An on/off property: present without `w:val`, or with a true value.
pub(super) fn toggle(node: Node<'_>, name: &str) -> Option<bool> {
    node.child(name).map(enabled)
}

pub(super) fn enabled(element: Node<'_>) -> bool {
    !matches!(element.attr("val"), Some("0" | "false" | "off"))
}

// Match each direct child once. Choose the first occurrence before
// decoding it, even if that occurrence has no usable value.
macro_rules! properties {
    ($parent:expr, $other:expr; $($key:literal => $slot:ident),+ $(,)?) => {
        $(let mut $slot = None;)+
        for child in $parent.elements() {
            match child.name() {
                $($key => { $slot.get_or_insert(child); },)+
                _ => $other(child),
            }
        }
    };
}

fn val(element: Node<'_>) -> Option<&str> {
    element.attr("val")
}

fn number<T: std::str::FromStr>(value: Option<&str>) -> Option<T> {
    value?.trim().parse().ok()
}

pub(super) fn color(value: Option<&str>) -> Option<Option<RGBColor>> {
    match value? {
        "auto" => Some(None),
        hex => parse_hex(hex).map(Some),
    }
}

/// A border element. A line that is switched off hides that of a style.
pub(super) fn border(node: Option<Node<'_>>) -> Option<Border> {
    let node = node?;
    let style = vocab::parse_border(node.attr("val")?)?;
    if style == crate::compose::model::BorderStyle::None {
        return Some(Border {
            style,
            width: 0,
            space: 0,
            color: None,
            shadow: false,
        });
    }
    Some(Border {
        style,
        width: number(node.attr("sz")).unwrap_or(4),
        space: number(node.attr("space")).unwrap_or(0),
        color: color(node.attr("color")).flatten(),
        shadow: matches!(node.attr("shadow"), Some("1" | "true" | "on")),
    })
}

/// A `w:shd` element.
pub(super) fn shading(node: Option<Node<'_>>) -> Option<Shading> {
    let node = node?;
    use crate::compose::model::ShadingPattern;
    // A disabled or unrecognised pattern must never activate a dormant fill.
    let pattern = node
        .attr("val")
        .and_then(vocab::parse_shading)
        .unwrap_or(ShadingPattern::NIL);
    if pattern == ShadingPattern::NIL {
        return Some(Shading {
            color: None,
            fill: None,
            pattern,
        });
    }
    Some(Shading {
        color: color(node.attr("color")).flatten(),
        fill: color(node.attr("fill")).flatten(),
        pattern,
    })
}

/// A `w:rPr`.
pub(super) fn run(node: Option<Node<'_>>, ids: &Ids) -> RunProps {
    let Some(node) = node else {
        return RunProps::default();
    };
    let other = |child| ids.unread.element(Aspect::CharacterFormatting, child);
    properties!(node, other;
        "b" => bold,
        "bCs" => bold_cs,
        "i" => italic,
        "iCs" => italic_cs,
        "caps" => caps,
        "smallCaps" => small_caps,
        "strike" => strike,
        "dstrike" => double_strike,
        "outline" => outline,
        "shadow" => shadow,
        "emboss" => emboss,
        "imprint" => imprint,
        "noProof" => no_proof,
        "vanish" => hidden,
        "specVanish" => special_vanish,
        "rtl" => right_to_left,
        "cs" => complex_script,
        "rStyle" => style,
        "color" => foreground,
        "spacing" => spacing,
        "w" => scale,
        "kern" => kerning,
        "position" => position,
        "sz" => size,
        "szCs" => size_cs,
        "highlight" => highlight,
        "bdr" => line_border,
        "shd" => fill,
        "u" => underline,
        "em" => emphasis,
        "vertAlign" => vertical,
        "rFonts" => fonts,
        "lang" => language,
    );
    // The text effect of later Word versions has the name of the plain shadow.
    let effect = shadow.filter(|node| node.any_attr(|name| name == "blurRad"));
    if let Some(effect) = effect {
        other(effect);
        shadow = None;
    }
    let mut props = RunProps {
        style: style
            .and_then(val)
            .and_then(|id| ids.styles.get(id).copied()),
        bold: bold.map(enabled),
        bold_cs: bold_cs.map(enabled),
        italic: italic.map(enabled),
        italic_cs: italic_cs.map(enabled),
        caps: caps.map(enabled),
        small_caps: small_caps.map(enabled),
        strike: strike.map(enabled),
        double_strike: double_strike.map(enabled),
        outline: outline.map(enabled),
        shadow: shadow.map(enabled),
        emboss: emboss.map(enabled),
        imprint: imprint.map(enabled),
        no_proof: no_proof.map(enabled),
        hidden: hidden.map(enabled),
        special_vanish: special_vanish.map(enabled),
        right_to_left: right_to_left.map(enabled),
        complex_script: complex_script.map(enabled),
        color: color(foreground.and_then(val)),
        spacing: number(spacing.and_then(val)),
        scale: number(scale.and_then(val)),
        kerning: number(kerning.and_then(val)),
        position: number(position.and_then(val)),
        size: number(size.and_then(val)),
        size_cs: number(size_cs.and_then(val)),
        highlight: highlight.and_then(val).and_then(vocab::parse_highlight),
        border: border(line_border),
        shading: shading(fill),
        ..RunProps::default()
    };
    if let Some(underline) = underline {
        props.underline = underline.attr("val").and_then(vocab::parse_underline);
        props.underline_color = color(underline.attr("color")).flatten();
    }
    props.emphasis = emphasis.and_then(val).map(|value| match value {
        "dot" => crate::compose::model::Emphasis::Dot,
        "comma" => crate::compose::model::Emphasis::Comma,
        "circle" => crate::compose::model::Emphasis::Circle,
        "underDot" => crate::compose::model::Emphasis::UnderDot,
        _ => crate::compose::model::Emphasis::None,
    });
    props.vertical = vertical.and_then(val).map(|value| match value {
        "superscript" => VerticalAlign::Superscript,
        "subscript" => VerticalAlign::Subscript,
        _ => VerticalAlign::Baseline,
    });
    if let Some(fonts) = fonts {
        // A theme slot replaces the font named beside it.
        let themed = !ids.theme.is_empty() && fonts.any_attr(|name| name.ends_with("heme"));
        let font = |name, slot| {
            themed
                .then(|| fonts.attr(slot))
                .flatten()
                .and_then(|slot| ids.theme.font(slot))
                .or_else(|| fonts.attr(name))
                .map(str::to_owned)
        };
        props.fonts.ascii = font("ascii", "asciiTheme");
        props.fonts.high_ansi = font("hAnsi", "hAnsiTheme");
        props.fonts.east_asia = font("eastAsia", "eastAsiaTheme");
        props.fonts.complex_script = font("cs", "cstheme");
        props.fonts.hint = fonts.attr("hint").map(|hint| match hint {
            "eastAsia" => FontHint::EastAsia,
            "cs" => FontHint::ComplexScript,
            _ => FontHint::Default,
        });
    }
    if let Some(language) = language {
        props.language.latin = language.attr("val").and_then(lang::language_id);
        props.language.east_asia = language.attr("eastAsia").and_then(lang::language_id);
        props.language.bidi = language.attr("bidi").and_then(lang::language_id);
    }
    props
}

/// A `w:numPr`. List 0 switches numbering off.
pub(super) fn numbering_ref(node: Node<'_>, ids: &Ids) -> Option<NumberingRef> {
    let level = number(node.child_val("ilvl")).unwrap_or(0u8).min(8);
    let instance = match number(node.child_val("numId"))? {
        0 => None,
        id => Some(*ids.lists.get(&id)?),
    };
    Some(NumberingRef { instance, level })
}

/// A `w:pPr`.
pub(super) fn paragraph(node: Option<Node<'_>>, ids: &Ids) -> ParaProps {
    let Some(node) = node else {
        return ParaProps::default();
    };
    let other = |child| ids.unread.element(Aspect::ParagraphFormatting, child);
    properties!(node, other;
        "keepNext" => keep_next,
        "keepLines" => keep_lines,
        "pageBreakBefore" => page_break_before,
        "widowControl" => widow_control,
        "suppressLineNumbers" => suppress_line_numbers,
        "suppressAutoHyphens" => suppress_auto_hyphens,
        "kinsoku" => kinsoku,
        "wordWrap" => word_wrap,
        "overflowPunct" => overflow_punctuation,
        "topLinePunct" => top_line_punctuation,
        "autoSpaceDE" => auto_space_east_asian_latin,
        "autoSpaceDN" => auto_space_east_asian_numbers,
        "bidi" => bidi,
        "contextualSpacing" => contextual_spacing,
        "mirrorIndents" => mirror_indents,
        "pStyle" => style,
        "jc" => alignment,
        "outlineLvl" => level,
        "shd" => fill,
        "numPr" => numbering,
        "pBdr" => borders,
        "tabs" => tabs,
        "spacing" => spacing,
        "ind" => indent,
    );
    let mut props = ParaProps {
        style: style
            .and_then(val)
            .and_then(|id| ids.styles.get(id).copied()),
        keep_next: keep_next.map(enabled),
        keep_lines: keep_lines.map(enabled),
        page_break_before: page_break_before.map(enabled),
        widow_control: widow_control.map(enabled),
        suppress_line_numbers: suppress_line_numbers.map(enabled),
        suppress_auto_hyphens: suppress_auto_hyphens.map(enabled),
        kinsoku: kinsoku.map(enabled),
        word_wrap: word_wrap.map(enabled),
        overflow_punctuation: overflow_punctuation.map(enabled),
        top_line_punctuation: top_line_punctuation.map(enabled),
        auto_space_east_asian_latin: auto_space_east_asian_latin.map(enabled),
        auto_space_east_asian_numbers: auto_space_east_asian_numbers.map(enabled),
        bidi: bidi.map(enabled),
        contextual_spacing: contextual_spacing.map(enabled),
        mirror_indents: mirror_indents.map(enabled),
        alignment: alignment.and_then(val).and_then(vocab::parse_alignment),
        outline_level: number::<u8>(level.and_then(val)).filter(|level| *level < 9),
        shading: shading(fill),
        ..ParaProps::default()
    };
    props.numbering = numbering.and_then(|node| numbering_ref(node, ids));
    if let Some(borders) = borders {
        props.borders = ParagraphBorders {
            top: border(borders.child("top")),
            left: border(borders.child("left").or_else(|| borders.child("start"))),
            bottom: border(borders.child("bottom")),
            right: border(borders.child("right").or_else(|| borders.child("end"))),
            between: border(borders.child("between")),
            bar: border(borders.child("bar")),
        };
    }
    if let Some(tabs) = tabs {
        for tab in tabs.children_named("tab") {
            let Some(position) = number(tab.attr("pos")) else {
                continue;
            };
            let alignment = match tab.attr("val").unwrap_or("left") {
                "center" => TabAlignment::Center,
                "right" | "end" => TabAlignment::Right,
                "decimal" => TabAlignment::Decimal,
                "bar" => TabAlignment::Bar,
                "clear" => TabAlignment::Clear,
                _ => TabAlignment::Left,
            };
            let leader = match tab.attr("leader").unwrap_or("none") {
                "dot" => TabLeader::Dot,
                "hyphen" => TabLeader::Hyphen,
                "underscore" => TabLeader::Underscore,
                "heavy" => TabLeader::Heavy,
                "middleDot" => TabLeader::MiddleDot,
                _ => TabLeader::None,
            };
            props.tabs.push(TabStop {
                position,
                alignment,
                leader,
            });
        }
    }
    if let Some(spacing) = spacing {
        props.space_before = number(spacing.attr("before"));
        props.space_after = number(spacing.attr("after"));
        props.space_before_lines = number(spacing.attr("beforeLines"));
        props.space_after_lines = number(spacing.attr("afterLines"));
        props.space_before_auto = spacing
            .attr("beforeAutospacing")
            .map(|value| matches!(value, "1" | "true" | "on"));
        props.space_after_auto = spacing
            .attr("afterAutospacing")
            .map(|value| matches!(value, "1" | "true" | "on"));
        if let Some(line) = number::<i32>(spacing.attr("line")) {
            let line = u16::try_from(line.unsigned_abs()).unwrap_or(u16::MAX);
            props.line_spacing = Some(match spacing.attr("lineRule").unwrap_or("auto") {
                "exact" => LineSpacing::Exact(line),
                "atLeast" => LineSpacing::AtLeast(line),
                _ => LineSpacing::Auto(line),
            });
        }
    }
    if let Some(indent) = indent {
        props.indent_left = number(indent.attr("left").or_else(|| indent.attr("start")));
        props.indent_right = number(indent.attr("right").or_else(|| indent.attr("end")));
        props.indent_left_chars = number(
            indent
                .attr("leftChars")
                .or_else(|| indent.attr("startChars")),
        );
        props.indent_right_chars = number(
            indent
                .attr("rightChars")
                .or_else(|| indent.attr("endChars")),
        );
        if let Some(hanging) = number::<i32>(indent.attr("hanging")) {
            props.indent_first_line = Some(-hanging);
        } else {
            props.indent_first_line = number(indent.attr("firstLine"));
        }
        if let Some(hanging) = number::<i32>(indent.attr("hangingChars")) {
            props.indent_first_line_chars = Some(-hanging);
        } else {
            props.indent_first_line_chars = number(indent.attr("firstLineChars"));
        }
    }
    props
}

fn width(node: Option<Node<'_>>) -> Option<Width> {
    let node = node?;
    let value: i32 = number(node.attr("w")).unwrap_or(0);
    Some(match node.attr("type").unwrap_or("dxa") {
        "auto" | "nil" => Width::Auto,
        "pct" => Width::Percent(value),
        _ => Width::Twips(value),
    })
}

pub(super) fn twips_width(node: Option<Node<'_>>) -> Option<i32> {
    match width(node)? {
        Width::Twips(value) => Some(value),
        Width::Auto | Width::Percent(_) => None,
    }
}

pub(super) fn table_borders(node: Option<Node<'_>>) -> TableBorders {
    let Some(node) = node else {
        return TableBorders::default();
    };
    // Word keeps the line of the table where a cell states `none`; only
    // `nil` switches it off.
    let cell = node.name() == "tcBorders";
    let line = |line: Option<Node<'_>>| {
        border(line.filter(|line| !(cell && line.attr("val") == Some("none"))))
    };
    TableBorders {
        top: line(node.child("top")),
        left: line(node.child("left").or_else(|| node.child("start"))),
        bottom: line(node.child("bottom")),
        right: line(node.child("right").or_else(|| node.child("end"))),
        inside_horizontal: line(node.child("insideH")),
        inside_vertical: line(node.child("insideV")),
    }
}

pub(super) fn margins(node: Option<Node<'_>>) -> CellMargins {
    let Some(node) = node else {
        return CellMargins::default();
    };
    CellMargins {
        top: twips_width(node.child("top")),
        left: twips_width(node.child("left").or_else(|| node.child("start"))),
        bottom: twips_width(node.child("bottom")),
        right: twips_width(node.child("right").or_else(|| node.child("end"))),
    }
}

pub(super) fn table_alignment(value: &str) -> Option<TableAlignment> {
    match value {
        "center" => Some(TableAlignment::Center),
        "left" | "start" => Some(TableAlignment::Left),
        "right" | "end" => Some(TableAlignment::Right),
        _ => None,
    }
}

/// A `w:tblPr`.
pub(super) fn table(node: Option<Node<'_>>, ids: &Ids) -> TableProps {
    let Some(node) = node else {
        return TableProps::default();
    };
    ids.unread.all(Aspect::Tables, node);
    TableProps {
        style: node
            .child_val("tblStyle")
            .and_then(|id| ids.styles.get(id).copied()),
        width: width(node.child("tblW")),
        alignment: node.child_val("jc").and_then(table_alignment),
        indent: twips_width(node.child("tblInd")),
        borders: table_borders(node.child("tblBorders")),
        cell_margins: margins(node.child("tblCellMar")),
        cell_spacing: twips_width(node.child("tblCellSpacing")),
        fixed_layout: node
            .child("tblLayout")
            .and_then(|layout| layout.attr("type"))
            == Some("fixed"),
        bidi_visual: toggle(node, "bidiVisual").unwrap_or(false),
        // Word paints tcPr/shd. A shd on tblPr or tblPrEx is not a cell fill.
        shading: None,
    }
}

/// A `w:trPr`.
pub(super) fn row(node: Option<Node<'_>>, ids: &Ids) -> RowProps {
    let Some(node) = node else {
        return RowProps::default();
    };
    ids.unread.all(Aspect::Tables, node);
    RowProps {
        height: node.child("trHeight").and_then(|height| {
            let value = number(height.attr("val"))?;
            Some(match height.attr("hRule") {
                Some("exact") => RowHeight::Exact(value),
                _ => RowHeight::AtLeast(value),
            })
        }),
        header: toggle(node, "tblHeader").unwrap_or(false),
        cant_split: toggle(node, "cantSplit").unwrap_or(false),
    }
}

/// A `w:tcPr`.
pub(super) fn cell(node: Option<Node<'_>>, ids: &Ids) -> CellProps {
    let Some(node) = node else {
        return CellProps {
            grid_span: 1,
            ..CellProps::default()
        };
    };
    ids.unread.all(Aspect::Tables, node);
    CellProps {
        width: twips_width(node.child("tcW")),
        grid_span: number(node.child_val("gridSpan")).unwrap_or(1u16).max(1),
        vertical_merge: node.child("vMerge").map(|merge| match merge.attr("val") {
            Some("restart") => VerticalMerge::Restart,
            _ => VerticalMerge::Continue,
        }),
        borders: table_borders(node.child("tcBorders")),
        shading: shading(node.child("shd")),
        vertical_align: vertical_align(node),
        margins: margins(node.child("tcMar")),
        no_wrap: toggle(node, "noWrap").unwrap_or(false),
        fit_text: toggle(node, "tcFitText").unwrap_or(false),
        text_direction: node.child_val("textDirection").and_then(text_direction),
    }
}

pub(super) fn vertical_align(node: Node<'_>) -> Option<CellVerticalAlign> {
    node.child_val("vAlign").and_then(|value| match value {
        "center" => Some(CellVerticalAlign::Center),
        "bottom" => Some(CellVerticalAlign::Bottom),
        "top" => Some(CellVerticalAlign::Top),
        _ => None,
    })
}

fn text_direction(value: &str) -> Option<CellTextDirection> {
    Some(match value {
        "lrTb" => CellTextDirection::LeftToRightTopToBottom,
        "tbRl" => CellTextDirection::TopToBottomRightToLeft,
        "btLr" => CellTextDirection::BottomToTopLeftToRight,
        "lrTbV" => CellTextDirection::LeftToRightTopToBottomRotated,
        "tbRlV" => CellTextDirection::TopToBottomRightToLeftRotated,
        "tbLrV" => CellTextDirection::TopToBottomLeftToRightRotated,
        _ => return None,
    })
}

/// A `w:sectPr`, without its header and footer references.
pub(super) fn section(
    node: Node<'_>,
    index: usize,
    ids: &Ids,
    recorder: &mut Recorder,
) -> crate::Result<SectionProps> {
    ids.unread.all(Aspect::Sections, node);
    let mut props = SectionProps::default();
    if let Some(kind) = node.child_val("type") {
        props.start = match kind {
            "continuous" => SectionStart::Continuous,
            "nextColumn" => SectionStart::NewColumn,
            "evenPage" => SectionStart::EvenPage,
            "oddPage" => SectionStart::OddPage,
            _ => SectionStart::NewPage,
        };
    }
    if let Some(size) = node.child("pgSz") {
        props.page_width = number(size.attr("w")).unwrap_or(props.page_width);
        props.page_height = number(size.attr("h")).unwrap_or(props.page_height);
        props.landscape = size.attr("orient") == Some("landscape");
    }
    if let Some(margins) = node.child("pgMar") {
        props.margin_top = number(margins.attr("top")).unwrap_or(props.margin_top);
        props.margin_bottom = number(margins.attr("bottom")).unwrap_or(props.margin_bottom);
        props.margin_left = number(margins.attr("left")).unwrap_or(props.margin_left);
        props.margin_right = number(margins.attr("right")).unwrap_or(props.margin_right);
        props.gutter = number(margins.attr("gutter")).unwrap_or(0);
        props.header_distance = number(margins.attr("header")).unwrap_or(props.header_distance);
        props.footer_distance = number(margins.attr("footer")).unwrap_or(props.footer_distance);
    }
    if let Some(columns) = node.child("cols") {
        let explicit: Vec<(u32, u32)> = columns
            .children_named("col")
            .map(|column| {
                (
                    number(column.attr("w")).unwrap_or(0),
                    number(column.attr("space")).unwrap_or(0),
                )
            })
            .collect();
        props.columns = Columns {
            count: number(columns.attr("num")).unwrap_or(1u16).max(1),
            space: number(columns.attr("space")).unwrap_or(720),
            separator: matches!(columns.attr("sep"), Some("1" | "true" | "on")),
            explicit: if columns.attr("equalWidth") == Some("0") {
                explicit
            } else {
                Vec::new()
            },
        };
    }
    props.title_page = toggle(node, "titlePg").unwrap_or(false);
    props.right_to_left = toggle(node, "bidi").unwrap_or(false);
    props.vertical_align = match node.child_val("vAlign") {
        Some("center") => SectionVerticalAlign::Center,
        Some("both") => SectionVerticalAlign::Justify,
        Some("bottom") => SectionVerticalAlign::Bottom,
        _ => SectionVerticalAlign::Top,
    };
    if let Some(numbering) = node.child("pgNumType") {
        let start = numbering.attr("start");
        let format = numbering.attr("fmt");
        props.page_number_start = number(start);
        props.page_number_format = format.and_then(vocab::parse_number_format);
        // Only omission requests the default. Surface every explicit value
        // the model cannot carry before the writer applies that default.
        if start.is_some() && props.page_number_start.is_none() {
            recorder.dropped(
                Aspect::Sections,
                Place::Section { index },
                Cause::NotRepresentable,
            )?;
        }
        if format.is_some() && props.page_number_format.is_none() {
            recorder.dropped(
                Aspect::Sections,
                Place::Section { index },
                Cause::NotRepresentable,
            )?;
        }
    }
    if let Some(numbering) = node.child("lnNumType") {
        props.line_numbering = Some(LineNumbering {
            count_by: number(numbering.attr("countBy")).unwrap_or(1),
            start: number(numbering.attr("start"))
                .unwrap_or(0u16)
                .saturating_add(1),
            distance: number(numbering.attr("distance")).unwrap_or(0),
            restart: match numbering.attr("restart") {
                Some("newSection") => LineNumberRestart::EachSection,
                Some("continuous") => LineNumberRestart::Continuous,
                _ => LineNumberRestart::EachPage,
            },
        });
    }
    props.text_direction = node.child_val("textDirection").and_then(text_direction);
    let grid = node.child("docGrid");
    props.line_pitch = grid.and_then(|grid| number(grid.attr("linePitch")));
    props.document_grid = match grid.and_then(|grid| grid.attr("type")) {
        Some("lines") => DocumentGrid::Lines,
        Some("linesAndChars") => DocumentGrid::LinesAndCharacters,
        Some("snapToChars") => DocumentGrid::SnapToCharacters,
        _ => DocumentGrid::None,
    };
    Ok(props)
}

#[test]
fn repeated_properties_keep_the_first_even_if_its_value_is_missing() {
    let ids = Ids {
        styles: HashMap::new(),
        lists: HashMap::new(),
        theme: Default::default(),
        unread: Default::default(),
    };
    let tree = super::dom::parse(br#"<root><rPr><b val="0"/><b/><sz/><sz val="12"/><rFonts ascii="a"/><rFonts ascii="b"/></rPr><pPr><jc/><jc val="left"/><keepNext/><keepNext val="0"/></pPr></root>"#).unwrap();
    let run = run(tree.root().child("rPr"), &ids);
    assert_eq!(run.bold, Some(false));
    assert_eq!(run.size, None);
    assert_eq!(run.fonts.ascii.as_deref(), Some("a"));
    let paragraph = paragraph(tree.root().child("pPr"), &ids);
    assert_eq!(paragraph.alignment, None);
    assert_eq!(paragraph.keep_next, Some(true));
}
