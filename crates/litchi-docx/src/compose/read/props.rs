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
}

/// An on/off property: present without `w:val`, or with a true value.
pub(super) fn toggle(node: Node<'_>, name: &str) -> Option<bool> {
    let element = node.child(name)?;
    Some(!matches!(element.attr("val"), Some("0" | "false" | "off")))
}

fn number<T: std::str::FromStr>(value: Option<&str>) -> Option<T> {
    value?.trim().parse().ok()
}

fn color(value: Option<&str>) -> Option<Option<RGBColor>> {
    match value? {
        "auto" => Some(None),
        hex => parse_hex(hex).map(Some),
    }
}

/// A border element.
pub(super) fn border(node: Option<Node<'_>>) -> Option<Border> {
    let node = node?;
    let style = vocab::parse_border(node.attr("val")?)?;
    if style == crate::compose::model::BorderStyle::None {
        return None;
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
    Some(Shading {
        color: color(node.attr("color")).flatten(),
        fill: color(node.attr("fill")).flatten(),
        pattern: node
            .attr("val")
            .and_then(vocab::parse_shading)
            .unwrap_or(crate::compose::model::ShadingPattern(0)),
    })
}

/// A `w:rPr`.
pub(super) fn run(node: Option<Node<'_>>, ids: &Ids) -> RunProps {
    let Some(node) = node else {
        return RunProps::default();
    };
    let mut props = RunProps {
        style: node
            .child_val("rStyle")
            .and_then(|id| ids.styles.get(id).copied()),
        bold: toggle(node, "b"),
        bold_cs: toggle(node, "bCs"),
        italic: toggle(node, "i"),
        italic_cs: toggle(node, "iCs"),
        caps: toggle(node, "caps"),
        small_caps: toggle(node, "smallCaps"),
        strike: toggle(node, "strike"),
        double_strike: toggle(node, "dstrike"),
        outline: toggle(node, "outline"),
        shadow: toggle(node, "shadow"),
        emboss: toggle(node, "emboss"),
        imprint: toggle(node, "imprint"),
        no_proof: toggle(node, "noProof"),
        hidden: toggle(node, "vanish"),
        special_vanish: toggle(node, "specVanish"),
        right_to_left: toggle(node, "rtl"),
        complex_script: toggle(node, "cs"),
        color: color(node.child_val("color")),
        spacing: number(node.child_val("spacing")),
        scale: number(node.child_val("w")),
        kerning: number(node.child_val("kern")),
        position: number(node.child_val("position")),
        size: number(node.child_val("sz")),
        size_cs: number(node.child_val("szCs")),
        highlight: node.child_val("highlight").and_then(vocab::parse_highlight),
        border: border(node.child("bdr")),
        shading: shading(node.child("shd")),
        ..RunProps::default()
    };
    if let Some(underline) = node.child("u") {
        props.underline = underline.attr("val").and_then(vocab::parse_underline);
        props.underline_color = color(underline.attr("color")).flatten();
    }
    props.emphasis = node.child_val("em").map(|value| match value {
        "dot" => crate::compose::model::Emphasis::Dot,
        "comma" => crate::compose::model::Emphasis::Comma,
        "circle" => crate::compose::model::Emphasis::Circle,
        "underDot" => crate::compose::model::Emphasis::UnderDot,
        _ => crate::compose::model::Emphasis::None,
    });
    props.vertical = node.child_val("vertAlign").map(|value| match value {
        "superscript" => VerticalAlign::Superscript,
        "subscript" => VerticalAlign::Subscript,
        _ => VerticalAlign::Baseline,
    });
    if let Some(fonts) = node.child("rFonts") {
        props.fonts.ascii = fonts.attr("ascii").map(str::to_owned);
        props.fonts.high_ansi = fonts.attr("hAnsi").map(str::to_owned);
        props.fonts.east_asia = fonts.attr("eastAsia").map(str::to_owned);
        props.fonts.complex_script = fonts.attr("cs").map(str::to_owned);
        props.fonts.hint = fonts.attr("hint").map(|hint| match hint {
            "eastAsia" => FontHint::EastAsia,
            "cs" => FontHint::ComplexScript,
            _ => FontHint::Default,
        });
    }
    if let Some(language) = node.child("lang") {
        props.language.latin = language.attr("val").and_then(lang::language_id);
        props.language.east_asia = language.attr("eastAsia").and_then(lang::language_id);
        props.language.bidi = language.attr("bidi").and_then(lang::language_id);
    }
    props
}

/// A `w:pPr`.
pub(super) fn paragraph(node: Option<Node<'_>>, ids: &Ids) -> ParaProps {
    let Some(node) = node else {
        return ParaProps::default();
    };
    let mut props = ParaProps {
        style: node
            .child_val("pStyle")
            .and_then(|id| ids.styles.get(id).copied()),
        keep_next: toggle(node, "keepNext"),
        keep_lines: toggle(node, "keepLines"),
        page_break_before: toggle(node, "pageBreakBefore"),
        widow_control: toggle(node, "widowControl"),
        suppress_line_numbers: toggle(node, "suppressLineNumbers"),
        suppress_auto_hyphens: toggle(node, "suppressAutoHyphens"),
        kinsoku: toggle(node, "kinsoku"),
        word_wrap: toggle(node, "wordWrap"),
        overflow_punctuation: toggle(node, "overflowPunct"),
        top_line_punctuation: toggle(node, "topLinePunct"),
        auto_space_east_asian_latin: toggle(node, "autoSpaceDE"),
        auto_space_east_asian_numbers: toggle(node, "autoSpaceDN"),
        bidi: toggle(node, "bidi"),
        contextual_spacing: toggle(node, "contextualSpacing"),
        mirror_indents: toggle(node, "mirrorIndents"),
        alignment: node.child_val("jc").and_then(vocab::parse_alignment),
        outline_level: number::<u8>(node.child_val("outlineLvl")).filter(|level| *level < 9),
        shading: shading(node.child("shd")),
        ..ParaProps::default()
    };
    if let Some(numbering) = node.child("numPr") {
        let level = number(numbering.child_val("ilvl")).unwrap_or(0u8).min(8);
        let id: Option<u32> = number(numbering.child_val("numId"));
        props.numbering = match id {
            Some(0) => Some(NumberingRef {
                instance: None,
                level,
            }),
            Some(id) => ids.lists.get(&id).map(|instance| NumberingRef {
                instance: Some(*instance),
                level,
            }),
            None => None,
        };
    }
    if let Some(borders) = node.child("pBdr") {
        props.borders = ParagraphBorders {
            top: border(borders.child("top")),
            left: border(borders.child("left").or_else(|| borders.child("start"))),
            bottom: border(borders.child("bottom")),
            right: border(borders.child("right").or_else(|| borders.child("end"))),
            between: border(borders.child("between")),
            bar: border(borders.child("bar")),
        };
    }
    if let Some(tabs) = node.child("tabs") {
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
    if let Some(spacing) = node.child("spacing") {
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
    if let Some(indent) = node.child("ind") {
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

fn twips_width(node: Option<Node<'_>>) -> Option<i32> {
    match width(node)? {
        Width::Twips(value) => Some(value),
        Width::Auto | Width::Percent(_) => None,
    }
}

fn table_borders(node: Option<Node<'_>>) -> TableBorders {
    let Some(node) = node else {
        return TableBorders::default();
    };
    TableBorders {
        top: border(node.child("top")),
        left: border(node.child("left").or_else(|| node.child("start"))),
        bottom: border(node.child("bottom")),
        right: border(node.child("right").or_else(|| node.child("end"))),
        inside_horizontal: border(node.child("insideH")),
        inside_vertical: border(node.child("insideV")),
    }
}

fn margins(node: Option<Node<'_>>) -> CellMargins {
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

/// A `w:tblPr`.
pub(super) fn table(node: Option<Node<'_>>, ids: &Ids) -> TableProps {
    let Some(node) = node else {
        return TableProps::default();
    };
    TableProps {
        style: node
            .child_val("tblStyle")
            .and_then(|id| ids.styles.get(id).copied()),
        width: width(node.child("tblW")),
        alignment: node.child_val("jc").and_then(|value| match value {
            "center" => Some(TableAlignment::Center),
            "right" | "end" => Some(TableAlignment::Right),
            _ => None,
        }),
        indent: twips_width(node.child("tblInd")),
        borders: table_borders(node.child("tblBorders")),
        cell_margins: margins(node.child("tblCellMar")),
        cell_spacing: twips_width(node.child("tblCellSpacing")),
        fixed_layout: node
            .child("tblLayout")
            .and_then(|layout| layout.attr("type"))
            == Some("fixed"),
        bidi_visual: toggle(node, "bidiVisual").unwrap_or(false),
        shading: shading(node.child("shd")),
    }
}

/// A `w:trPr`.
pub(super) fn row(node: Option<Node<'_>>) -> RowProps {
    let Some(node) = node else {
        return RowProps::default();
    };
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
pub(super) fn cell(node: Option<Node<'_>>) -> CellProps {
    let Some(node) = node else {
        return CellProps {
            grid_span: 1,
            ..CellProps::default()
        };
    };
    CellProps {
        width: twips_width(node.child("tcW")),
        grid_span: number(node.child_val("gridSpan")).unwrap_or(1u16).max(1),
        vertical_merge: node.child("vMerge").map(|merge| match merge.attr("val") {
            Some("restart") => VerticalMerge::Restart,
            _ => VerticalMerge::Continue,
        }),
        borders: table_borders(node.child("tcBorders")),
        shading: shading(node.child("shd")),
        vertical_align: node.child_val("vAlign").and_then(|value| match value {
            "center" => Some(CellVerticalAlign::Center),
            "bottom" => Some(CellVerticalAlign::Bottom),
            "top" => Some(CellVerticalAlign::Top),
            _ => None,
        }),
        margins: margins(node.child("tcMar")),
        no_wrap: toggle(node, "noWrap").unwrap_or(false),
        fit_text: toggle(node, "tcFitText").unwrap_or(false),
        text_direction: node.child_val("textDirection").and_then(text_direction),
    }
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
    recorder: &mut Recorder,
) -> crate::Result<SectionProps> {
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
            start: number::<u16>(numbering.attr("start")).unwrap_or(0) + 1,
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
