//! Model properties as WordprocessingML property containers, in schema
//! order.

use litchi_core::RGBColor;

use super::xml::Xml;
use crate::Result;
use crate::compose::lang;
use crate::compose::model::{
    Border, CellMargins, CellProps, CellTextDirection, CellVerticalAlign, FontHint, LineSpacing,
    ParaProps, RowHeight, RowProps, RunProps, Shading, Style, TableAlignment, TableBorders,
    TableProps, VerticalAlign, VerticalMerge, Width,
};
use crate::compose::notice::{Aspect, Cause, Place, Recorder};
use crate::compose::rgb_hex;
use crate::compose::vocab;

/// What property writers need from the document.
pub(super) struct Context<'a> {
    pub(super) styles: &'a [Style],
    pub(super) recorder: &'a mut Recorder,
    pub(super) location: Place,
}

impl Context<'_> {
    fn style_id(&self, index: usize) -> Option<&str> {
        self.styles.get(index).map(|style| style.id.as_str())
    }

    fn lossy(&mut self, category: Aspect, reason: Cause) -> Result<()> {
        self.recorder.degraded(category, self.location, reason)
    }
}

fn color(color: Option<RGBColor>) -> String {
    color.map_or_else(|| "auto".to_owned(), rgb_hex)
}

/// `<w:rPr>` with every set property, or nothing.
pub(super) fn run(xml: &mut Xml, props: &RunProps, context: &mut Context<'_>) -> Result<()> {
    let mut inner = Xml::fragment();
    run_values(&mut inner, props, context)?;
    if !inner.is_empty() {
        xml.open("w:rPr", &[]);
        xml.raw(&inner.into_string());
        xml.close("w:rPr");
    }
    Ok(())
}

/// The children of a `w:rPr`.
pub(super) fn run_values(xml: &mut Xml, props: &RunProps, context: &mut Context<'_>) -> Result<()> {
    if let Some(id) = props.style.and_then(|index| context.style_id(index)) {
        xml.val("w:rStyle", id);
    }
    if !props.fonts.is_empty() {
        let mut attributes = Vec::new();
        if let Some(font) = &props.fonts.ascii {
            attributes.push(("w:ascii", font.as_str()));
        }
        if let Some(font) = &props.fonts.high_ansi {
            attributes.push(("w:hAnsi", font.as_str()));
        }
        if let Some(font) = &props.fonts.east_asia {
            attributes.push(("w:eastAsia", font.as_str()));
        }
        if let Some(font) = &props.fonts.complex_script {
            attributes.push(("w:cs", font.as_str()));
        }
        match props.fonts.hint {
            Some(FontHint::EastAsia) => attributes.push(("w:hint", "eastAsia")),
            Some(FontHint::ComplexScript) => attributes.push(("w:hint", "cs")),
            Some(FontHint::Default) => attributes.push(("w:hint", "default")),
            None => {},
        }
        if !attributes.is_empty() {
            xml.empty("w:rFonts", &attributes);
        }
    }
    xml.toggle("w:b", props.bold);
    xml.toggle("w:bCs", props.bold_cs);
    xml.toggle("w:i", props.italic);
    xml.toggle("w:iCs", props.italic_cs);
    xml.toggle("w:caps", props.caps);
    xml.toggle("w:smallCaps", props.small_caps);
    xml.toggle("w:strike", props.strike);
    xml.toggle("w:dstrike", props.double_strike);
    xml.toggle("w:outline", props.outline);
    xml.toggle("w:shadow", props.shadow);
    xml.toggle("w:emboss", props.emboss);
    xml.toggle("w:imprint", props.imprint);
    xml.toggle("w:noProof", props.no_proof);
    xml.toggle("w:vanish", props.hidden);
    if let Some(value) = props.color {
        xml.val("w:color", &color(value));
    }
    if let Some(spacing) = props.spacing {
        xml.val("w:spacing", &spacing.to_string());
    }
    if let Some(scale) = props.scale {
        xml.val("w:w", &scale.clamp(1, 600).to_string());
    }
    if let Some(kerning) = props.kerning {
        xml.val("w:kern", &kerning.to_string());
    }
    if let Some(position) = props.position {
        xml.val("w:position", &position.to_string());
    }
    if let Some(size) = props.size {
        xml.val("w:sz", &size.max(1).to_string());
    }
    if let Some(size) = props.size_cs {
        xml.val("w:szCs", &size.max(1).to_string());
    }
    if let Some(highlight) = props.highlight {
        xml.val("w:highlight", vocab::highlight(highlight));
    }
    if let Some(underline) = props.underline {
        let value = vocab::underline(underline);
        match props.underline_color {
            Some(underline_color) => xml.empty(
                "w:u",
                &[("w:val", value), ("w:color", &rgb_hex(underline_color))],
            ),
            None => xml.val("w:u", value),
        }
    }
    if let Some(border) = props.border {
        border_element(xml, "w:bdr", &border);
    }
    if let Some(shading) = props.shading {
        shading_element(xml, &shading, context)?;
    }
    if let Some(vertical) = props.vertical {
        xml.val(
            "w:vertAlign",
            match vertical {
                VerticalAlign::Baseline => "baseline",
                VerticalAlign::Superscript => "superscript",
                VerticalAlign::Subscript => "subscript",
            },
        );
    }
    xml.toggle("w:rtl", props.right_to_left);
    xml.toggle("w:cs", props.complex_script);
    if let Some(emphasis) = props.emphasis {
        use crate::compose::model::Emphasis;
        xml.val(
            "w:em",
            match emphasis {
                Emphasis::None => "none",
                Emphasis::Dot => "dot",
                Emphasis::Comma => "comma",
                Emphasis::Circle => "circle",
                Emphasis::UnderDot => "underDot",
            },
        );
    }
    if !props.language.is_empty() {
        let mut attributes = Vec::new();
        let mut unknown = false;
        for (name, id) in [
            ("w:val", props.language.latin),
            ("w:eastAsia", props.language.east_asia),
            ("w:bidi", props.language.bidi),
        ] {
            if let Some(id) = id {
                match lang::language_tag(id) {
                    Some(tag) => attributes.push((name, tag)),
                    None => unknown |= id != 0x0400 && id != 0,
                }
            }
        }
        if unknown {
            context.lossy(Aspect::CharacterFormatting, Cause::Approximated)?;
        }
        if !attributes.is_empty() {
            xml.empty("w:lang", &attributes);
        }
    }
    xml.toggle("w:specVanish", props.special_vanish);
    Ok(())
}

/// A border element (`w:top`, `w:bdr`, ...).
pub(super) fn border_element(xml: &mut Xml, name: &str, border: &Border) {
    let size = border.width.to_string();
    let space = border.space.min(31).to_string();
    let border_color = color(border.color);
    let mut attributes = vec![
        ("w:val", vocab::border(border.style)),
        ("w:sz", size.as_str()),
        ("w:space", space.as_str()),
        ("w:color", border_color.as_str()),
    ];
    if border.shadow {
        attributes.push(("w:shadow", "1"));
    }
    xml.empty(name, &attributes);
}

/// `<w:shd>`.
pub(super) fn shading_element(
    xml: &mut Xml,
    shading: &Shading,
    context: &mut Context<'_>,
) -> Result<()> {
    let (pattern, exact) = vocab::shading(shading.pattern);
    if !exact {
        context.lossy(Aspect::ParagraphFormatting, Cause::Approximated)?;
    }
    xml.empty(
        "w:shd",
        &[
            ("w:val", pattern),
            ("w:color", &color(shading.color)),
            ("w:fill", &color(shading.fill)),
        ],
    );
    Ok(())
}

/// `<w:pPr>` with every set property, the mark's run properties and an
/// optional section break, or nothing.
pub(super) fn revision(
    xml: &mut Xml,
    revision: &crate::compose::Revision,
    id: u32,
    mark: bool,
) -> &'static str {
    let element = match revision.kind {
        crate::compose::RevisionKind::Inserted => "w:ins",
        crate::compose::RevisionKind::Deleted => "w:del",
    };
    let id = id.to_string();
    let author = if revision.author.is_empty() {
        "Unknown"
    } else {
        revision.author.as_str()
    };
    let date = revision.date.map(super::parts::iso_date);
    let mut attributes = vec![("w:id", id.as_str()), ("w:author", author)];
    if let Some(date) = &date {
        attributes.push(("w:date", date.as_str()));
    }
    if mark {
        xml.empty(element, &attributes);
    } else {
        xml.open(element, &attributes);
    }
    element
}

pub(super) fn paragraph(
    xml: &mut Xml,
    props: &ParaProps,
    mark: &RunProps,
    mark_id: Option<u32>,
    section: Option<&str>,
    context: &mut Context<'_>,
) -> Result<()> {
    let mut inner = Xml::fragment();
    paragraph_values(&mut inner, props, context)?;
    let mut mark_xml = Xml::fragment();
    run_values(&mut mark_xml, mark, context)?;
    if let (Some(owner), Some(id)) = (&mark.revision, mark_id) {
        revision(&mut mark_xml, owner, id, true);
    }
    if !mark_xml.is_empty() {
        inner.open("w:rPr", &[]);
        inner.raw(&mark_xml.into_string());
        inner.close("w:rPr");
    }
    if let Some(section) = section {
        inner.raw(section);
    }
    if !inner.is_empty() {
        xml.open("w:pPr", &[]);
        xml.raw(&inner.into_string());
        xml.close("w:pPr");
    }
    Ok(())
}

/// The children of a `w:pPr` up to (not including) its `w:rPr`.
pub(super) fn paragraph_values(
    xml: &mut Xml,
    props: &ParaProps,
    context: &mut Context<'_>,
) -> Result<()> {
    if let Some(id) = props.style.and_then(|index| context.style_id(index)) {
        xml.val("w:pStyle", id);
    }
    xml.toggle("w:keepNext", props.keep_next);
    xml.toggle("w:keepLines", props.keep_lines);
    xml.toggle("w:pageBreakBefore", props.page_break_before);
    xml.toggle("w:widowControl", props.widow_control);
    if let Some(numbering) = props.numbering {
        xml.open("w:numPr", &[]);
        xml.val("w:ilvl", &numbering.level.min(8).to_string());
        let id = numbering.instance.map_or(0, |instance| instance + 1);
        xml.val("w:numId", &id.to_string());
        xml.close("w:numPr");
    }
    xml.toggle("w:suppressLineNumbers", props.suppress_line_numbers);
    if !props.borders.is_empty() {
        xml.open("w:pBdr", &[]);
        for (name, border) in [
            ("w:top", props.borders.top),
            ("w:left", props.borders.left),
            ("w:bottom", props.borders.bottom),
            ("w:right", props.borders.right),
            ("w:between", props.borders.between),
            ("w:bar", props.borders.bar),
        ] {
            if let Some(border) = border {
                border_element(xml, name, &border);
            }
        }
        xml.close("w:pBdr");
    }
    if let Some(shading) = props.shading {
        shading_element(xml, &shading, context)?;
    }
    if !props.tabs.is_empty() {
        xml.open("w:tabs", &[]);
        for tab in &props.tabs {
            let position = tab.position.to_string();
            let mut attributes = vec![
                ("w:val", vocab::tab_alignment(tab.alignment)),
                ("w:pos", position.as_str()),
            ];
            if tab.leader != crate::compose::model::TabLeader::None {
                attributes.insert(1, ("w:leader", vocab::tab_leader(tab.leader)));
            }
            xml.empty("w:tab", &attributes);
        }
        xml.close("w:tabs");
    }
    xml.toggle("w:suppressAutoHyphens", props.suppress_auto_hyphens);
    xml.toggle("w:kinsoku", props.kinsoku);
    xml.toggle("w:wordWrap", props.word_wrap);
    xml.toggle("w:overflowPunct", props.overflow_punctuation);
    xml.toggle("w:topLinePunct", props.top_line_punctuation);
    xml.toggle("w:autoSpaceDE", props.auto_space_east_asian_latin);
    xml.toggle("w:autoSpaceDN", props.auto_space_east_asian_numbers);
    xml.toggle("w:bidi", props.bidi);
    let spacing = spacing_attributes(props);
    if !spacing.is_empty() {
        let attributes: Vec<(&str, &str)> = spacing
            .iter()
            .map(|(name, value)| (*name, value.as_str()))
            .collect();
        xml.empty("w:spacing", &attributes);
    }
    let indent = indent_attributes(props);
    if !indent.is_empty() {
        let attributes: Vec<(&str, &str)> = indent
            .iter()
            .map(|(name, value)| (*name, value.as_str()))
            .collect();
        xml.empty("w:ind", &attributes);
    }
    xml.toggle("w:contextualSpacing", props.contextual_spacing);
    xml.toggle("w:mirrorIndents", props.mirror_indents);
    if let Some(alignment) = props.alignment {
        xml.val("w:jc", vocab::alignment(alignment));
    }
    if let Some(level) = props.outline_level {
        xml.val("w:outlineLvl", &level.min(9).to_string());
    }
    Ok(())
}

fn spacing_attributes(props: &ParaProps) -> Vec<(&'static str, String)> {
    let mut out = Vec::new();
    if let Some(value) = props.space_before {
        out.push(("w:before", value.to_string()));
    }
    if let Some(value) = props.space_before_lines {
        out.push(("w:beforeLines", value.to_string()));
    }
    if let Some(value) = props.space_before_auto {
        out.push(("w:beforeAutospacing", u8::from(value).to_string()));
    }
    if let Some(value) = props.space_after {
        out.push(("w:after", value.to_string()));
    }
    if let Some(value) = props.space_after_lines {
        out.push(("w:afterLines", value.to_string()));
    }
    if let Some(value) = props.space_after_auto {
        out.push(("w:afterAutospacing", u8::from(value).to_string()));
    }
    match props.line_spacing {
        Some(LineSpacing::Auto(value)) => {
            out.push(("w:line", value.to_string()));
            out.push(("w:lineRule", "auto".to_owned()));
        },
        Some(LineSpacing::AtLeast(value)) => {
            out.push(("w:line", value.to_string()));
            out.push(("w:lineRule", "atLeast".to_owned()));
        },
        Some(LineSpacing::Exact(value)) => {
            out.push(("w:line", value.to_string()));
            out.push(("w:lineRule", "exact".to_owned()));
        },
        None => {},
    }
    out
}

fn indent_attributes(props: &ParaProps) -> Vec<(&'static str, String)> {
    let mut out = Vec::new();
    if let Some(value) = props.indent_left {
        out.push(("w:left", value.to_string()));
    }
    if let Some(value) = props.indent_left_chars {
        out.push(("w:leftChars", value.to_string()));
    }
    if let Some(value) = props.indent_right {
        out.push(("w:right", value.to_string()));
    }
    if let Some(value) = props.indent_right_chars {
        out.push(("w:rightChars", value.to_string()));
    }
    if let Some(value) = props.indent_first_line {
        if value < 0 {
            out.push(("w:hanging", value.unsigned_abs().to_string()));
        } else {
            out.push(("w:firstLine", value.to_string()));
        }
    }
    if let Some(value) = props.indent_first_line_chars {
        if value < 0 {
            out.push(("w:hangingChars", value.unsigned_abs().to_string()));
        } else {
            out.push(("w:firstLineChars", value.to_string()));
        }
    }
    out
}

fn width_element(xml: &mut Xml, name: &str, width: Width) {
    match width {
        Width::Auto => xml.empty(name, &[("w:w", "0"), ("w:type", "auto")]),
        Width::Twips(value) => xml.empty(name, &[("w:w", &value.to_string()), ("w:type", "dxa")]),
        Width::Percent(value) => {
            xml.empty(name, &[("w:w", &value.to_string()), ("w:type", "pct")]);
        },
    }
}

fn borders_element(xml: &mut Xml, name: &str, borders: &TableBorders) {
    if borders.is_empty() {
        return;
    }
    xml.open(name, &[]);
    for (child, border) in [
        ("w:top", borders.top),
        ("w:left", borders.left),
        ("w:bottom", borders.bottom),
        ("w:right", borders.right),
        ("w:insideH", borders.inside_horizontal),
        ("w:insideV", borders.inside_vertical),
    ] {
        if let Some(border) = border {
            border_element(xml, child, &border);
        }
    }
    xml.close(name);
}

fn margins_element(xml: &mut Xml, name: &str, margins: &CellMargins) {
    if margins.is_empty() {
        return;
    }
    xml.open(name, &[]);
    for (child, value) in [
        ("w:top", margins.top),
        ("w:left", margins.left),
        ("w:bottom", margins.bottom),
        ("w:right", margins.right),
    ] {
        if let Some(value) = value {
            xml.empty(child, &[("w:w", &value.to_string()), ("w:type", "dxa")]);
        }
    }
    xml.close(name);
}

/// The children of a `w:tblPr`.
pub(super) fn table_values(
    xml: &mut Xml,
    props: &TableProps,
    context: &mut Context<'_>,
) -> Result<()> {
    if let Some(id) = props.style.and_then(|index| context.style_id(index)) {
        xml.val("w:tblStyle", id);
    }
    if props.bidi_visual {
        xml.empty("w:bidiVisual", &[]);
    }
    if let Some(width) = props.width {
        width_element(xml, "w:tblW", width);
    }
    if let Some(alignment) = props.alignment {
        xml.val(
            "w:jc",
            match alignment {
                TableAlignment::Left => "left",
                TableAlignment::Center => "center",
                TableAlignment::Right => "right",
            },
        );
    }
    if let Some(spacing) = props.cell_spacing {
        width_element(xml, "w:tblCellSpacing", Width::Twips(spacing));
    }
    if let Some(indent) = props.indent {
        width_element(xml, "w:tblInd", Width::Twips(indent));
    }
    borders_element(xml, "w:tblBorders", &props.borders);
    if let Some(shading) = props.shading {
        shading_element(xml, &shading, context)?;
    }
    if props.fixed_layout {
        xml.empty("w:tblLayout", &[("w:type", "fixed")]);
    }
    margins_element(xml, "w:tblCellMar", &props.cell_margins);
    Ok(())
}

/// `<w:trPr>`, or nothing.
pub(super) fn row(xml: &mut Xml, props: &RowProps) {
    if props.height.is_none() && !props.header && !props.cant_split {
        return;
    }
    xml.open("w:trPr", &[]);
    if props.cant_split {
        xml.empty("w:cantSplit", &[]);
    }
    match props.height {
        Some(RowHeight::AtLeast(value)) => xml.empty(
            "w:trHeight",
            &[("w:val", &value.to_string()), ("w:hRule", "atLeast")],
        ),
        Some(RowHeight::Exact(value)) => xml.empty(
            "w:trHeight",
            &[("w:val", &value.to_string()), ("w:hRule", "exact")],
        ),
        None => {},
    }
    if props.header {
        xml.empty("w:tblHeader", &[]);
    }
    xml.close("w:trPr");
}

/// `<w:tcPr>`.
pub(super) fn cell(xml: &mut Xml, props: &CellProps, context: &mut Context<'_>) -> Result<()> {
    xml.open("w:tcPr", &[]);
    if let Some(width) = props.width {
        width_element(xml, "w:tcW", Width::Twips(width.max(0)));
    }
    if props.grid_span > 1 {
        xml.val("w:gridSpan", &props.grid_span.to_string());
    }
    match props.vertical_merge {
        Some(VerticalMerge::Restart) => xml.val("w:vMerge", "restart"),
        Some(VerticalMerge::Continue) => xml.empty("w:vMerge", &[]),
        None => {},
    }
    borders_element(xml, "w:tcBorders", &props.borders);
    if let Some(shading) = props.shading {
        shading_element(xml, &shading, context)?;
    }
    if props.no_wrap {
        xml.empty("w:noWrap", &[]);
    }
    margins_element(xml, "w:tcMar", &props.margins);
    if let Some(direction) = props.text_direction {
        xml.val("w:textDirection", text_direction(direction));
    }
    if props.fit_text {
        xml.empty("w:tcFitText", &[]);
    }
    if let Some(alignment) = props.vertical_align {
        xml.val(
            "w:vAlign",
            match alignment {
                CellVerticalAlign::Top => "top",
                CellVerticalAlign::Center => "center",
                CellVerticalAlign::Bottom => "bottom",
            },
        );
    }
    xml.close("w:tcPr");
    Ok(())
}

/// The `ST_TextDirection` token of a text flow.
pub(super) const fn text_direction(direction: CellTextDirection) -> &'static str {
    match direction {
        CellTextDirection::LeftToRightTopToBottom => "lrTb",
        CellTextDirection::TopToBottomRightToLeft => "tbRl",
        CellTextDirection::BottomToTopLeftToRight => "btLr",
        CellTextDirection::LeftToRightTopToBottomRotated => "lrTbV",
        CellTextDirection::TopToBottomRightToLeftRotated => "tbRlV",
        CellTextDirection::TopToBottomLeftToRightRotated => "tbLrV",
    }
}
