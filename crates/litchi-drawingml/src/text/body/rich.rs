//! Writer for every value of the `DrawingML` text-body model.
//!
//! [`write_rich`] emits the `a:CT_TextBody` children (`a:bodyPr`,
//! `a:lstStyle`, paragraphs) for a [`Body`] with all its modeled
//! properties: paragraph alignment, margins, indents, spacing, bullets and
//! numbering, tab stops and default run properties; run fonts, colors,
//! highlight, strike, caps, spacing, baseline, language and hyperlinks;
//! line breaks and fields. Elements follow the schema order of
//! `a:CT_TextParagraphProperties` and `a:CT_TextCharacterProperties`
//! (ECMA-376 §21.1.2.3.2 and §21.1.2.3.9).
//!
//! The host writes the surrounding element (`p:txBody`, `xdr:txBody`) and
//! owns the relationships hyperlinks and picture bullets name.

use std::fmt::Write as _;

use super::{
    Body, Bullet, BulletColor, BulletFont, BulletSize, Field, Font, Hyperlink, Paragraph,
    ParagraphProperties, Picture, RunKind, RunProperties, Spacing, TextFill,
};
use crate::color;

impl Hyperlink {
    /// A click action naming the relationship `relationship_id` (absent
    /// for an action that needs no target, such as a jump to the next
    /// slide), an action URI and a tooltip.
    #[must_use]
    pub fn new(
        relationship_id: Option<String>,
        action: Option<String>,
        tooltip: Option<String>,
    ) -> Self {
        Self {
            relationship_id,
            action,
            tooltip,
        }
    }
}

impl Field {
    /// A field with identifier `id` (a GUID) of type `kind`, such as
    /// `slidenum`.
    #[must_use]
    pub fn new(id: impl Into<String>, kind: Option<String>) -> Self {
        Self {
            id: id.into(),
            kind,
        }
    }
}

impl Picture {
    /// A picture bullet naming the image relationship `relationship_id`.
    #[must_use]
    pub fn new(relationship_id: impl Into<String>) -> Self {
        Self {
            relationship_id: Some(relationship_id.into()),
        }
    }
}

/// Writes the content of `body` with every modeled property.
///
/// # Errors
///
/// Returns [`crate::Error::Invalid`] when the body came from a reader that
/// skipped unmodeled markup, or a color cannot be written, and a limit
/// error when the output would exceed `limits`. The output is unchanged on
/// error.
pub fn write_rich(
    xml: &mut String,
    body: &Body,
    limits: super::writer::Limits,
) -> crate::Result<()> {
    if body.properties.has_unmodeled_content {
        return Err(crate::Error::Invalid(
            "text body contains unmodeled content".to_owned(),
        ));
    }
    let mut out = String::new();
    super::writer::write_body_properties(&mut out, &body.properties).map_err(|_| render_error())?;
    out.push_str("<a:lstStyle/>");
    for paragraph in &body.paragraphs {
        write_paragraph(&mut out, paragraph)?;
    }
    if out.len() > limits.max_output_bytes {
        return Err(crate::Error::limit(
            crate::LimitKind::OutputBytes,
            out.len(),
            limits.max_output_bytes,
        ));
    }
    xml.push_str(&out);
    Ok(())
}

/// Writes `paragraphs` (`a:p` elements) with every modeled property, for
/// a host that writes its own `a:bodyPr` and list style.
///
/// # Errors
///
/// Returns an error when a color cannot be written or a picture bullet
/// names no relationship.
pub fn write_paragraphs(out: &mut String, paragraphs: &[Paragraph]) -> crate::Result<()> {
    let start = out.len();
    for paragraph in paragraphs {
        // Allow room for common run and font markup, limiting speculation
        // on a paragraph whose runs may have very little text.
        out.reserve(48 + 96 * paragraph.runs.len().min(128));
        if let Err(error) = write_paragraph(out, paragraph) {
            out.truncate(start);
            return Err(error);
        }
    }
    Ok(())
}

fn render_error() -> crate::Error {
    crate::Error::Invalid("text body output formatting failed".to_owned())
}

fn write_paragraph(out: &mut String, paragraph: &Paragraph) -> crate::Result<()> {
    out.push_str("<a:p>");
    write_paragraph_properties(out, "a:pPr", &paragraph.properties)?;
    for run in &paragraph.runs {
        match &run.kind {
            RunKind::Text => {
                out.push_str("<a:r>");
                write_run_properties(out, "a:rPr", &run.properties)?;
                text(out, &run.text);
                out.push_str("</a:r>");
            },
            RunKind::Break => {
                out.push_str("<a:br>");
                write_run_properties(out, "a:rPr", &run.properties)?;
                out.push_str("</a:br>");
            },
            RunKind::Field(field) => {
                out.push_str("<a:fld id=\"");
                escape(out, &field.id);
                out.push('"');
                if let Some(kind) = &field.kind {
                    out.push_str(" type=\"");
                    escape(out, kind);
                    out.push('"');
                }
                out.push('>');
                write_run_properties(out, "a:rPr", &run.properties)?;
                text(out, &run.text);
                out.push_str("</a:fld>");
            },
        }
    }
    if let Some(end) = &paragraph.end_properties {
        write_run_properties(out, "a:endParaRPr", end)?;
    }
    out.push_str("</a:p>");
    Ok(())
}

fn text(out: &mut String, value: &str) {
    out.push_str("<a:t>");
    escape(out, value);
    out.push_str("</a:t>");
}

/// Writes paragraph properties as `element` (`a:pPr` or a list-style
/// level such as `a:lvl1pPr`); nothing when every property is unset.
///
/// # Errors
///
/// Returns an error when a color cannot be written.
pub fn write_paragraph_properties(
    out: &mut String,
    element: &str,
    properties: &ParagraphProperties,
) -> crate::Result<()> {
    if *properties == ParagraphProperties::default() {
        return Ok(());
    }
    out.push('<');
    out.push_str(element);
    let mut attribute = |name: &str, value: Option<String>| {
        if let Some(value) = value {
            let _ = write!(out, " {name}=\"{value}\"");
        }
    };
    attribute("marL", properties.margin_left.map(|v| v.to_string()));
    attribute("marR", properties.margin_right.map(|v| v.to_string()));
    attribute("lvl", properties.level.map(|v| v.to_string()));
    attribute("indent", properties.indent.map(|v| v.to_string()));
    attribute("algn", properties.alignment.map(|v| v.token().to_owned()));
    attribute(
        "defTabSz",
        properties
            .default_tab_size
            .as_ref()
            .map(ToString::to_string),
    );
    let flag = |value: Option<bool>| value.map(|v| if v { "1" } else { "0" }.to_owned());
    attribute("rtl", flag(properties.right_to_left));
    attribute("eaLnBrk", flag(properties.east_asian_line_break));
    attribute(
        "fontAlgn",
        properties.font_alignment.map(|v| v.token().to_owned()),
    );
    attribute("latinLnBrk", flag(properties.latin_line_break));
    attribute("hangingPunct", flag(properties.hanging_punctuation));
    out.push('>');
    for (name, spacing) in [
        ("a:lnSpc", properties.line_spacing),
        ("a:spcBef", properties.space_before),
        ("a:spcAft", properties.space_after),
    ] {
        match spacing {
            Some(Spacing::Percent(value)) => {
                let _ = write!(out, "<{name}><a:spcPct val=\"{value}\"/></{name}>");
            },
            Some(Spacing::Points(value)) => {
                let _ = write!(out, "<{name}><a:spcPts val=\"{value}\"/></{name}>");
            },
            None => {},
        }
    }
    match &properties.bullet_color {
        Some(BulletColor::FollowText) => out.push_str("<a:buClrTx/>"),
        Some(BulletColor::Color(value)) => {
            out.push_str("<a:buClr>");
            write_color(out, value)?;
            out.push_str("</a:buClr>");
        },
        None => {},
    }
    match properties.bullet_size {
        Some(BulletSize::FollowText) => out.push_str("<a:buSzTx/>"),
        Some(BulletSize::Percent(value)) => {
            let _ = write!(out, "<a:buSzPct val=\"{value}\"/>");
        },
        Some(BulletSize::Points(value)) => {
            let _ = write!(out, "<a:buSzPts val=\"{}\"/>", value.get());
        },
        None => {},
    }
    match &properties.bullet_font {
        Some(BulletFont::FollowText) => out.push_str("<a:buFontTx/>"),
        Some(BulletFont::Font(font)) => write_font(out, "a:buFont", font),
        None => {},
    }
    match &properties.bullet {
        Some(Bullet::None) => out.push_str("<a:buNone/>"),
        Some(Bullet::AutoNumber { scheme, start_at }) => {
            let _ = write!(out, "<a:buAutoNum type=\"{}\"", scheme.token());
            if let Some(start) = start_at {
                let _ = write!(out, " startAt=\"{start}\"");
            }
            out.push_str("/>");
        },
        Some(Bullet::Character(character)) => {
            out.push_str("<a:buChar char=\"");
            escape(out, character);
            out.push_str("\"/>");
        },
        Some(Bullet::Picture(picture)) => match &picture.relationship_id {
            Some(id) => {
                out.push_str("<a:buBlip><a:blip r:embed=\"");
                escape(out, id);
                out.push_str("\"/></a:buBlip>");
            },
            None => {
                return Err(crate::Error::Invalid(
                    "a picture bullet names no image relationship".to_owned(),
                ));
            },
        },
        None => {},
    }
    if let Some(stops) = &properties.tab_stops {
        out.push_str("<a:tabLst>");
        for stop in stops {
            out.push_str("<a:tab");
            if let Some(position) = &stop.position {
                let _ = write!(out, " pos=\"{position}\"");
            }
            if let Some(alignment) = stop.alignment {
                let _ = write!(out, " algn=\"{}\"", alignment.token());
            }
            out.push_str("/>");
        }
        out.push_str("</a:tabLst>");
    }
    if let Some(run) = &properties.default_run {
        write_run_properties(out, "a:defRPr", run)?;
    }
    let _ = write!(out, "</{element}>");
    Ok(())
}

/// Writes character properties as `element` (`a:rPr`, `a:defRPr` or
/// `a:endParaRPr`).
///
/// # Errors
///
/// Returns an error when a color cannot be written.
pub fn write_run_properties(
    out: &mut String,
    element: &str,
    properties: &RunProperties,
) -> crate::Result<()> {
    out.push('<');
    out.push_str(element);
    if let Some(language) = &properties.language {
        out.push_str(" lang=\"");
        escape(out, language);
        out.push('"');
    }
    if let Some(alternate) = &properties.alternate_language {
        out.push_str(" altLang=\"");
        escape(out, alternate);
        out.push('"');
    }
    if let Some(size) = properties.size {
        let _ = write!(out, " sz=\"{}\"", size.get());
    }
    if let Some(bold) = properties.bold {
        out.push_str(if bold { " b=\"1\"" } else { " b=\"0\"" });
    }
    if let Some(italic) = properties.italic {
        out.push_str(if italic { " i=\"1\"" } else { " i=\"0\"" });
    }
    if let Some(underline) = properties.underline {
        let _ = write!(out, " u=\"{}\"", underline.dml());
    }
    if let Some(strike) = properties.strike {
        let _ = write!(out, " strike=\"{}\"", strike.token());
    }
    if let Some(kerning) = properties.kerning {
        let _ = write!(out, " kern=\"{}\"", kerning.get());
    }
    if let Some(caps) = properties.caps {
        let _ = write!(out, " cap=\"{}\"", caps.token());
    }
    if let Some(spacing) = properties.spacing {
        let _ = write!(out, " spc=\"{}\"", spacing.get());
    }
    if let Some(baseline) = properties.baseline {
        let _ = write!(out, " baseline=\"{baseline}\"");
    }
    let end = out.len();
    out.push('>');
    if let Err(error) = write_run_children(out, properties) {
        out.truncate(end);
        return Err(error);
    }
    if out.len() == end + 1 {
        out.truncate(end);
        out.push_str("/>");
    } else {
        out.push_str("</");
        out.push_str(element);
        out.push('>');
    }
    Ok(())
}

fn write_run_children(out: &mut String, properties: &RunProperties) -> crate::Result<()> {
    match &properties.fill {
        Some(TextFill::None) => out.push_str("<a:noFill/>"),
        Some(TextFill::Solid(Some(value))) => {
            out.push_str("<a:solidFill>");
            write_color(out, value)?;
            out.push_str("</a:solidFill>");
        },
        Some(TextFill::Group) => out.push_str("<a:grpFill/>"),
        Some(_) => {
            return Err(crate::Error::Invalid(
                "only solid and empty run fills are modeled".to_owned(),
            ));
        },
        None => {},
    }
    if let Some(highlight) = &properties.highlight {
        out.push_str("<a:highlight>");
        write_color(out, highlight)?;
        out.push_str("</a:highlight>");
    }
    for (name, font) in [
        ("a:latin", &properties.latin),
        ("a:ea", &properties.east_asian),
        ("a:cs", &properties.complex_script),
        ("a:sym", &properties.symbol),
    ] {
        if let Some(font) = font {
            write_font(out, name, font);
        }
    }
    if let Some(link) = &properties.hyperlink {
        out.push_str("<a:hlinkClick r:id=\"");
        escape(out, link.relationship_id.as_deref().unwrap_or(""));
        out.push('"');
        if let Some(action) = &link.action {
            out.push_str(" action=\"");
            escape(out, action);
            out.push('"');
        }
        if let Some(tooltip) = &link.tooltip {
            out.push_str(" tooltip=\"");
            escape(out, tooltip);
            out.push('"');
        }
        out.push_str("/>");
    }
    Ok(())
}

fn write_font(out: &mut String, element: &str, font: &Font) {
    out.push('<');
    out.push_str(element);
    out.push_str(" typeface=\"");
    escape(out, &font.typeface);
    out.push('"');
    if let Some(panose) = &font.panose {
        out.push_str(" panose=\"");
        escape(out, panose.as_str());
        out.push('"');
    }
    if let Some(pitch) = font.pitch_family {
        let _ = write!(out, " pitchFamily=\"{pitch}\"");
    }
    if let Some(charset) = font.charset {
        let _ = write!(out, " charset=\"{charset}\"");
    }
    out.push_str("/>");
}

fn write_color(out: &mut String, value: &color::Value) -> crate::Result<()> {
    let bytes = color::write(value, &color::Limits::default())?;
    let fragment = String::from_utf8(bytes)
        .map_err(|_| crate::Error::Invalid("color fragment is not UTF-8".to_owned()))?;
    out.push_str(&fragment);
    Ok(())
}

fn escape(out: &mut String, value: &str) {
    // In particular, language tags and font names rarely need escaping.
    // UTF-8 encodes the two forbidden noncharacters with an EF lead byte.
    if value
        .as_bytes()
        .iter()
        .all(|&b| b >= b' ' && !matches!(b, b'&' | b'<' | b'>' | b'"' | b'\'' | 0xef))
    {
        out.push_str(value);
        return;
    }
    for character in value.chars() {
        match character {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            '\t' | '\n' | '\r' => {
                let _ = write!(out, "&#{};", u32::from(character));
            },
            c if u32::from(c) < 0x20 || matches!(c, '\u{FFFE}' | '\u{FFFF}') => {},
            c => out.push(c),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::text::body::{Properties, Run, reader};
    use crate::text::{Alignment, AutoNumber, TextSize};

    #[test]
    fn writing_paragraphs_appends_exact_markup_or_rolls_back() {
        let mut out = String::from("prefix");
        let mut run = Run::plain("日&\u{ffff}\t\n<");
        run.properties.latin = Some(Font {
            typeface: "A&B".to_owned(),
            ..Font::default()
        });
        let mut paragraph = Paragraph::default();
        paragraph.runs.push(run);
        paragraph.runs.push(Run::plain("é"));
        write_paragraphs(&mut out, std::slice::from_ref(&paragraph)).unwrap();
        assert_eq!(
            out,
            concat!(
                "prefix<a:p><a:r><a:rPr><a:latin typeface=\"A&amp;B\"/></a:rPr>",
                "<a:t>日&amp;&#9;&#10;&lt;</a:t></a:r><a:r><a:rPr/><a:t>é</a:t></a:r></a:p>"
            )
        );
        let before = out.clone();
        let mut invalid = paragraph.clone();
        invalid.runs[1].properties.fill = Some(TextFill::Gradient);
        assert!(write_paragraphs(&mut out, &[paragraph, invalid]).is_err());
        assert_eq!(out, before);
    }

    #[test]
    fn rich_bodies_round_trip_through_the_reader() {
        let red = color::Value::rgb(color::Rgb::new(0xC0, 0x10, 0x20));
        let body = Body {
            properties: Properties::default(),
            paragraphs: vec![
                Paragraph {
                    properties: ParagraphProperties {
                        level: Some(1),
                        alignment: Some(Alignment::Center),
                        margin_left: Some(342_900),
                        indent: Some(-342_900),
                        line_spacing: Some(Spacing::Percent(90_000)),
                        space_before: Some(Spacing::Points(600)),
                        bullet_color: Some(BulletColor::Color(red.clone())),
                        bullet_font: Some(BulletFont::Font(Font {
                            typeface: "Arial".to_owned(),
                            ..Font::default()
                        })),
                        bullet: Some(Bullet::Character("\u{2022}".to_owned())),
                        ..ParagraphProperties::default()
                    },
                    runs: vec![
                        Run {
                            kind: RunKind::Text,
                            text: "Red & bold".to_owned(),
                            properties: RunProperties {
                                bold: Some(true),
                                size: Some(TextSize::new(2400).unwrap()),
                                fill: Some(TextFill::Solid(Some(red.clone()))),
                                latin: Some(Font {
                                    typeface: "Georgia".to_owned(),
                                    ..Font::default()
                                }),
                                hyperlink: Some(Hyperlink::new(
                                    Some("rId3".to_owned()),
                                    None,
                                    None,
                                )),
                                ..RunProperties::default()
                            },
                        },
                        Run {
                            kind: RunKind::Field(Field::new(
                                "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}",
                                Some("slidenum".to_owned()),
                            )),
                            text: "3".to_owned(),
                            properties: RunProperties::default(),
                        },
                    ],
                    end_properties: None,
                },
                Paragraph {
                    properties: ParagraphProperties {
                        bullet: Some(Bullet::AutoNumber {
                            scheme: AutoNumber::ArabicPeriod,
                            start_at: Some(2),
                        }),
                        ..ParagraphProperties::default()
                    },
                    runs: vec![Run::plain("second")],
                    end_properties: None,
                },
            ],
        };
        let mut xml = String::new();
        write_rich(&mut xml, &body, super::super::writer::Limits::DEFAULT).unwrap();
        let wrapped = format!(
            "<p:txBody xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\">{xml}</p:txBody>"
        );
        let read = reader::read(
            wrapped.as_bytes(),
            quick_xml::name::NamespaceResolver::default(),
            reader::Limits::DEFAULT,
        )
        .unwrap();
        assert_eq!(read.paragraphs[0].properties, body.paragraphs[0].properties);
        assert_eq!(read.paragraphs[0].runs[0], body.paragraphs[0].runs[0]);
        assert_eq!(read.paragraphs[0].runs[1].text, "3");
        assert_eq!(read.paragraphs[1].properties, body.paragraphs[1].properties);
    }

    #[test]
    fn unmodeled_content_is_refused() {
        let body = Body {
            properties: Properties {
                has_unmodeled_content: true,
                ..Properties::default()
            },
            paragraphs: Vec::new(),
        };
        let mut xml = String::from("kept");
        assert!(write_rich(&mut xml, &body, super::super::writer::Limits::DEFAULT).is_err());
        assert_eq!(xml, "kept");
    }
}
