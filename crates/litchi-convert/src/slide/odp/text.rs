//! Paragraphs, list levels and styled text runs shared by slides, tables and notes.

use super::write::AutoStyles;
use super::*;
use crate::shared::odf::{
    read::{ParagraphSpace, Styles, child, space_count},
    xml::push_escaped,
};
use crate::{Category, FileFormat, Location, Reason, Result, report::Recorder};
use litchi_odf_common::namespace::*;
use std::{fmt::Write as _, mem::size_of_val};

pub(super) fn write(
    out: &mut String,
    body: &TextBody,
    styles: &mut AutoStyles,
    loc: Location,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    audit::text(body, loc, rec)?;
    let mut levels = Vec::<String>::new();
    for p in &body.paragraphs {
        let mut props = String::new();
        if let Some(align) = p.props.align {
            attr(
                &mut props,
                "fo:text-align",
                match align {
                    Align::Left => "left",
                    Align::Right => "right",
                    Align::Center => "center",
                    Align::Justify | Align::Distributed => "justify",
                },
            );
        }
        for (k, v) in [
            ("fo:margin-left", p.props.margin_left),
            ("fo:text-indent", p.props.indent),
        ] {
            if let Some(n) = v {
                attr(&mut props, k, &emu_to_cm(n));
            }
        }
        for (k, v) in [
            ("fo:margin-top", p.props.space_before),
            ("fo:margin-bottom", p.props.space_after),
            ("fo:line-height", p.props.line_spacing),
        ] {
            if let Some(s) = v {
                attr(
                    &mut props,
                    k,
                    &match s {
                        Spacing::Points(p) => format!("{}pt", f64::from(p) / 100.),
                        Spacing::Percent(p) => format!("{}%", f64::from(p) / 1000.),
                    },
                );
            }
        }
        if let Some(rtl) = p.props.right_to_left {
            attr(
                &mut props,
                "style:writing-mode",
                if rtl { "rl-tb" } else { "lr-tb" },
            );
        }
        let markup = match &p.props.bullet {
            Bullet::Inherit | Bullet::None => None,
            Bullet::Char {
                character,
                font,
                size,
                color,
            } => {
                let mut markup = String::new();
                for i in 1..=9 {
                    let _ = write!(markup, r#"<text:list-level-style-bullet text:level="{i}""#);
                    attr(&mut markup, "text:bullet-char", &character.to_string());
                    markup.push('>');
                    let mut props = String::new();
                    if let Some(font) = font {
                        attr(&mut props, "fo:font-family", font);
                    }
                    if let Some(size) = size {
                        attr(
                            &mut props,
                            "fo:font-size",
                            &format!("{}%", f64::from(*size) / 1000.),
                        );
                    }
                    if let Some(color) = color {
                        attr(&mut props, "fo:color", &color.rgb().to_string());
                    }
                    let _ = write!(
                        markup,
                        "<style:text-properties{props}/></text:list-level-style-bullet>"
                    );
                }
                Some(markup)
            },
            Bullet::Number { scheme, start_at } => {
                let (num, suffix) = match scheme {
                    Numbering::ArabicPeriod => ("1", "."),
                    Numbering::ArabicParenRight => ("1", ")"),
                    Numbering::RomanUpperPeriod => ("I", "."),
                    Numbering::RomanLowerPeriod => ("i", "."),
                    Numbering::AlphaUpperPeriod => ("A", "."),
                    Numbering::AlphaLowerPeriod => ("a", "."),
                    Numbering::AlphaLowerParenRight => ("a", ")"),
                };
                let mut s = String::new();
                for i in 1..=9 {
                    let _ = write!(
                        s,
                        r#"<text:list-level-style-number text:level="{i}" style:num-format="{num}" style:num-suffix="{suffix}" text:start-value="{start_at}"/>"#
                    );
                }
                Some(s)
            },
        };
        let list = markup.map(|s| styles.list(s));
        let depth = if list.is_some() {
            usize::from(p.props.level.min(8)) + 1
        } else {
            0
        };
        while levels.len() > depth {
            out.push_str("</text:list-item></text:list>");
            levels.pop();
        }
        if let Some(name) = list {
            if levels.len() == depth {
                if levels.last() == Some(&name) {
                    out.push_str("</text:list-item><text:list-item>");
                } else {
                    out.push_str("</text:list-item></text:list>");
                    levels.pop();
                }
            }
            while levels.len() < depth {
                let _ = write!(
                    out,
                    r#"<text:list text:style-name="{name}"><text:list-item>"#
                );
                levels.push(name.clone());
            }
        }
        out.push_str("<text:p");
        let mut content = String::new();
        if !props.is_empty() {
            let _ = write!(content, "<style:paragraph-properties{props}/>");
        }
        if let Some(end) = &p.end_props {
            let props = run_attrs(end);
            if !props.is_empty() {
                let _ = write!(content, "<style:text-properties{props}/>");
            }
        }
        if !content.is_empty() {
            attr(out, "text:style-name", &styles.style("paragraph", content));
        }
        out.push('>');
        for run in &p.runs {
            let link = match &run.props.link {
                Some(Link::Url(u)) => Some(u.clone()),
                Some(Link::Slide(i)) => Some(format!("#Slide{}", i + 1)),
                Some(_) => {
                    rec.dropped(Category::Hyperlinks, loc, Reason::NotRepresentable)?;
                    None
                },
                None => None,
            };
            let props = run_attrs(&run.props);
            let style = (!props.is_empty())
                .then(|| styles.style("text", format!("<style:text-properties{props}/>")));
            if let Some(href) = &link {
                out.push_str("<text:a xlink:type=\"simple\"");
                attr(out, "xlink:href", href);
                if let Some(name) = &style {
                    attr(out, "text:style-name", name);
                }
                out.push('>');
            } else if let Some(name) = &style {
                let _ = write!(out, r#"<text:span text:style-name="{name}">"#);
            }
            let field = match run.field {
                Some(FieldKind::SlideNumber) => Some("text:page-number"),
                Some(FieldKind::DateTime | FieldKind::DateTimeFormat(_)) => Some("text:date"),
                None => None,
            };
            if let Some(f) = field {
                let _ = write!(out, "<{f}>");
            }
            if run.line_break {
                out.push_str("<text:line-break/>");
            } else if field.is_some() {
                // A field holds character data only; the reader recomputes it.
                if push_escaped(out, &run.text.replace(['\t', '\n', '\u{b}', '\r'], " ")) {
                    rec.degraded(Category::Text, loc, Reason::NotRepresentable)?;
                }
            } else if content_text(out, &run.text) {
                rec.degraded(Category::Text, loc, Reason::NotRepresentable)?;
            }
            if let Some(f) = field {
                let _ = write!(out, "</{f}>");
            }
            if link.is_some() {
                out.push_str("</text:a>");
            } else if style.is_some() {
                out.push_str("</text:span>");
            }
        }
        out.push_str("</text:p>");
    }
    for _ in levels {
        out.push_str("</text:list-item></text:list>");
    }
    Ok(())
}

fn run_attrs(p: &RunProps) -> String {
    let mut out = String::new();
    for (value, key, yes, no) in [
        (p.bold, "fo:font-weight", "bold", "normal"),
        (p.italic, "fo:font-style", "italic", "normal"),
        (p.underline, "style:text-underline-style", "solid", "none"),
        (p.strike, "style:text-line-through-style", "solid", "none"),
    ] {
        if let Some(v) = value {
            attr(&mut out, key, if v { yes } else { no });
        }
    }
    if let Some(n) = p.size {
        attr(
            &mut out,
            "fo:font-size",
            &format!("{}pt", f64::from(n) / 100.),
        );
    }
    if let Some(c) = p.color {
        attr(&mut out, "fo:color", &c.rgb().to_string());
    }
    for (v, k) in [
        (&p.latin, "fo:font-family"),
        (&p.east_asian, "style:font-family-asian"),
        (&p.complex, "style:font-family-complex"),
    ] {
        if let Some(f) = v {
            attr(&mut out, k, f);
        }
    }
    if let Some(b) = p.baseline {
        attr(
            &mut out,
            "style:text-position",
            &format!("{}% 100%", f64::from(b) / 1000.),
        );
    }
    out
}

fn content_text(out: &mut String, s: &str) -> bool {
    let mut invalid = false;
    let mut i = 0;
    while i < s.len() {
        let next = s[i..]
            .find([' ', '\t', '\n', '\u{b}', '\r'])
            .map_or(s.len(), |j| i + j);
        invalid |= push_escaped(out, &s[i..next]);
        i = next;
        if i == s.len() {
            break;
        }
        match s.as_bytes()[i] {
            b' ' => {
                let n = s.as_bytes()[i..].iter().take_while(|&&b| b == b' ').count();
                if n == 1 {
                    out.push_str("<text:s/>")
                } else {
                    let _ = write!(out, r#"<text:s text:c="{n}"/>"#);
                }
                i += n;
            },
            b'\t' => {
                out.push_str("<text:tab/>");
                i += 1;
            },
            _ => {
                out.push_str("<text:line-break/>");
                i += 1;
            },
        }
    }
    invalid
}

/// Heap storage cloned with a table cell, including empty formatted paragraphs.
pub(super) fn heap_bytes(body: &TextBody) -> usize {
    fn props_bytes(props: &RunProps) -> usize {
        let fonts = [
            &props.latin,
            &props.east_asian,
            &props.complex,
            &props.symbol,
        ];
        let link = match &props.link {
            Some(Link::Url(url)) => url.len(),
            _ => 0,
        };
        link + fonts.into_iter().flatten().map(String::len).sum::<usize>()
    }

    let mut bytes = size_of_val(body.paragraphs.as_slice());
    for p in &body.paragraphs {
        bytes += size_of_val(p.runs.as_slice());
        bytes += p.end_props.as_ref().map_or(0, props_bytes);
        if let Bullet::Char {
            font: Some(font), ..
        } = &p.props.bullet
        {
            bytes += font.len();
        }
        for run in &p.runs {
            bytes += run.text.len() + props_bytes(&run.props);
        }
    }
    bytes
}

pub(super) fn read(parent: Node<'_, '_>, styles: &Styles<'_>) -> Result<TextBody> {
    let mut body = TextBody::default();
    for p in parent
        .descendants()
        .filter(|n| n.has_tag_name((TEXTNS, "p")) || n.has_tag_name((TEXTNS, "h")))
    {
        // A shape's children (group members, table cells, or annotations) own their paragraphs.
        if p.ancestors().skip(1).take_while(|n| *n != parent).any(|n| {
            matches!(
                n.tag_name().namespace(),
                Some(DRAWNS | TABLENS | OFFICENS | PRESENTATIONNS)
            )
        }) {
            continue;
        }
        p.consumed();
        let name = p.copied((TEXTNS, "style-name")).unwrap_or("");
        let mut para = Paragraph {
            props: paragraph_props(styles, "paragraph", name),
            ..Default::default()
        };
        let lists: Vec<_> = p
            .ancestors()
            .take_while(|n| *n != parent)
            .filter(|n| n.has_tag_name((TEXTNS, "list")))
            .collect();
        if !lists.is_empty() {
            for ancestor in p.ancestors().take_while(|n| *n != parent) {
                if ancestor.has_tag_name((TEXTNS, "list"))
                    || ancestor.has_tag_name((TEXTNS, "list-item"))
                {
                    ancestor.consumed();
                }
            }
            para.props.level = (lists.len() - 1).min(8) as u8;
            let def = lists
                .iter()
                .find_map(|l| styles.get("list-style", l.copied((TEXTNS, "style-name"))?))
                .or_else(|| {
                    parent.ancestors().find_map(|n| {
                        if n.tag_name().namespace() != Some(DRAWNS) {
                            return None;
                        }
                        if let Some(name) = n.copied((PRESENTATIONNS, "style-name")) {
                            drawing_list(styles, "presentation", name)
                        } else {
                            drawing_list(styles, "graphic", n.copied((DRAWNS, "style-name"))?)
                        }
                    })
                });
            let level = def.and_then(|d| {
                d.children().find(|n| {
                    n.attribute((TEXTNS, "level"))
                        .and_then(|s| s.parse::<usize>().ok())
                        == Some(lists.len())
                })
            });
            apply_level(&mut para.props, level, styles);
        }
        let inherited = parent
            .ancestors()
            .find_map(|n| {
                if n.tag_name().namespace() != Some(DRAWNS) {
                    return None;
                }
                n.copied((PRESENTATIONNS, "style-name"))
                    .map(|s| ("presentation", s))
                    .or_else(|| n.copied((DRAWNS, "style-name")).map(|s| ("graphic", s)))
            })
            .map_or_else(RunProps::default, |(family, name)| {
                props(RunProps::default(), styles, family, name)
            });
        let base = props(inherited, styles, "paragraph", name);
        let mut space = ParagraphSpace::default();
        for n in p.descendants().skip(1) {
            let (text, line_break) = if n.is_text() {
                let raw = n.text().unwrap_or("");
                let mut normalized = String::with_capacity(raw.len());
                space.literal(raw, &mut normalized);
                (normalized, false)
            } else if n.has_tag_name((TEXTNS, "s")) {
                n.consumed();
                space.explicit();
                let mut s = String::new();
                styles
                    .expansion
                    .spaces(&mut s, space_count(n), FileFormat::Odp)?;
                (s, false)
            } else if n.has_tag_name((TEXTNS, "tab")) {
                n.consumed();
                space.explicit();
                ("\t".into(), false)
            } else if n.has_tag_name((TEXTNS, "line-break")) {
                n.consumed();
                space.explicit();
                (String::new(), true)
            } else {
                continue;
            };
            let mut rp = base.clone();
            let mut field = None;
            let chain = n.ancestors().take_while(|a| *a != p).collect::<Vec<_>>();
            for a in chain.into_iter().rev() {
                if matches!(
                    a.tag_name().name(),
                    "span" | "a" | "page-number" | "date" | "time"
                ) && a.tag_name().namespace() == Some(TEXTNS)
                {
                    a.consumed();
                }
                if let Some(name) = a.copied((TEXTNS, "style-name")) {
                    rp = props(rp, styles, "text", name);
                }
                if a.has_tag_name((TEXTNS, "a")) {
                    rp.link = a.copied((XLINKNS, "href")).map(|s| Link::Url(s.to_owned()));
                }
                if a.has_tag_name((TEXTNS, "page-number")) {
                    field = Some(FieldKind::SlideNumber);
                }
                if a.has_tag_name((TEXTNS, "date")) || a.has_tag_name((TEXTNS, "time")) {
                    field = Some(FieldKind::DateTime);
                }
            }
            if !line_break
                && field.is_none()
                && let Some(last) = para.runs.last_mut()
                && last.props == rp
                && !last.line_break
                && last.field.is_none()
            {
                last.text.push_str(&text);
            } else {
                para.runs.push(Run {
                    text,
                    props: rp,
                    line_break,
                    field,
                });
            }
        }
        if para.runs.is_empty() && base != RunProps::default() {
            para.end_props = Some(base);
        }
        body.paragraphs.push(para);
    }
    Ok(body)
}

fn props(mut p: RunProps, styles: &Styles<'_>, family: &str, name: &str) -> RunProps {
    let a = |ns, k| styles.property(family, name, "text-properties", ns, k);
    if let Some(v) = a(FONS, "font-weight") {
        p.bold = Some(v == "bold" || v.parse::<u16>().is_ok_and(|weight| weight >= 600));
    }
    if let Some(v) = a(FONS, "font-style") {
        p.italic = Some(matches!(v, "italic" | "oblique"));
    }
    if let Some(v) = a(STYLENS, "text-underline-style") {
        p.underline = Some(v != "none");
    }
    if let Some(v) = a(STYLENS, "text-line-through-style") {
        p.strike = Some(v != "none");
    }
    if let Some(v) = length(a(FONS, "font-size")) {
        p.size = u32::try_from((v + 63) / 127).ok();
    }
    if let Some(v) = a(FONS, "color")
        .filter(|s| s.is_ascii())
        .and_then(|s| litchi_core::RGBColor::from_hex(s).ok())
    {
        p.color = Some(Color::Rgb(v));
    }
    if let Some(v) = styles.font_family(a(STYLENS, "font-name"), a(FONS, "font-family")) {
        p.latin = Some(v.trim_matches(['\'', '"']).to_owned());
    }
    if let Some(v) = styles.font_family(
        a(STYLENS, "font-name-asian"),
        a(STYLENS, "font-family-asian"),
    ) {
        p.east_asian = Some(v.to_owned());
    }
    if let Some(v) = styles.font_family(
        a(STYLENS, "font-name-complex"),
        a(STYLENS, "font-family-complex"),
    ) {
        p.complex = Some(v.to_owned());
    }
    if let Some(v) = a(STYLENS, "text-position")
        .and_then(|s| s.split_whitespace().next())
        .and_then(|s| s.strip_suffix('%'))
        .and_then(|s| s.parse::<f64>().ok())
    {
        p.baseline = Some((v * 1000.) as i32);
    }
    p
}

fn paragraph_props(styles: &Styles<'_>, family: &str, name: &str) -> ParaProps {
    let prop = |ns, key| styles.property(family, name, "paragraph-properties", ns, key);
    let align = prop(FONS, "text-align").and_then(|v| match v {
        "left" | "start" => Some(Align::Left),
        "right" | "end" => Some(Align::Right),
        "center" => Some(Align::Center),
        "justify" => Some(Align::Justify),
        _ => None,
    });
    let space = |s: Option<&str>| {
        let v = s?;
        if let Some(p) = v.strip_suffix('%') {
            Some(Spacing::Percent((p.parse::<f64>().ok()? * 1000.) as u32))
        } else {
            Some(Spacing::Points((length(Some(v))? as f64 / 127.) as u32))
        }
    };
    ParaProps {
        align,
        margin_left: length(prop(FONS, "margin-left")),
        indent: length(prop(FONS, "text-indent")),
        line_spacing: space(prop(FONS, "line-height")),
        space_before: space(prop(FONS, "margin-top")),
        space_after: space(prop(FONS, "margin-bottom")),
        right_to_left: prop(STYLENS, "writing-mode").map(|s| s == "rl-tb"),
        ..Default::default()
    }
}

fn apply_level(para: &mut ParaProps, level: Option<Node<'_, '_>>, styles: &Styles<'_>) {
    let level = level
        .filter(|n| {
            n.has_tag_name((TEXTNS, "list-level-style-bullet"))
                || n.has_tag_name((TEXTNS, "list-level-style-number"))
        })
        .map(Node::consumed);
    if let Some(n) = level {
        n.accept((TEXTNS, "level"));
    }
    if let Some(props) = level.and_then(|n| child(n, STYLENS, "list-level-properties")) {
        if let Some(align) = child(props, STYLENS, "list-level-label-alignment") {
            if para.margin_left.is_none() {
                para.margin_left = length(align.copied((FONS, "margin-left")));
            }
            if para.indent.is_none() {
                para.indent = length(align.copied((FONS, "text-indent")));
            }
        } else {
            let start = length(props.copied((TEXTNS, "space-before")));
            let width = length(props.copied((TEXTNS, "min-label-width")));
            if start.is_some() || width.is_some() {
                para.margin_left
                    .get_or_insert(start.unwrap_or(0).saturating_add(width.unwrap_or(0)));
                para.indent
                    .get_or_insert(width.unwrap_or(0).saturating_neg());
            }
        }
    }
    para.bullet =
        if let Some(n) = level.filter(|n| n.has_tag_name((TEXTNS, "list-level-style-number"))) {
            let scheme = match (
                n.copied((STYLENS, "num-format")),
                n.copied((STYLENS, "num-suffix")),
            ) {
                (Some("I"), _) => Numbering::RomanUpperPeriod,
                (Some("i"), _) => Numbering::RomanLowerPeriod,
                (Some("A"), _) => Numbering::AlphaUpperPeriod,
                (Some("a"), Some(")")) => Numbering::AlphaLowerParenRight,
                (Some("a"), _) => Numbering::AlphaLowerPeriod,
                (_, Some(")")) => Numbering::ArabicParenRight,
                _ => Numbering::ArabicPeriod,
            };
            Bullet::Number {
                scheme,
                start_at: n
                    .map_attribute((TEXTNS, "start-value"), |v| v.parse().ok())
                    .unwrap_or(1),
            }
        } else {
            let bullet = level.and_then(|n| child(n, STYLENS, "text-properties"));
            Bullet::Char {
                character: level
                    .and_then(|n| n.copied((TEXTNS, "bullet-char")))
                    .and_then(|s| s.chars().next())
                    .unwrap_or('•'),
                font: bullet
                    .and_then(|p| {
                        styles.font_family(
                            p.copied((STYLENS, "font-name")),
                            p.copied((FONS, "font-family")),
                        )
                    })
                    .map(|f| f.trim_matches(['\'', '"']).to_owned()),
                size: bullet
                    .and_then(|p| p.copied((FONS, "font-size")))
                    .and_then(|s| s.strip_suffix('%'))
                    .and_then(|v| v.parse::<u32>().ok())
                    .and_then(|v| v.checked_mul(1000)),
                color: bullet.and_then(|p| read::rgb(p.copied((FONS, "color")))),
            }
        };
}

/// List formatting in an Impress style is a child of its graphic properties.
fn drawing_list<'a>(styles: &Styles<'a>, family: &str, name: &str) -> Option<Node<'a, 'a>> {
    let mut current = styles.get(family, name);
    for _ in 0..64 {
        let style = current?;
        if let Some(list) =
            child(style, STYLENS, "graphic-properties").and_then(|p| child(p, TEXTNS, "list-style"))
        {
            return Some(list);
        }
        current = style
            .copied((STYLENS, "parent-style-name"))
            .and_then(|p| styles.get(family, p));
    }
    None
}

pub(super) fn master_text(master: Node<'_, '_>, styles: &Styles<'_>, role: &str) -> ListStyle {
    let mut out = ListStyle::default();
    let Some(name) = master
        .children()
        .find(|n| {
            n.has_tag_name((DRAWNS, "frame"))
                && n.attribute((PRESENTATIONNS, "class")) == Some(role)
        })
        .and_then(|n| n.copied((PRESENTATIONNS, "style-name")))
    else {
        return out;
    };
    if styles.get("presentation", name).is_none() {
        return out;
    }
    let list = drawing_list(styles, "presentation", name);
    for level in 1..=if role == "title" { 1 } else { 9 } {
        let next = name
            .strip_suffix('1')
            .map(|prefix| format!("{prefix}{level}"));
        let named = next
            .as_deref()
            .filter(|n| styles.get("presentation", n).is_some());
        let per_level = named
            .and_then(|s| drawing_list(styles, "presentation", s))
            .or(list);
        let entry = per_level.and_then(|l| {
            l.children().find(|n| {
                n.attribute((TEXTNS, "level"))
                    .and_then(|v| v.parse::<usize>().ok())
                    == Some(level)
            })
        });
        if level > 1 && named.is_none() && entry.is_none() {
            break;
        }
        let style = named.unwrap_or(name);
        let mut para = paragraph_props(styles, "presentation", style);
        if let Some(entry) = entry {
            entry.accept((TEXTNS, "level"));
            apply_level(&mut para, Some(entry), styles);
        }
        out.levels.push((
            para,
            props(RunProps::default(), styles, "presentation", style),
        ));
    }
    out
}
