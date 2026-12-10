//! Resolve ODF's named header, footer and date declarations on the pages that use them.

use super::*;
use crate::shared::odf::{read::Styles, xml::escaped};
use crate::{Category, Location, Reason, Result, report::Recorder};
use litchi_odf_common::namespace::*;
use std::collections::HashMap;
use std::fmt::Write as _;

const KINDS: [(&str, PlaceholderKind); 3] = [
    ("header", PlaceholderKind::Header),
    ("footer", PlaceholderKind::Footer),
    ("date-time", PlaceholderKind::Date),
];

pub(super) fn declarations<'a>(body: Node<'a, '_>) -> HashMap<(&'a str, &'a str), String> {
    let mut decl = HashMap::new();
    for n in body.children().filter(Node::is_element) {
        if n.tag_name().namespace() != Some(PRESENTATIONNS) {
            continue;
        }
        if let (Some(kind), Some(name)) = (
            n.tag_name().name().strip_suffix("-decl"),
            n.attribute((PRESENTATIONNS, "name")),
        ) {
            decl.insert(
                (kind, name),
                n.descendants()
                    .filter(Node::is_text)
                    .filter_map(|n| n.text())
                    .collect(),
            );
        }
    }
    decl
}

pub(super) fn resolve(
    slide: &mut Slide,
    masters: &[Master],
    page: Node<'_, '_>,
    declarations: &HashMap<(&str, &str), String>,
    styles: &Styles<'_>,
    next: &mut u32,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    for (kind, ph) in KINDS {
        let Some(name) = page.attribute((PRESENTATIONNS, format!("use-{kind}-name").as_str()))
        else {
            continue;
        };
        let Some(value) = declarations.get(&(kind, name)) else {
            rec.dropped(
                Category::HeadersFooters,
                Location::Document,
                Reason::UnreadableSource,
            )?;
            continue;
        };
        let style = page.attribute((DRAWNS, "style-name")).unwrap_or("");
        if styles.property(
            "drawing-page",
            style,
            "drawing-page-properties",
            PRESENTATIONNS,
            &format!("display-{kind}"),
        ) == Some("false")
        {
            continue;
        }
        if let Some(s) = slide
            .shapes
            .iter_mut()
            .find(|s| s.placeholder.is_some_and(|p| p.kind == ph))
        {
            if s.text.as_ref().is_none_or(TextBody::is_empty) {
                s.text = Some(TextBody::plain(value));
            }
        } else if !value.is_empty()
            && let Some(template) = masters.get(slide.master).and_then(|m| {
                m.shapes
                    .iter()
                    .find(|s| s.placeholder.is_some_and(|p| p.kind == ph))
            })
        {
            let mut shape = template.clone();
            shape.id = *next;
            *next += 1;
            shape.text = Some(TextBody::plain(value));
            slide.shapes.push(shape);
        }
    }
    Ok(())
}

pub(super) fn write(deck: &Deck, body: &mut String) -> Vec<String> {
    deck.slides.iter().enumerate().map(|(i,s)|{
        let mut attrs=String::new();
        for (kind,ph) in KINDS{
            let Some(text)=s.shapes.iter().find(|s|s.placeholder.is_some_and(|p|p.kind==ph)).and_then(|s|s.text.as_ref()).filter(|b|!b.is_empty()) else{continue};
            let name=format!("{kind}{i}");
            let fixed=if ph==PlaceholderKind::Date {r#" presentation:source="fixed""#}else{""};
            let _=write!(body,r#"<presentation:{kind}-decl presentation:name="{name}"{fixed}>{}</presentation:{kind}-decl>"#,escaped(&text.text()));
            attr(&mut attrs,&format!("presentation:use-{kind}-name"),&name);
        }
        attrs
    }).collect()
}
