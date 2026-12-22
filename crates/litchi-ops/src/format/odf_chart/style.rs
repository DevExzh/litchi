//! Title runs and automatic styles in embedded ODF charts.

use super::{Key, STYLES, TITLE, change, invalid, set_attribute, unsupported};
use crate::Result;
use crate::raw::{Action, xpath::Document};
use litchi_odf_common::{chart::Element, namespace as ns};

use Key::{Bold, Color, Font, Size};

fn span(title: &Element) -> Option<&Element> {
    let paragraph = title.children().first()?;
    let run = paragraph.children().first()?;
    (run.namespace_uri() == Some(ns::TEXTNS) && run.local_name() == "span").then_some(run)
}

fn style_ref(el: &Element) -> Option<&str> {
    let namespace = if el.namespace_uri() == Some(ns::TEXTNS) {
        ns::TEXTNS
    } else {
        ns::CHARTNS
    };
    el.attribute(Some(namespace), "style-name")
}

fn style(doc: &Document<'_>, el: &Element) -> Option<(usize, usize)> {
    let name = style_ref(el)?;
    let family = if el.namespace_uri() == Some(ns::TEXTNS) {
        "text"
    } else {
        "chart"
    };
    let auto = doc.child(0, "office:automatic-styles")?;
    doc.children(auto, "style:style")
        .enumerate()
        .find(|&(_, id)| {
            doc.attribute(id, "style:name").as_deref() == Some(name)
                && doc.attribute(id, "style:family").as_deref() == Some(family)
        })
}

fn group(key: Key) -> &'static str {
    if matches!(key, Font | Size | Bold | Color) {
        "style:text-properties"
    } else {
        "style:chart-properties"
    }
}

#[inline(never)]
pub(super) fn style_value(doc: &Document<'_>, el: &Element, key: Key) -> Option<String> {
    for owner in span(el).into_iter().chain(std::iter::once(el)) {
        let Some((_, id)) = style(doc, owner) else {
            continue;
        };
        let Some(props) = doc.child(id, group(key)) else {
            continue;
        };
        if let Some(value) = doc.attribute(props, key.attribute()) {
            return Some(value);
        }
        if key == Font
            && let Some(name) = doc.attribute(props, "style:font-name")
        {
            return Some(name);
        }
    }
    None
}

pub(super) fn set_title(
    xml: &mut Vec<u8>,
    parent: &str,
    axis: Option<usize>,
    existing: Option<&Element>,
    text: &str,
) -> Result<()> {
    let path = || [parent, "/chart:title"].concat();
    if text.is_empty() {
        if existing.is_some() {
            change(xml, &path(), Action::Remove, "")?
        }
        return Ok(());
    }
    if existing.is_some_and(|e| e.attribute(Some(ns::TABLENS), "cell-range").is_some()) {
        return Err(unsupported("this title is linked to a cell range"));
    }
    // CDATA keeps whitespace between escaped characters through the
    // fragment splicer's indentation removal.
    let text = text.replace("]]>", "]]]]><![CDATA[>");
    let text = ["<![CDATA[", &text, "]]>"].concat();
    if let Some(title) = existing
        && !title.children().is_empty()
    {
        if title.children().len() != 1 {
            return Err(unsupported("a chart title must have a single paragraph"));
        }
        *xml = Document::parse(xml)?
            .title_text(axis, &text)
            .ok_or_else(|| unsupported("the title has no text paragraph"))?;
        return Ok(());
    }
    if existing.is_none() {
        change(
            xml,
            parent,
            Action::Prepend,
            &["<chart:title><text:p>", &text, "</text:p></chart:title>"].concat(),
        )
    } else {
        change(
            xml,
            &path(),
            Action::Append,
            &["<text:p>", &text, "</text:p>"].concat(),
        )
    }
}

// Prefer the current style's ordinal. Producer names are data, never XPath.
pub(super) fn writable_style(
    xml: &mut Vec<u8>,
    owner: &str,
    source: Option<&Element>,
    key: Key,
    targets: usize,
) -> Result<String> {
    let doc = Document::parse(xml)?;
    let auto = doc.child(0, "office:automatic-styles");
    let old = source.and_then(|e| style(&doc, e));
    let name = source.and_then(style_ref);
    let attr = if source.is_some_and(|e| e.namespace_uri() == Some(ns::TEXTNS)) {
        "text:style-name"
    } else {
        "chart:style-name"
    };
    let has_group = old.is_some_and(|(_, i)| doc.child(i, group(key)).is_some());
    let ordinal = if let (Some((pos, _)), Some(n)) = (old, name)
        && !doc.shared_style(attr, n, targets)
    {
        pos + 1
    } else {
        let copy = match old {
            Some((_, i)) => std::str::from_utf8(doc.fragment(i))
                .map_err(|_| invalid())?
                .to_owned(),
            None if name.is_some() => {
                return Err(unsupported("the referenced automatic style is missing"));
            },
            None => r#"<style:style style:family="chart"/>"#.to_owned(),
        };
        if copy.contains("xml:id") {
            return Err(unsupported("cannot copy an XML ID from a shared style"));
        }
        let ordinal = auto.map_or(1, |a| doc.children(a, "style:style").count() + 1);
        let mut number = ordinal;
        let name = loop {
            let name = format!("lc{number}");
            if !auto.is_some_and(|a| {
                doc.children(a, "style:style")
                    .any(|i| doc.attribute(i, "style:name").as_deref() == Some(&name))
            }) {
                break name;
            }
            number += 1;
        };
        if auto.is_none() {
            change(
                xml,
                "/office:document-content/office:body",
                Action::InsertBefore,
                "<office:automatic-styles/>",
            )?;
        }
        change(xml, STYLES, Action::Append, &copy)?;
        set_attribute(
            xml,
            "/office:document-content/office:automatic-styles/style:style[last()]",
            "style:name",
            &name,
            1,
        )?;
        set_attribute(xml, owner, attr, &name, targets)?;
        ordinal
    };
    let mut path = format!("{STYLES}/style:style[{ordinal}]");
    if !has_group {
        let position = if group(key) == "style:chart-properties" {
            Action::Prepend
        } else {
            Action::Append
        };
        change(xml, &path, position, &["<", group(key), "/>"].concat())?;
    }
    path.push('/');
    path.push_str(group(key));
    Ok(path)
}

// A text span overrides its chart title. Runs using one text style can
// be retargeted together. Replacing the text collapses runs to the first.
pub(super) fn writable_title_style(
    xml: &mut Vec<u8>,
    title: Option<&Element>,
    replacement: Option<&str>,
    key: Key,
) -> Result<String> {
    if replacement.map_or(title.is_none(), str::is_empty) {
        return Err(unsupported("set a chart title before formatting it"));
    }
    if let Some(t) = title {
        if t.children().len() > 1 {
            return Err(unsupported("a chart title must have a single paragraph"));
        }
        if let Some(p) = t.children().first() {
            let first = span(t);
            let name = first.and_then(style_ref);
            let count = if replacement.is_some() {
                1
            } else {
                p.children().len()
            };
            if !p.text().trim().is_empty() && !p.children().is_empty() {
                return Err(unsupported(
                    "the title mixes styled runs with unstyled text",
                ));
            }
            if replacement.is_none()
                && p.children().iter().any(|e| {
                    e.local_name() != "span"
                        || e.namespace_uri() != Some(ns::TEXTNS)
                        || style_ref(e) != name
                        || !e.children().is_empty()
                })
            {
                return Err(unsupported(
                    "replace the title text before formatting runs with different styles",
                ));
            }
            if name.is_some() {
                return writable_style(
                    xml,
                    chart_path!("/chart:title/text:p/text:span"),
                    first,
                    key,
                    count,
                );
            }
        }
    }
    writable_style(xml, TITLE, title, key, 1)
}
