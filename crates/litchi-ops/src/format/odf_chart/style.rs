//! Title runs and automatic styles in embedded ODF charts.

use super::{Key, STYLES, TITLE, change, invalid, set_attribute, unsupported};
use crate::Result;
use crate::raw::{Action, xpath::Document};
use litchi_odf_common::{chart::Element, namespace as ns};

use Key::{Bold, Color, Font, Size};

// ODF stores three independent font choices in Western, Asian and
// complex-script order. The chart property applies to all three.
static FONTS: [[&str; 3]; 3] = [
    [
        "fo:font-family",
        "style:font-family-asian",
        "style:font-family-complex",
    ],
    [
        "fo:font-size",
        "style:font-size-asian",
        "style:font-size-complex",
    ],
    [
        "fo:font-weight",
        "style:font-weight-asian",
        "style:font-weight-complex",
    ],
];
static FACE_NAMES: [&str; 3] = [
    "style:font-name",
    "style:font-name-asian",
    "style:font-name-complex",
];

pub(super) fn script_attributes(key: Key) -> Option<&'static [&'static str; 3]> {
    Some(
        &FONTS[match key {
            Font => 0,
            Size => 1,
            Bold => 2,
            _ => return None,
        }],
    )
}

pub(super) fn script(text: &str) -> usize {
    scripts(text).next().unwrap_or(0)
}

// The script of each letter, as an index into the attribute tables.
fn scripts(text: &str) -> impl Iterator<Item = usize> {
    text.chars()
        .filter(|c| c.is_alphabetic())
        .map(|c| match u32::from(c) {
            0x1100..=0x11ff
            | 0x2e80..=0xa4cf
            | 0xac00..=0xd7ff
            | 0xf900..=0xfaff
            | 0xff66..=0xffdc
            | 0x20000..=0x323af => 1,
            0x0590..=0x109f | 0x1780..=0x17ff | 0xfb1d..=0xfdff | 0xfe70..=0xfeff => 2,
            _ => 0,
        })
}

#[inline(never)]
fn span(title: &Element) -> Option<&Element> {
    let paragraph = title.children().first()?;
    let run = paragraph.children().first()?;
    (run.namespace_uri() == Some(ns::TEXTNS) && run.local_name() == "span").then_some(run)
}

#[inline(never)]
fn style_ref(el: &Element) -> Option<&str> {
    let namespace = if el.namespace_uri() == Some(ns::TEXTNS) {
        ns::TEXTNS
    } else {
        ns::CHARTNS
    };
    el.attribute(Some(namespace), "style-name")
}

#[inline(never)]
pub(super) fn style(doc: &Document<'_>, el: &Element) -> Option<(usize, usize)> {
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

pub(super) fn style_value(doc: &Document<'_>, el: &Element, key: Key) -> Option<String> {
    script_value(doc, el, key, None)
}

/// Whether every script in `text` has the size or weight of the first one,
/// which is the value a title reports.
pub(super) fn uniform(doc: &Document<'_>, title: &Element, text: &str, key: Key) -> bool {
    let first = script(text);
    let value = |index| script_value(doc, title, key, Some(index));
    (0..FACE_NAMES.len())
        .filter(|&i| i != first && scripts(text).any(|s| s == i))
        .all(|i| value(i) == value(first))
}

#[inline(never)]
fn script_value(
    doc: &Document<'_>,
    el: &Element,
    key: Key,
    script_index: Option<usize>,
) -> Option<String> {
    let run = if matches!(key, Font | Size | Bold | Color) {
        span(el).filter(|_| el.children()[0].text().trim().is_empty() || doc.starts_with_span())
    } else {
        None
    };
    let attrs = script_attributes(key);
    let index = if attrs.is_some() {
        script_index.unwrap_or_else(|| {
            run.or_else(|| el.children().first())
                .map_or(0, |r| script(r.text()))
        })
    } else {
        0
    };
    for owner in run.into_iter().chain(std::iter::once(el)) {
        let Some((_, id)) = style(doc, owner) else {
            continue;
        };
        let Some(props) = doc.child(id, group(key)) else {
            continue;
        };
        let attr = attrs.map_or_else(|| key.attribute(), |a| a[index]);
        if let Some(value) = doc.attribute(props, attr) {
            return Some(value);
        }
        if key == Font
            && let Some(name) = doc.attribute(props, FACE_NAMES[index])
        {
            return Some(name);
        }
    }
    None
}

#[inline(never)]
pub(super) fn set_title(
    xml: &mut Vec<u8>,
    parent: &str,
    axis: Option<usize>,
    existing: Option<&Element>,
    text: &str,
) -> Result<()> {
    let path = || [parent, "/chart:title"].concat();
    if text.is_empty() {
        if let Some(title) = existing {
            change(xml, &path(), Action::Remove, "")?;
            remove_unused(xml, title, "chart:style-name")?;
            if let Some(paragraph) = title.children().first() {
                let mut previous = None;
                for run in paragraph.children() {
                    if run.local_name() == "span" && style_ref(run) != previous {
                        remove_unused(xml, run, "text:style-name")?;
                        previous = style_ref(run);
                    }
                }
            }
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

// Only consider styles referenced by the removed title. Another
// element or an automatic child style can still depend on one of them.
fn remove_unused(xml: &mut Vec<u8>, owner: &Element, attr: &str) -> Result<()> {
    let Some(name) = style_ref(owner) else {
        return Ok(());
    };
    let doc = Document::parse(xml)?;
    if let Some((index, _)) = style(&doc, owner)
        && !doc.shared_style(attr, name, 0)
    {
        change(xml, &style_path(index + 1), Action::Remove, "")?;
    }
    Ok(())
}

#[inline(never)]
fn style_path(ordinal: usize) -> String {
    format!("{STYLES}/style:style[{ordinal}]")
}

// Prefer the current style's ordinal. Producer names are data, never XPath.
#[inline(never)]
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
    let mut path = style_path(ordinal);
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

pub(super) fn check_runs(title: Option<&Element>) -> Result<()> {
    let Some(p) = title.and_then(|t| t.children().first()) else {
        return Ok(());
    };
    let name = title.and_then(span).and_then(style_ref);
    if p.children().iter().any(|e| {
        e.local_name() != "span"
            || e.namespace_uri() != Some(ns::TEXTNS)
            || style_ref(e) != name
            || !p.text().trim().is_empty()
            || !e.children().is_empty()
    }) {
        return Err(unsupported(
            "replace the title text before formatting runs with different styles",
        ));
    }
    Ok(())
}

// A replacement collapses multiple runs into the first run.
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
        if let Some(first) = span(t).filter(|e| style_ref(e).is_some())
            && (t.children()[0].text().trim().is_empty()
                || Document::parse(xml)?.starts_with_span())
        {
            let count = if replacement.is_some() {
                1
            } else {
                t.children()[0].children().len()
            };
            return writable_style(
                xml,
                chart_path!("/chart:title/text:p/text:span"),
                Some(first),
                key,
                count,
            );
        }
    }
    writable_style(xml, TITLE, title, key, 1)
}
