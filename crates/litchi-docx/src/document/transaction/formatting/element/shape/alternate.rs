//! A single Word shape choice and its optional legacy representation.

use super::{Edits, Result, Tree, WPS, check, invalid, unsupported, with_attribute};
use crate::picture_spans::without_attribute;
use litchi_drawingml::chart::edit::formatting::{Color, Fill};
use litchi_ooxml_common::mce::NAMESPACE as MC;

const OFFICE: &str = "urn:schemas-microsoft-com:office:office";
const VML: &str = "urn:schemas-microsoft-com:vml";

/// Match the raw wrapper, independently of the prefix selected by the producer.
/// [MS-ODRAWXML] 2.2.7.3 puts the full drawing inside a run-level choice.
pub(super) fn fallback(tree: &Tree, drawing: usize, data: usize, w: &str) -> Result<Option<usize>> {
    let el = &tree.elements;
    let choice = el[drawing].parent.ok_or_else(unsupported)?;
    let wrapper = el[choice].parent.ok_or_else(unsupported)?;
    let run = el[wrapper].parent.ok_or_else(unsupported)?;
    let mut branches = tree.children(wrapper);
    let required = el[choice]
        .attribute(b"Requires")
        .ok_or_else(unsupported)?
        .trim();
    if !el[wrapper].is(b"AlternateContent")
        || branches.next() != Some(choice)
        || !tree.children(choice).eq([drawing])
        || tree.children(drawing).count() != 1
        || tree.children(data).count() != 1
        || el[data].attribute(b"uri") != Some(WPS)
        || required.is_empty()
        || !super::bound(tree, choice, required.as_bytes(), WPS)
    {
        return Err(unsupported());
    }
    check(tree, run, w)?;
    check(tree, wrapper, MC)?;
    check(tree, choice, MC)?;
    for (i, e) in el
        .iter()
        .enumerate()
        .skip(wrapper + 1)
        .take_while(|(_, e)| e.depth > el[wrapper].depth)
    {
        if matches!(
            &*e.local,
            b"AlternateContent"
                | b"wpg"
                | b"inkML"
                | b"wgp"
                | b"grpSp"
                | b"group"
                | b"wpc"
                | b"ink"
                | b"contentPart"
                | b"chart"
                | b"chartEx"
        ) || (e.is(b"drawing") && i != drawing)
            || (e.is(b"graphicData") && i != data)
        {
            return Err(unsupported());
        }
    }
    let Some(fallback) = branches.next() else {
        return Ok(None);
    };
    check(tree, fallback, MC)?;
    if !el[fallback].is(b"Fallback") || branches.next().is_some() {
        return Err(unsupported());
    }
    let mut children = tree.children(fallback);
    let Some(pict) = children.next() else {
        return Ok(None);
    };
    check(tree, pict, w)?;
    if !el[pict].is(b"pict") || children.next().is_some() {
        return Err(unsupported());
    }
    let mut shape = None;
    for i in tree.children(pict) {
        check(tree, i, VML)?;
        if el[i].is(b"shapetype") {
            continue;
        }
        if !matches!(
            &*el[i].local,
            b"shape" | b"rect" | b"roundrect" | b"oval" | b"line" | b"polyline" | b"arc" | b"curve"
        ) || shape.replace(i).is_some()
        {
            return Err(unsupported());
        }
    }
    Ok(shape)
}

fn points(emu: i64) -> Result<String> {
    let value = f64::from(i32::try_from(emu).map_err(|_| invalid())?) / 12_700.;
    Ok(format!("{value}pt"))
}

fn set_style(style: &mut String, key: &str, value: &str) {
    // Word's percentage settings take precedence over absolute measurements.
    let relative = match key {
        "width" => "mso-width-percent",
        "height" => "mso-height-percent",
        "margin-left" => "mso-left-percent",
        "margin-top" => "mso-top-percent",
        _ => "",
    };
    let mut new = String::new();
    let mut found = false;
    for item in style.split_inclusive(';') {
        let Some((name, _)) = item.split_once(':') else {
            new.push_str(item);
            continue;
        };
        if name.trim().eq_ignore_ascii_case(key) {
            new.push_str(name);
            new.push(':');
            new.push_str(value);
            if item.ends_with(';') {
                new.push(';');
            }
            found = true;
        } else if !name.trim().eq_ignore_ascii_case(relative) {
            new.push_str(item);
        }
    }
    if !found {
        if !new.is_empty() && !new.ends_with(';') {
            new.push(';');
        }
        new.push_str(key);
        new.push(':');
        new.push_str(value);
    }
    *style = new;
}

// Only properties that actually changed in the selected DrawingML branch
// participate in the fallback update.
#[derive(Default)]
pub(super) struct Changes<'a> {
    pub(super) extent: [Option<i64>; 2],
    pub(super) placement: Option<crate::drawing::FloatingPosition>,
    pub(super) alt: Option<&'a str>,
    pub(super) text: Option<&'a str>,
    pub(super) fill: Option<&'a Fill>,
    pub(super) line: Option<&'a Fill>,
    pub(super) line_width: Option<u32>,
    pub(super) unmapped: bool,
}

fn layout(change: &Changes<'_>, style: &mut String) -> Result<()> {
    for (key, value) in ["width", "height"].into_iter().zip(change.extent) {
        if let Some(n) = value {
            set_style(style, key, &points(n)?);
        }
    }
    if let Some(pos) = &change.placement {
        set_style(style, "position", "absolute");
        for (axis, offset, key, origin) in [
            (
                &pos.horizontal,
                "margin-left",
                "mso-position-horizontal",
                "mso-position-horizontal-relative",
            ),
            (
                &pos.vertical,
                "margin-top",
                "mso-position-vertical",
                "mso-position-vertical-relative",
            ),
        ] {
            if let Some(n) = axis.offset {
                set_style(style, offset, &points(n)?);
                set_style(style, key, "absolute");
            }
            if let Some(a) = &axis.alignment {
                set_style(style, key, a);
            }
            if let Some(r) = axis.relative.as_deref() {
                set_style(
                    style,
                    origin,
                    match r {
                        "column" | "paragraph" => "text",
                        "character" => "char",
                        "leftMargin" => "left-margin-area",
                        "rightMargin" => "right-margin-area",
                        "topMargin" => "top-margin-area",
                        "bottomMargin" => "bottom-margin-area",
                        "insideMargin" => "inner-margin-area",
                        "outsideMargin" => "outer-margin-area",
                        other => other,
                    },
                );
            }
        }
    }
    Ok(())
}

pub(super) fn sync(
    change: &Changes<'_>,
    xml: &[u8],
    tree: &Tree,
    shape: usize,
    sp: usize,
    w: &str,
    edits: &mut Edits,
) -> Result<()> {
    let el = &tree.elements;
    let v = &el[shape];
    let simple = |paint: Option<&Fill>| {
        matches!(paint, None | Some(Fill::None | Fill::Solid(Color::Rgb(_))))
    };
    // Keep the Fallback/pict envelope and shared shapetype declarations. An
    // empty pict draws nothing when no faithful VML equivalent is available.
    // VML draws these paths from absolute endpoints, ignoring margin offsets.
    let moved = change
        .placement
        .as_ref()
        .is_some_and(|p| p.horizontal.offset.is_some() || p.vertical.offset.is_some());
    let visual = change.extent != [None; 2]
        || change.placement.is_some()
        || change.fill.is_some()
        || change.line.is_some()
        || change.line_width.is_some()
        || change.text.is_some();
    if change.unmapped
        || change.placement.as_ref().is_some_and(|p| {
            p.wrap.is_some() || p.behind_text.is_some() || p.relative_height.is_some()
        })
        || !simple(change.fill)
        || !simple(change.line)
        || (visual && tree.child(shape, b"imagedata").is_some())
        || (matches!(&*v.local, b"line" | b"polyline" | b"curve")
            && (moved || change.extent != [None; 2]))
    {
        edits.push((v.start..v.end, Vec::new()));
        return Ok(());
    }
    let mut tag = xml[v.start..v.tag_end].to_vec();
    // Word can otherwise restore the original DrawingML from this embedded copy.
    for (key, _) in &v.attributes {
        if let Some(prefix) = key.strip_suffix(b":gfxdata")
            && super::bound(tree, shape, prefix, OFFICE)
        {
            tag = without_attribute(&tag, std::str::from_utf8(key).map_err(|_| unsupported())?)
                .ok_or_else(unsupported)?;
        }
    }
    if let Some(alt) = change.alt {
        tag = with_attribute(&tag, "alt", alt).ok_or_else(invalid)?;
    }
    if change.extent != [None; 2] || change.placement.is_some() {
        let mut style = v.attribute(b"style").unwrap_or_default().to_owned();
        layout(change, &mut style)?;
        if let Some(pos) = &change.placement {
            for i in tree.children(shape).filter(|&i| el[i].is(b"wrap")) {
                let wrap = &el[i];
                if !super::bound(
                    tree,
                    i,
                    &wrap.prefix,
                    "urn:schemas-microsoft-com:office:word",
                ) {
                    continue;
                }
                let mut bytes = xml[wrap.start..wrap.tag_end].to_vec();
                for (key, axis) in [("anchorx", &pos.horizontal), ("anchory", &pos.vertical)] {
                    if axis.relative.is_some() {
                        bytes = without_attribute(&bytes, key).ok_or_else(invalid)?;
                    }
                }
                edits.push((wrap.start..wrap.tag_end, bytes));
            }
        }
        tag = with_attribute(&tag, "style", &style).ok_or_else(invalid)?;
    }
    let weight = change
        .line_width
        .map(|n| points(i64::from(n)))
        .transpose()?;
    if let Some(value) = &weight {
        tag = with_attribute(&tag, "strokeweight", value).ok_or_else(invalid)?;
    }
    for (paint, child, flag, key, owner) in [
        (change.fill, "fill", "filled", "fillcolor", Some(sp)),
        (
            change.line,
            "stroke",
            "stroked",
            "strokecolor",
            tree.child(sp, b"ln"),
        ),
    ] {
        let color = match paint {
            Some(Fill::Solid(Color::Rgb(c))) => Some(format!("#{c}")),
            _ => None,
        };
        let on = if color.is_some() { "t" } else { "f" };
        if paint.is_some() {
            tag = with_attribute(&tag, flag, on).ok_or_else(invalid)?;
            if let Some(c) = &color {
                tag = with_attribute(&tag, key, c).ok_or_else(invalid)?;
            }
        }
        if tree.child(shape, child.as_bytes()).is_some() {
            let i = super::only_child(tree, shape, child.as_bytes(), VML)?;
            let e = &el[i];
            let mut sub = xml[e.start..e.tag_end].to_vec();
            if paint.is_some() {
                if e.attribute(b"on").is_some() {
                    sub = with_attribute(&sub, "on", on).ok_or_else(invalid)?;
                }
                if let Some(c) = &color {
                    if e.attribute(b"color").is_some() {
                        sub = with_attribute(&sub, "color", c).ok_or_else(invalid)?;
                    }
                    let kind = if child == "fill" { "type" } else { "filltype" };
                    if e.attribute(kind.as_bytes()).is_some() {
                        sub = with_attribute(&sub, kind, "solid").ok_or_else(invalid)?;
                    }
                    if let Some(owner) = owner
                        && tree.children(owner).any(|j| {
                            super::FILLS.iter().any(|name| el[j].is(name.as_bytes()))
                                && el[j + 1..]
                                    .iter()
                                    .take_while(|d| d.depth > el[j].depth)
                                    .any(|d| d.is(b"alpha"))
                        })
                    {
                        sub = without_attribute(&sub, "opacity").ok_or_else(invalid)?;
                    }
                    if child == "fill" {
                        for j in tree.children(i) {
                            let ext = &el[j];
                            if ext.is(b"fill") && super::bound(tree, j, &ext.prefix, OFFICE) {
                                edits.push((ext.start..ext.end, Vec::new()));
                            }
                        }
                    }
                }
            }
            if child == "stroke"
                && let Some(value) = &weight
                && e.attribute(b"weight").is_some()
            {
                sub = with_attribute(&sub, "weight", value).ok_or_else(invalid)?;
            }
            edits.push((e.start..e.tag_end, sub));
        }
    }
    if let Some(text) = change.text {
        let owner = super::only_child(tree, shape, b"textbox", VML)?;
        super::story::rewrite(xml, tree, owner, w, text, edits)?;
    }
    edits.push((v.start..v.tag_end, tag));
    Ok(())
}
