//! Splice only the requested layout leaves. Layout modes precede coordinates.
use super::{Document, NamespaceKind::Chart, Update, apply_ranges, element};
use crate::chart::{Layout, authoring::Layouts};
use crate::{Error, Result};

/// Coordinates to restore to automatic placement, in x, y, width, height order.
/// Each reset also removes the corresponding mode.
#[derive(Clone, Debug, Default)]
pub struct LayoutReset {
    /// Plot rectangle.
    pub plot: [bool; 4],
    /// Title rectangle.
    pub title: [bool; 4],
    /// Legend rectangle.
    pub legend: [bool; 4],
}

pub(crate) fn set(xml: &[u8], changes: &Layouts, reset: &LayoutReset) -> Result<Vec<u8>> {
    let doc = Document::parse(xml)?;
    let u = Update {
        xml,
        doc: &doc,
        worksheet: false,
    };
    let chart = doc.chart()?;
    let mut patches = Vec::new();
    for (name, layout, clear) in [
        ("plotArea", &changes.plot, reset.plot),
        ("title", &changes.title, reset.title),
        ("legend", &changes.legend, reset.legend),
    ] {
        if layout.is_none() && !clear.contains(&true) {
            continue;
        }
        let target = doc
            .child(chart, name.as_bytes(), Chart)?
            .ok_or_else(|| Error::Invalid(format!("chart has no {name}")))?;
        let container = doc.child(target, b"layout", Chart)?;
        let manual = container
            .map(|i| doc.child(i, b"manualLayout", Chart))
            .transpose()?
            .flatten();
        let Some(layout) = layout else {
            if let (Some(parent), Some(wrapper)) = (manual, container) {
                reset_layout(&u, parent, wrapper, name, clear, &mut patches);
            }
            continue;
        };
        let prefix = doc.prefix(manual.or(container).unwrap_or(target));
        let mut body = String::new();
        // After the target, modes and values both follow x, y, w, h order.
        for (i, (leaf, value)) in fields(layout).into_iter().enumerate() {
            if i != 0 && clear[(i - 1) % 4] {
                if value.is_some() {
                    return Err(Error::Invalid(format!("conflicting chart layout {leaf}")));
                }
                if let Some(parent) = manual
                    && let Some(child) = doc.child(parent, leaf.as_bytes(), Chart)?
                {
                    let n = doc.node(child);
                    patches.push((n.start..n.end, String::new()));
                }
                continue;
            }
            let Some(value) = value else { continue };
            if let Some(parent) = manual
                && !doc.node(parent).is_empty()
            {
                if let Some(child) = doc.child(parent, leaf.as_bytes(), Chart)? {
                    if let Some(old) = doc.attribute_from(xml, child, b"val")?
                        && let Ok(n) = value.parse::<f64>()
                        && std::str::from_utf8(&old)
                            .ok()
                            .and_then(|s| s.parse::<f64>().ok())
                            == Some(n)
                    {
                        continue;
                    }
                    patches.push(u.attribute(child, "val", &value, false)?);
                } else {
                    let tag = u.leaf(&prefix, leaf, &format!(r#" val="{value}""#));
                    patches.push(u.insert_ordered(parent, leaf, Chart, tag)?);
                }
            } else {
                body.push_str(&u.leaf(&prefix, leaf, &format!(r#" val="{value}""#)));
            }
        }
        if body.is_empty() {
            continue;
        }
        if let Some(parent) = manual {
            patches.push(u.insert_ordered(parent, "layoutTarget", Chart, body)?);
        } else {
            let fragment = element(&prefix, "manualLayout", "", &body);
            if let Some(parent) = container {
                patches.push(u.insert_ordered(parent, "manualLayout", Chart, fragment)?);
            } else {
                let fragment = element(&prefix, "layout", "", &fragment);
                if name == "plotArea" {
                    let at = doc.node(target).open_end;
                    patches.push((at..at, fragment));
                } else {
                    patches.push(u.insert_ordered(target, "layout", Chart, fragment)?);
                }
            }
        }
    }
    apply_ranges(xml, patches)
}

// Only discard an empty wrapper if it has no attributes, comments or
// extension children. Use the same empty layout spelling as chart creation.
fn reset_layout(
    u: &Update<'_>,
    parent: usize,
    wrapper: usize,
    name: &str,
    clear: [bool; 4],
    patches: &mut Vec<(std::ops::Range<usize>, String)>,
) {
    let doc = u.doc;
    let fields = fields(&Layout::default());
    let mut removed = Vec::new();
    let mut keep = false;
    let start = patches.len();
    for id in u.children(parent) {
        let n = doc.node(id);
        if doc.matches_namespace(n, Chart)
            && let Some(i) = fields
                .iter()
                .position(|(leaf, _)| leaf.as_bytes() == n.local)
        {
            removed.push(n.start..n.end);
            if i != 0 && clear[(i - 1) % 4] {
                patches.push((n.start..n.end, String::new()));
            } else if i >= 5 {
                keep = true;
            }
        }
    }
    if keep || (patches.len() == start && clear != [true; 4]) {
        return;
    }
    // Drop the target and redundant modes with the last coordinate.
    patches.truncate(start);
    let bare = |id, ranges: &[std::ops::Range<usize>]| {
        let n = doc.node(id);
        let mut at = n.open_end;
        n.open_end == n.start + n.qname.len() + 2 + usize::from(n.is_empty())
            && ranges.iter().all(|r| {
                let gap = &u.xml[at..r.start];
                at = r.end;
                gap.trim_ascii().is_empty()
            })
            && u.xml[at..n.close_start.unwrap_or(n.end)]
                .trim_ascii()
                .is_empty()
    };
    let manual = doc.node(parent);
    let span = manual.start..manual.end;
    if !bare(parent, &removed) {
        patches.extend(removed.into_iter().map(|r| (r, String::new())));
    } else if bare(wrapper, std::slice::from_ref(&span)) {
        let n = doc.node(wrapper);
        let replacement = if name == "plotArea" {
            element(&doc.prefix(wrapper), "layout", "", "")
        } else {
            String::new()
        };
        patches.push((n.start..n.end, replacement));
    } else {
        patches.push((span, String::new()));
    }
}

fn fields(layout: &Layout) -> [(&'static str, Option<String>); 9] {
    [
        (
            "layoutTarget",
            layout.target.map(|v| v.xml_value().to_owned()),
        ),
        ("xMode", layout.x_mode.map(|v| v.xml_value().to_owned())),
        ("yMode", layout.y_mode.map(|v| v.xml_value().to_owned())),
        ("wMode", layout.width_mode.map(|v| v.xml_value().to_owned())),
        (
            "hMode",
            layout.height_mode.map(|v| v.xml_value().to_owned()),
        ),
        ("x", layout.x.map(|v| v.to_string())),
        ("y", layout.y.map(|v| v.to_string())),
        ("w", layout.width.map(|v| v.to_string())),
        ("h", layout.height.map(|v| v.to_string())),
    ]
}
