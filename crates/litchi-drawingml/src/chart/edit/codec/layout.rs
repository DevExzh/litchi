//! Splice only the requested layout leaves. Layout modes precede coordinates.
use super::{Document, NamespaceKind::Chart, Update, apply_ranges, element};
use crate::chart::{Layout, authoring::Layouts};
use crate::{Error, Result};

pub(crate) fn set(xml: &[u8], changes: &Layouts) -> Result<Vec<u8>> {
    let doc = Document::parse(xml)?;
    let u = Update {
        xml,
        doc: &doc,
        worksheet: false,
    };
    let chart = doc.chart()?;
    let mut patches = Vec::new();
    for (name, layout) in [
        ("plotArea", &changes.plot),
        ("title", &changes.title),
        ("legend", &changes.legend),
    ] {
        let Some(layout) = layout else { continue };
        let target = doc
            .child(chart, name.as_bytes(), Chart)?
            .ok_or_else(|| Error::Invalid(format!("chart has no {name}")))?;
        let container = doc.child(target, b"layout", Chart)?;
        let manual = container
            .map(|i| doc.child(i, b"manualLayout", Chart))
            .transpose()?
            .flatten();
        let prefix = doc.prefix(manual.or(container).unwrap_or(target));
        let mut body = String::new();
        for (leaf, value) in fields(layout) {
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
