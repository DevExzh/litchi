//! Decode the custom geometry's own guides and connection list with the
//! DrawingML codec. Path coordinates have a separate scale and do not
//! participate in connection placement.
use super::{Bounds, Point};
use litchi_drawingml::geometry::{
    AdjustValue, Formula, Limits,
    reader::{CustomGeometryBuilder, GeometryElement as El},
};
use litchi_ooxml_common::xml::{DRAWINGML_NAMESPACE, STRICT_DRAWINGML_NAMESPACE};
use quick_xml::{
    NsReader,
    events::Event,
    name::{Namespace, ResolveResult},
};

pub(super) fn sites(xml: &[u8], b: Bounds) -> Option<Vec<Point>> {
    let mut reader = NsReader::from_reader(xml);
    let mut builder = CustomGeometryBuilder::new(Limits::DEFAULT).ok()?;
    let mut stack = Vec::new();
    let mut in_props = false;
    loop {
        let (ns, event) = reader.read_resolved_event().ok()?;
        let open = matches!(event, Event::Start(_));
        let tag = match event {
            Event::Start(t) | Event::Empty(t) => t,
            Event::End(_) => {
                if let Some(el) = stack.pop()? {
                    builder.close(el).ok()?;
                    if el == El::CustomGeometry {
                        break;
                    }
                }
                continue;
            },
            Event::Eof => return None,
            _ => continue,
        };
        let local = tag.local_name();
        if stack.len() == 1 {
            in_props = local.as_ref() == b"spPr"
                && matches!(
                    ns,
                    ResolveResult::Bound(Namespace(
                        b"http://schemas.openxmlformats.org/presentationml/2006/main"
                            | b"http://purl.oclc.org/ooxml/presentationml/main"
                    ))
                );
        }
        let child = if !matches!(ns,ResolveResult::Bound(Namespace(uri)) if uri==DRAWINGML_NAMESPACE||uri==STRICT_DRAWINGML_NAMESPACE)
        {
            None
        } else if in_props && stack.len() == 2 && local.as_ref() == b"custGeom" {
            Some(El::CustomGeometry)
        } else if let Some(Some(parent)) = stack.last().copied()
            && parent != El::PathList
        {
            builder
                .open(parent, local.as_ref(), &tag, tag.decoder())
                .ok()?
        } else {
            None
        };
        if open {
            stack.push(child);
        } else if let Some(el) = child {
            builder.close(el).ok()?;
        }
    }
    let geometry = builder.finish().ok()?;
    let (w, h) = (b.width() as f64, b.height() as f64);
    let mut guides = std::collections::HashMap::new();
    let coord = |v: &AdjustValue, g: &std::collections::HashMap<&str, f64>| -> Option<f64> {
        let name = match v {
            AdjustValue::Value(n) => return Some(*n as f64),
            AdjustValue::Guide(s) => s.as_str(),
        };
        Some(match name {
            "l" | "t" => 0.,
            "w" | "r" => w,
            "h" | "b" => h,
            "hc" | "wd2" => w * 0.5,
            "vc" | "hd2" => h * 0.5,
            "ss" => w.min(h),
            "ls" => w.max(h),
            _ => *g.get(name)?,
        })
    };
    for guide in geometry.adjust_values.iter().chain(&geometry.guides) {
        let get = |x| coord(x, &guides);
        let value = (|| {
            Some(match &guide.formula {
                Formula::Value { x } => get(x)?,
                Formula::MultiplyDivide { x, y, z } => get(x)? * get(y)? / get(z)?,
                Formula::AddSubtract { x, y, z } => get(x)? + get(y)? - get(z)?,
                Formula::AddDivide { x, y, z } => (get(x)? + get(y)?) / get(z)?,
                Formula::Pin { x, y, z } => get(y)?.max(get(x)?).min(get(z)?),
                Formula::Minimum { x, y } => get(x)?.min(get(y)?),
                Formula::Maximum { x, y } => get(x)?.max(get(y)?),
                _ => return None,
            })
        })();
        if let Some(value) = value.filter(|v| v.is_finite()) {
            guides.insert(guide.name.as_str(), value);
        }
    }
    let mut points = Vec::new();
    for site in geometry.connection_sites {
        let axis = |v: &AdjustValue, len: f64| {
            coord(v, &guides)
                .map(|x| 2. * x / len - 1.)
                .unwrap_or(f64::NAN)
        };
        points.push([axis(&site.position.x, w), axis(&site.position.y, h)]);
    }
    Some(points)
}
