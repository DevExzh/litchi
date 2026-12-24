//! Replay top-level ODP drawings. Shape references must point at the new
//! slide's positions, since its XML identifiers are allocated on attachment.
use super::{Code, ElementKind, Error, Out, Props, Result};
use crate::{
    Key, PropValue,
    format::odp::{Node, connector},
    node::Value,
    value::{Length, LengthContext},
};
use litchi_odp::scene::{Object, ObjectKind};
use std::collections::HashMap;

#[inline(never)]
fn put(props: &mut Props<'static>, key: &'static str, value: PropValue<'static>) {
    props.push(Key::canonical(key), value);
}

fn is_connector(object: &Object) -> bool {
    matches!(object.kind(), ObjectKind::Line | ObjectKind::Connector)
}

pub(super) fn presentation(out: &mut Out, root: &Node<'_>) -> Result<()> {
    let file = root.file();
    file.check_source()?;
    let scene = root.scene();
    if scene.pages().is_empty() {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "replaying an empty ODP deck retains the template slide",
        ));
        return file.check_source();
    }
    let xml = file.content_xml()?;
    let mut names = std::collections::HashSet::new();
    let mut budget = Budget::default();
    let decorations = connector::Decorations::default();
    for (index, page) in scene.pages().iter().enumerate() {
        let path = format!("/slide[{}]", index + 1);
        let mut lost = [false; 5];
        let mut omitted = page.notes().is_some() || page.style_name().is_some();
        let mut props = Props::new();
        if let Some(name) = page
            .name()
            .filter(|s| !s.is_empty() && names.insert((*s).to_owned()))
        {
            if index != 0 || name != "page1" {
                put(&mut props, "name", name.to_owned().into());
            }
        } else {
            let mut name = format!("Slide {}", index + 1);
            while names.contains(name.as_str()) {
                name.push('_');
            }
            names.insert(name.clone());
            put(&mut props, "name", name.into());
            omitted = true;
        }
        if !budget.admit(out, &props, true) {
            break;
        }
        if index == 0 {
            out.set(&path, props)
        } else {
            out.add("/", ElementKind::Slide, props)
        }
        let mut ids = HashMap::new();
        let mut number = 0usize;
        let mut runs = [0u8; 2];
        // Attachments may refer to later shapes. Publish the boxes first.
        let objects = page.objects();
        let boxes = objects.iter().filter(|o| !is_connector(o));
        let lines = objects.iter().filter(|o| is_connector(o));
        for object in boxes.chain(lines) {
            let line = is_connector(object);
            let points = if line {
                if !lost[0] || !lost[1] {
                    let [dash, markers] = decorations.get(file, scene, xml, object);
                    lost[0] |= dash;
                    lost[1] |= markers;
                }
                lost[2] |=
                    scene.connector_attribute(xml, object, "type").as_deref() == Some("lines");
                lost[3] |= scene
                    .connector_attribute(xml, object, "line-skew")
                    .is_some();
                connector::points(scene, xml, object)
            } else if object.children().is_empty()
                && object.table().is_none()
                && object.href().is_none()
            {
                connector::rectangle(object)
            } else {
                None
            };
            let Some(bounds) = points.and_then(connector::bounds) else {
                omitted = true;
                continue;
            };
            if object.transform().is_some() || bounds[2..].iter().any(|v| *v > i64::from(i32::MAX))
            {
                omitted = true;
                continue;
            }
            let mut props = Props::with_capacity(13);
            for (key, v) in ["x", "y", "width", "height"].into_iter().zip(bounds) {
                put(&mut props, key, PropValue::Length(Length::from_emu(v)));
            }
            if let Some(name) = object.name().filter(|s| !s.is_empty()) {
                put(&mut props, "name", name.to_owned().into());
            }
            let label = object.text();
            if !label.is_empty() {
                put(&mut props, "text", label.into());
            }
            // The first insertion can expand an empty page or publish
            // the preceding run. Subsequent appends of that kind share a splice.
            let count = &mut runs[usize::from(line)];
            if !budget.admit(out, &props, *count < 2) {
                return file.check_source();
            }
            *count = count.saturating_add(1);
            if !line {
                number += 1;
                if let Some(id) = object.id() {
                    ids.insert(id, number);
                }
                omitted |= object.kind() != ObjectKind::Frame || object.style_name().is_some();
                out.add(&path, ElementKind::Shape, props);
                continue;
            }
            let cache = connector::Properties::default();
            for (index, key) in [
                (connector::SHAPE, "shape"),
                (connector::COLOR, "color"),
                (connector::WIDTH, "lineWidth"),
            ] {
                let Some(value) = cache.get(file, object, index) else {
                    continue;
                };
                match value {
                    Value::Text(t) => put(&mut props, key, PropValue::Text(t)),
                    Value::Length(l) if l.coerced_in(LengthContext::LineWidth).is_some() => {
                        put(&mut props, key, PropValue::Length(l))
                    },
                    _ => omitted = true,
                }
            }
            let mut first = None;
            for i in 0..2 {
                let Some(id) = scene.connector_attribute(xml, object, connector::IDS[i]) else {
                    continue;
                };
                let site = scene
                    .connector_attribute(xml, object, connector::SITES[i])
                    .and_then(|s| s.parse::<u32>().ok())
                    .unwrap_or(0);
                let Some(&n) = ids
                    .get(id.as_str())
                    .filter(|&&n| Some(n) != first && site < 4)
                else {
                    omitted = true;
                    continue;
                };
                first = Some(n);
                put(&mut props, ["from", "to"][i], n.to_string().into());
                put(
                    &mut props,
                    ["fromIdx", "toIdx"][i],
                    PropValue::Int(i64::from(connector::reverse(site))),
                );
            }
            lost[4] |= first.is_none() && points.is_some_and(|[x, y, u, v]| x > u || y > v);
            out.add(&path, ElementKind::Connector, props);
        }
        for (skip, what) in lost.into_iter().zip([
            "connector dash patterns",
            "connector arrowheads",
            "connector draw:type=lines routing",
            "connector draw:line-skew",
            "connector free line direction",
        ]) {
            if skip {
                warn(out, what, &path);
            }
        }
        if omitted {
            warn(out, "unsupported content or formatting", &path);
        }
    }
    file.check_source()
}

#[inline(never)]
fn warn(out: &mut Out, what: &str, path: &str) {
    out.warnings.push(Error::new(
        Code::UnsupportedProperty,
        format!("ODP dump omitted {what} on {path}"),
    ));
}

// Replay retains a before and after package at each splice. Charge the blank
// ZIP, the growing document, and the expanded XML of authored text separately.
#[derive(Default)]
struct Budget {
    xml: usize,
    package: usize,
    retained: usize,
}

impl Budget {
    #[inline(never)]
    fn admit(&mut self, out: &mut Out, props: &Props<'_>, new_step: bool) -> bool {
        let limits = crate::transaction::SemanticLimits::default();
        let mut text = 0;
        for (_, v) in props.iter() {
            if let Some(value) = v.as_text() {
                for byte in value.bytes() {
                    text += match byte {
                        b'&' | b'<' | b'>' | b'"' => 6,
                        b'\t' | b'\n' | b'\r' | b' ' => 24,
                        _ => 1,
                    };
                }
            }
        }
        // Allow for a route, references, and a new automatic style. The
        // repeated tag and attribute names compress within the ZIP member.
        self.xml += 1280 + text;
        self.package += 160 + text;
        self.retained += if new_step {
            2 * (4096 + self.package)
        } else {
            2 * (160 + text)
        };
        if out.items.len() >= limits.max_operations()
            || self.xml + 8192 > litchi_odf_common::package::MAX_CONTENT_REPLACEMENT_BYTES
            || self.retained > limits.max_snapshot_bytes()
        {
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                "ODP dump omitted remaining drawings and slides to stay within replay limits",
            ));
            return false;
        }
        true
    }
}
