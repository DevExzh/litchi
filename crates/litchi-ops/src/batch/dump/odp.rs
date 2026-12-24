//! Replay top-level ODP drawings. Shape references must point at the new
//! slide's positions, since its XML identifiers are allocated on attachment.
use super::{Code, ElementKind, Error, Out, Props, Result};
use crate::{
    Key,
    format::odp::{Node, connector},
    value::{Length, LengthContext},
};
use litchi_odp::scene::ObjectKind;
use std::collections::HashMap;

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
    let limits = crate::transaction::SemanticLimits::default();
    let full = |out: &mut Out| {
        if out.items.len() < limits.max_operations() {
            return false;
        }
        out.warnings.push(Error::new(
            Code::UnsupportedProperty,
            "ODP dump omitted remaining drawings and slides at the batch operation limit",
        ));
        true
    };
    for (index, page) in scene.pages().iter().enumerate() {
        if full(out) {
            break;
        }
        let path = format!("/slide[{}]", index + 1);
        let mut omitted = page.notes().is_some() || page.style_name().is_some();
        let mut props = Props::new();
        if let Some(name) = page
            .name()
            .filter(|s| !s.is_empty() && names.insert((*s).to_owned()))
        {
            if index != 0 || name != "page1" {
                props.push(Key::wire("name"), name.to_owned());
            }
        } else {
            let mut name = format!("Slide {}", index + 1);
            while names.contains(name.as_str()) {
                name.push('_');
            }
            names.insert(name.clone());
            props.push(Key::wire("name"), name);
            omitted = true;
        }
        if index == 0 {
            out.set(&path, props)
        } else {
            out.add("/", ElementKind::Slide, props)
        }
        let mut ids = HashMap::new();
        let mut number = 0usize;
        for object in page.objects() {
            if matches!(object.kind(), ObjectKind::Line | ObjectKind::Connector) {
                continue;
            }
            if !object.children().is_empty()
                || object.table().is_some()
                || object.href().is_some()
                || object.transform().is_some()
            {
                omitted = true;
                continue;
            }
            let [Some(w), Some(h)] = [object.width(), object.height()]
                .map(|s| Length::parse_in(s?, LengthContext::Extent).ok())
            else {
                omitted = true;
                continue;
            };
            if full(out) {
                return file.check_source();
            }
            number += 1;
            if let Some(id) = object.id() {
                ids.insert(id, number);
            }
            let mut props = Props::new();
            props.push(Key::wire("width"), w);
            props.push(Key::wire("height"), h);
            for (key, value) in [("x", object.x()), ("y", object.y())] {
                if let Some(len) = value.and_then(|s| Length::parse(s).ok()) {
                    props.push(Key::wire(key), len);
                }
            }
            if let Some(name) = object.name().filter(|s| !s.is_empty()) {
                props.push(Key::wire("name"), name.to_owned());
            }
            let label = object.text();
            if !label.is_empty() {
                props.push(Key::wire("text"), label);
            }
            omitted |= object.kind() != ObjectKind::Frame || object.style_name().is_some();
            out.add(&path, ElementKind::Shape, props);
        }
        for object in page
            .objects()
            .iter()
            .filter(|o| matches!(o.kind(), ObjectKind::Line | ObjectKind::Connector))
        {
            if full(out) {
                return file.check_source();
            }
            let Some(bounds) = connector::points(scene, xml, object).and_then(connector::bounds)
            else {
                omitted = true;
                continue;
            };
            if object.transform().is_some() || bounds[2..].iter().any(|v| *v > i64::from(i32::MAX))
            {
                omitted = true;
                continue;
            }
            let mut props = Props::new();
            for (key, v) in ["x", "y", "width", "height"].into_iter().zip(bounds) {
                props.push(Key::wire(key), Length::from_emu(v));
            }
            if let Some(name) = object.name().filter(|s| !s.is_empty()) {
                props.push(Key::wire("name"), name.to_owned())
            }
            let cache = connector::Properties::default();
            for key in ["shape", "color", "lineWidth"] {
                if let Some(value) = cache.get(file, object, key) {
                    match value {
                        crate::node::Value::Text(t) => props.push(Key::wire(key), t.into_owned()),
                        crate::node::Value::Length(l)
                            if l.coerced_in(LengthContext::LineWidth).is_some() =>
                        {
                            props.push(Key::wire(key), l)
                        },
                        _ => omitted = true,
                    }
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
                props.push(Key::wire(["from", "to"][i]), n.to_string());
                props.push(
                    Key::wire(["fromIdx", "toIdx"][i]),
                    i64::from(connector::reverse(site)),
                );
            }
            let label = object.text();
            if !label.is_empty() {
                props.push(Key::wire("text"), label);
            }
            out.add(&path, ElementKind::Connector, props);
        }
        if omitted {
            out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                format!("ODP dump omitted unsupported content or formatting on {path}"),
            ));
        }
    }
    file.check_source()
}
