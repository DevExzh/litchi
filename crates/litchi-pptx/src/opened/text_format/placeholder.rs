//! Slide text inherits paragraph defaults, not the example runs in a design.
use super::{
    DML_NAMESPACE, NamespaceResolver, Result, STRICT_DML_NAMESPACE, Splices, TextAssignment,
    TextProperties, TextTarget, child, children, element_scope, expand_and_insert,
    guard::{
        self,
        Namespace::{Drawing, Presentation},
    },
    paragraph_format, root, strict_part,
};
use crate::authoring::placeholder_family;

pub(in crate::opened) fn defaults(
    xml: &[u8],
    edit: &TextAssignment<'_>,
    limits: crate::shape::Limits,
) -> Result<Option<Vec<u8>>> {
    let TextTarget::Shape { shape } = edit.target else {
        return Ok(None);
    };
    let mut props = edit.properties;
    // A paragraph's outline position selects a level. It is not a default
    // for the paragraphs using that level.
    props.paragraph.level = None;
    if !props.has_paragraph_properties() && !props.has_run_properties() {
        return Ok(None);
    }
    let scene = crate::shape::Scene::read(xml, limits)?;
    let selected = scene.at(shape.get())?;
    let Some(ph) = selected.placeholder() else {
        return Ok(None);
    };
    let family = placeholder_family(ph.kind().unwrap_or("obj"));
    let levels = if family == "body" { 9 } else { 1 };
    props.strict = strict_part(xml)?;
    let mut splices = Splices::new();
    let master = root(xml)?.local(xml) == b"sldMaster";
    let style = match family {
        "title" => Some("titleStyle"),
        "body" => Some("bodyStyle"),
        _ => None,
    };
    if master && let Some(style) = style {
        let updated = update(
            xml,
            &NamespaceResolver::default(),
            &["txStyles", style],
            levels,
            &props,
        )?;
        splices.replace(root(xml)?.span, updated);
    } else {
        // Layouts and e.g. footer placeholders have their own list style.
        // Changing otherStyle would also change unrelated text boxes.
        let span = selected.common().span()?.range(xml.len())?;
        let scope =
            crate::table::shape::navigation_scope(xml, selected.common().namespace_offset())?;
        let updated = update(
            &xml[span.clone()],
            &scope,
            &["txBody", "lstStyle"],
            levels,
            &props,
        )?;
        splices.replace(span, updated);
    }
    let result = splices.apply(xml)?;
    if result.len() > limits.output_bytes() {
        return Err(crate::Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::OutputBytes),
            observed: result.len(),
            maximum: limits.output_bytes(),
        });
    }
    Ok((result != xml).then_some(result))
}

// Descend through the two schema slots, retaining unknown siblings and
// creating absent containers in schema order.
fn update(
    xml: &[u8],
    inherited: &NamespaceResolver,
    path: &[&str],
    levels: u8,
    props: &TextProperties<'_>,
) -> Result<Vec<u8>> {
    let node = root(xml)?;
    let scope = element_scope(xml, &node, inherited)?;
    let xml = &xml[node.span];
    let node = root(xml)?;
    let Some((&name, rest)) = path.split_first() else {
        return list(xml, &scope, levels, props);
    };
    let drawing = name == "lstStyle";
    let kids = guard::filter_consumed(
        xml,
        &node,
        &children(xml, &node)?,
        Some(inherited),
        if drawing { Drawing } else { Presentation },
        guard::Consumed::Only(&[name.as_bytes()]),
    )?;
    let mut changes = Splices::new();
    if let Some(existing) = child(xml, &kids, name.as_bytes()) {
        let bytes = update(&xml[existing.span.clone()], &scope, rest, levels, props)?;
        changes.replace(existing.span.clone(), bytes);
    } else {
        let empty = if drawing {
            format!(r#"<a:lstStyle xmlns:a="{}"/>"#, dml(props))
        } else {
            let tag = super::qualified(node.prefix(xml), name);
            format!("<{}/>", String::from_utf8_lossy(&tag))
        };
        let bytes = update(empty.as_bytes(), &scope, rest, levels, props)?;
        if node.empty {
            return expand_and_insert(xml, &node, &changes, bytes);
        }
        let next = kids.iter().find(|n| match n.local(xml) {
            b"extLst" | b"otherStyle" | b"p" => true,
            b"bodyStyle" => name == "titleStyle",
            _ => false,
        });
        changes.insert(next.map_or(node.close_start, |n| n.span.start), bytes);
    }
    changes.apply(xml)
}

fn dml(props: &TextProperties<'_>) -> &'static str {
    if props.strict {
        STRICT_DML_NAMESPACE
    } else {
        DML_NAMESPACE
    }
}

fn list(
    xml: &[u8],
    scope: &NamespaceResolver,
    levels: u8,
    props: &TextProperties<'_>,
) -> Result<Vec<u8>> {
    let node = root(xml)?;
    let kids = children(xml, &node)?;
    let mut changes = Splices::new();
    for level in 1..=levels {
        let name = format!("lvl{level}pPr");
        let visible = guard::filter_scoped(
            xml,
            &node,
            &kids,
            Some(scope),
            Drawing,
            guard::Consumed::Only(&[name.as_bytes()]),
        )?;
        let current = child(xml, &visible, name.as_bytes());
        let empty = format!(r#"<a:{name} xmlns:a="{}"/>"#, dml(props));
        let before = current.map_or(empty.as_bytes(), |n| &xml[n.span.clone()]);
        let prefix = root(before)?.prefix(before);
        let after = paragraph_format::rewrite(before, prefix, props, Some(scope))?;
        let after = if props.has_run_properties() {
            default_run(&after, scope, props)?
        } else {
            after
        };
        if before == after {
            continue;
        }
        if let Some(old) = current {
            changes.replace(old.span.clone(), after);
        } else {
            let next = visible.iter().find(|n| match n.local(xml) {
                [b'l', b'v', b'l', digit, b'p', b'P', b'r'] => *digit > b'0' + level,
                b"extLst" => true,
                _ => false,
            });
            changes.insert(next.map_or(node.close_start, |n| n.span.start), after);
        }
    }
    if node.empty && !changes.0.is_empty() {
        expand_and_insert(xml, &node, &changes, Vec::new())
    } else {
        changes.apply(xml)
    }
}

fn default_run(
    xml: &[u8],
    inherited: &NamespaceResolver,
    props: &TextProperties<'_>,
) -> Result<Vec<u8>> {
    let node = root(xml)?;
    let scope = element_scope(xml, &node, inherited)?;
    let kids = guard::filter_scoped(
        xml,
        &node,
        &children(xml, &node)?,
        Some(&scope),
        Drawing,
        guard::Consumed::Only(&[b"defRPr"]),
    )?;
    let current = child(xml, &kids, b"defRPr");
    let prefix = node.prefix(xml);
    let tag = super::qualified(prefix, "defRPr");
    let empty = [b"<", tag.as_slice(), b"/>"].concat();
    let before = current.map_or(empty.as_slice(), |n| &xml[n.span.clone()]);
    let after = super::rewrite_scoped_rpr(before, prefix, props, Some(&scope))?;
    if before == after {
        return Ok(xml.to_vec());
    }
    let mut changes = Splices::new();
    if let Some(old) = current {
        changes.replace(old.span.clone(), after);
    } else if node.empty {
        return expand_and_insert(xml, &node, &changes, after);
    } else {
        let at = child(xml, &kids, b"extLst").map_or(node.close_start, |n| n.span.start);
        changes.insert(at, after);
    }
    changes.apply(xml)
}
