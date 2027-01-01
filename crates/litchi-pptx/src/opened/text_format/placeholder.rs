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
    let owner = root(xml)?;
    let shape = selected.common().span()?.range(xml.len())?;
    // A list style on the master placeholder itself overrides the master's
    // text styles, so the formatting has to go there to reach the slides.
    let own = memchr::memmem::find_iter(&xml[shape.clone()], b"lvl")
        .any(|at| xml[shape.start + at..shape.end].get(4..7) == Some(b"pPr"));
    let style = match family {
        "title" => "titleStyle",
        "body" => "bodyStyle",
        _ => "",
    };
    let (span, scope, path) = if owner.local(xml) == b"sldMaster" && !style.is_empty() && !own {
        (
            owner.span,
            NamespaceResolver::default(),
            ["txStyles", style],
        )
    } else {
        // Layouts and e.g. footer placeholders have their own list style.
        // Changing otherStyle would also change unrelated text boxes.
        let scope =
            crate::table::shape::navigation_scope(xml, selected.common().namespace_offset())?;
        (shape, scope, ["txBody", "lstStyle"])
    };
    let updated = update(&xml[span.clone()], &scope, &path, levels, &props)?;
    let mut splices = Splices::new();
    splices.replace(span, updated);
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

// Descend through the schema slots, retaining unknown siblings and creating
// absent containers in schema order. The path ends at the list style.
fn update(
    xml: &[u8],
    inherited: &NamespaceResolver,
    path: &[&str],
    levels: u8,
    props: &TextProperties<'_>,
) -> Result<Vec<u8>> {
    let Some((&name, rest)) = path.split_first() else {
        let mut list = xml.to_vec();
        for level in 1..=levels {
            list = update(&list, inherited, &[&format!("lvl{level}pPr")], 0, props)?;
        }
        return Ok(list);
    };
    let node = root(xml)?;
    let scope = element_scope(xml, &node, inherited)?;
    let level = name.starts_with("lvl");
    let drawing = level || matches!(name, "lstStyle" | "defRPr");
    let kids = guard::filter_consumed(
        xml,
        &node,
        &children(xml, &node)?,
        Some(inherited),
        if drawing { Drawing } else { Presentation },
        guard::Consumed::Only(&[name.as_bytes()]),
    )?;
    let current = child(xml, &kids, name.as_bytes());
    let empty;
    let before = if let Some(existing) = current {
        &xml[existing.span.clone()]
    } else {
        empty = if level || name == "lstStyle" {
            let dml = if props.strict {
                STRICT_DML_NAMESPACE
            } else {
                DML_NAMESPACE
            };
            format!(r#"<a:{name} xmlns:a="{dml}"/>"#).into_bytes()
        } else {
            let tag = super::qualified(node.prefix(xml), name);
            [b"<", tag.as_slice(), b"/>"].concat()
        };
        &empty
    };
    let bytes = if level {
        let prefix = root(before)?.prefix(before);
        let after = paragraph_format::rewrite(before, prefix, props, Some(&scope))?;
        if props.has_run_properties() {
            update(&after, &scope, &["defRPr"], 0, props)?
        } else {
            after
        }
    } else if name == "defRPr" {
        super::rewrite_scoped_rpr(before, node.prefix(xml), props, Some(&scope))?
    } else {
        update(before, &scope, rest, levels, props)?
    };
    if before == bytes {
        return Ok(xml.to_vec());
    }
    let mut changes = Splices::new();
    if let Some(existing) = current {
        changes.replace(existing.span.clone(), bytes);
    } else {
        if node.empty {
            return expand_and_insert(xml, &node, &changes, bytes);
        }
        let next = kids.iter().find(|n| match n.local(xml) {
            b"extLst" | b"otherStyle" | b"p" => true,
            b"bodyStyle" => name == "titleStyle",
            [b'l', b'v', b'l', digit, b'p', b'P', b'r'] => level && *digit > name.as_bytes()[3],
            _ => false,
        });
        changes.insert(next.map_or(node.close_start, |n| n.span.start), bytes);
    }
    changes.apply(xml)
}
