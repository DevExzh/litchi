use super::{
    Change, Children, Kind, Plan, Refusal, SpliceError, border_plan, field, shading_plan,
    single_value, splice, toggle,
};
use crate::properties::{Cell, parse_cell};

const EDGES: &[&str] = &[
    "top", "start", "left", "bottom", "end", "right", "insideH", "insideV", "tl2br", "tr2bl",
];

pub(crate) fn splice_cell(
    xml: &[u8],
    current: &Cell,
    target: &Cell,
    inherited: &[(Option<Vec<u8>>, Vec<u8>)],
) -> Result<Option<Vec<u8>>, SpliceError> {
    if current == target {
        return Ok(None);
    }
    let mut changes = Vec::new();
    field(
        &mut changes,
        "gridSpan",
        &current.grid_span,
        &target.grid_span,
        |span| Ok(single_value(Kind::Exact, span.to_string())),
    )?;
    if current.borders != target.borders {
        let old = current.borders.unwrap_or_default();
        let new = target.borders.unwrap_or_default();
        let mut sides = Vec::new();
        for (local, from, to) in [
            ("top", old.top, new.top),
            ("start", old.start, new.start),
            ("left", old.left, new.left),
            ("bottom", old.bottom, new.bottom),
            ("end", old.end, new.end),
            ("right", old.right, new.right),
            ("insideH", old.inside_horizontal, new.inside_horizontal),
            ("insideV", old.inside_vertical, new.inside_vertical),
            (
                "tl2br",
                old.top_left_to_bottom_right,
                new.top_left_to_bottom_right,
            ),
            (
                "tr2bl",
                old.top_right_to_bottom_left,
                new.top_right_to_bottom_left,
            ),
        ] {
            field(&mut sides, local, &from, &to, border_plan)?;
        }
        for side in &mut sides {
            side.holds = Some(&[]);
        }
        changes.push(Change {
            local: "tcBorders",
            plan: Some(Plan {
                attributes: Default::default(),
                children: Children::Container {
                    order: EDGES,
                    changes: sides,
                },
            }),
            holds: None,
        });
    }
    field(
        &mut changes,
        "shd",
        &current.shading,
        &target.shading,
        |s| Ok(shading_plan(s)),
    )?;
    toggle(&mut changes, "noWrap", current.no_wrap, target.no_wrap);
    toggle(&mut changes, "tcFitText", current.fit_text, target.fit_text);
    toggle(
        &mut changes,
        "hideMark",
        current.hide_mark,
        target.hide_mark,
    );
    for change in &mut changes {
        change.holds = Some(&[]);
    }
    let output = splice(
        xml,
        b"tc",
        "tcPr",
        super::layout::CELL_ORDER,
        &[
            b"tcBorders",
            b"gridSpan",
            b"shd",
            b"noWrap",
            b"tcFitText",
            b"hideMark",
        ],
        &[],
        &changes,
        inherited,
    )?;
    if parse_cell(&output, inherited)? != *target {
        return Err(Refusal::UnmodelledProperty.into());
    }
    Ok(Some(output))
}

// Capture declarations on the parent as well as inherited ones. Siblings can
// use different Word prefixes or bind the same prefix to different URIs.
fn child_scope(
    xml: &[u8],
    node: &super::Node,
    inherited: &[(Option<Vec<u8>>, Vec<u8>)],
) -> Result<crate::namespace::NamespaceBindings, SpliceError> {
    let mut reader = quick_xml::reader::NsReader::from_reader(&xml[node.start..node.tag_end]);
    super::seed_namespaces(&mut reader, inherited)?;
    reader
        .read_event()
        .map_err(|_| crate::Error::Xml("invalid Word start tag".into()))?;
    Ok(crate::namespace::resolver_bindings(reader.resolver())?)
}

/// Stage one cell replacement, regardless of the number of runs. Only the
/// cell's own paragraphs and their direct and hyperlink runs are editable.
pub(crate) fn splice_cell_text(
    xml: &[u8],
    inherited: &[(Option<Vec<u8>>, Vec<u8>)],
    strict: bool,
    paragraph: &mut dyn FnMut(&mut crate::properties::Paragraph),
    run: &mut dyn FnMut(&mut crate::properties::Run),
    fit: Option<bool>,
) -> Result<Option<Vec<u8>>, SpliceError> {
    use super::{Edit, apply, bounded_add, scan, splice_paragraph, splice_run};
    use crate::properties::{Width, parse_paragraph, parse_run};

    let tree = scan(xml, b"tc", b"p", &[b"hyperlink"], inherited)?.tree;
    let width = if fit == Some(true) {
        match parse_cell(xml, inherited)?.width {
            Some(Width::Twips(n)) if n.0 > 0 => Some(n.table_width_value(strict)),
            _ => return Err(Refusal::ComplexContent.into()),
        }
    } else {
        None
    };
    let mut edits = Vec::new();
    let mut staged = xml.len();
    let mut paragraphs = 0;
    for p in tree.children.iter().filter(|node| node.is("p")) {
        paragraphs += 1;
        let scope = child_scope(xml, p, inherited)?;
        let mut runs = Vec::new();
        for item in &p.children {
            let link = item.is("hyperlink");
            let inner = if link {
                child_scope(xml, item, &scope)?
            } else {
                scope.clone()
            };
            let children = if link {
                item.children.as_slice()
            } else {
                std::slice::from_ref(item)
            };
            for r in children.iter().filter(|node| node.is("r")) {
                let bytes = &xml[r.start..r.end];
                let current = parse_run(bytes, &inner)?;
                let mut target = current.clone();
                run(&mut target);
                let mut after = splice_run(bytes, &current, &target, &inner)?;
                if fit.is_some() {
                    let xml = after.as_deref().unwrap_or(bytes);
                    // Clearing absent fitting must not create an empty rPr,
                    // even when the run's literal text contains "fitText".
                    if width.is_some()
                        || super::child(&scan(xml, b"r", b"rPr", &[], &inner)?.tree, "rPr")?
                            .is_some_and(|p| p.children.iter().any(|c| c.is("fitText")))
                    {
                        let change = Change {
                            local: "fitText",
                            plan: width.clone().map(|w| single_value(Kind::Exact, w)),
                            holds: Some(&[]),
                        };
                        after = Some(splice(
                            xml,
                            b"r",
                            "rPr",
                            super::RUN_ORDER,
                            &[b"fitText"],
                            &[],
                            &[change],
                            &inner,
                        )?);
                    }
                }
                if let Some(bytes) = after {
                    staged = bounded_add(staged, bytes.len())?;
                    runs.push(Edit {
                        start: r.start - p.start,
                        end: r.end - p.start,
                        bytes,
                    });
                }
            }
        }
        let source = &xml[p.start..p.end];
        let edited = if runs.is_empty() {
            None
        } else {
            Some(apply(source, runs)?)
        };
        let bytes = edited.as_deref().unwrap_or(source);
        let current = parse_paragraph(bytes, &scope)?;
        let mut target = current.clone();
        paragraph(&mut target);
        if let Some(bytes) = splice_paragraph(bytes, &current, &target, strict, &scope)?.or(edited)
        {
            staged = bounded_add(staged, bytes.len())?;
            edits.push(Edit {
                start: p.start,
                end: p.end,
                bytes,
            });
        }
    }
    if paragraphs == 0 {
        return Err(Refusal::ComplexContent.into());
    }
    if edits.is_empty() {
        Ok(None)
    } else {
        apply(xml, edits).map(Some)
    }
}
