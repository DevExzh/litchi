use super::{
    Change, Children, Edit, Kind, Node, Plan, Refusal, SpliceError, apply, border_plan,
    bounded_add, field, scan, shading_plan, single_value, splice, splice_paragraph, splice_run,
    toggle,
};
use crate::properties::{Cell, Paragraph, Run, parse_cell};

const EDGES: &[&str] = &[
    "top", "start", "left", "bottom", "end", "right", "insideH", "insideV", "tl2br", "tr2bl",
];

pub(crate) fn splice_cell(
    xml: &[u8],
    current: &Cell,
    target: &Cell,
    width: Option<String>,
    strict: bool,
    inherited: &[(Option<Vec<u8>>, Vec<u8>)],
) -> Result<Option<Vec<u8>>, SpliceError> {
    if current == target {
        return Ok(None);
    }
    let mut changes = Vec::new();
    super::conditional(
        &mut changes,
        current.conditional_style,
        target.conditional_style,
        strict,
    )?;
    if let Some(width) = width {
        changes.push(Change {
            local: "tcW",
            plan: Some(super::leaf([super::value("w", Kind::Exact, width)])),
            holds: None,
        });
    }
    field(
        &mut changes,
        "gridSpan",
        &current.grid_span,
        &target.grid_span,
        |span| Ok(single_value(Kind::Exact, span.to_string())),
    )?;
    for (name, old, new) in [
        ("hMerge", current.horizontal_merge, target.horizontal_merge),
        ("vMerge", current.vertical_merge, target.vertical_merge),
    ] {
        field(&mut changes, name, &old, &new, |m| {
            Ok(single_value(Kind::Exact, m.as_str().into()))
        })?;
    }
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
    node: &Node,
    inherited: &[(Option<Vec<u8>>, Vec<u8>)],
) -> Result<crate::namespace::NamespaceBindings, SpliceError> {
    let mut reader = quick_xml::reader::NsReader::from_reader(&xml[node.start..node.tag_end]);
    super::seed_namespaces(&mut reader, inherited)?;
    reader
        .read_event()
        .map_err(|_| crate::Error::Xml("invalid Word start tag".into()))?;
    Ok(crate::namespace::resolver_bindings(reader.resolver())?)
}

pub(crate) fn cell_refusal(reason: &'static str) -> crate::Error {
    text_refusal("cell format", reason)
}

fn text_refusal(operation: &'static str, reason: &'static str) -> crate::Error {
    crate::Error::refused(Refusal::ComplexContent.kind(), operation, reason)
}

pub(crate) enum CellText<'a> {
    Read {
        paragraph: &'a mut dyn FnMut(&Paragraph),
        run: &'a mut dyn FnMut(&Run),
    },
    Write {
        paragraph: &'a mut dyn FnMut(&mut Paragraph),
        run: &'a mut dyn FnMut(&mut Run),
        strict: bool,
        allow_equations: bool,
        /// The part that holds the paragraphs.
        part: &'a [u8],
    },
}

const WRAPPERS: &[&[u8]] = &[b"hyperlink", b"ins", b"del", b"smartTag", b"customXml"];

fn wrapper(node: &Node) -> bool {
    node.word && WRAPPERS.contains(&node.local.as_slice())
}

fn marker(node: &Node) -> bool {
    node.word
        && !node.opaque_content
        && (node.local.as_slice() == b"proofErr"
            || crate::document::is_revision_range_marker(&node.local))
}

fn unsupported(node: &Node) -> &'static str {
    match node.local.as_slice() {
        b"AlternateContent" => "resolve AlternateContent before formatting the text",
        b"oMath" | b"oMathPara" => "format the text runs separately from the equation",
        b"sdt" => "edit the content control (sdt) separately",
        b"fldSimple" => "unlink the simple field (fldSimple) before formatting the text",
        b"customXml" => "edit the customXml block or nested wrapper separately",
        b"smartTag" => "edit the nested smartTag separately",
        b"ins" | b"del" | b"moveFrom" | b"moveTo" => {
            "resolve the nested revisions before formatting the text"
        },
        b"hyperlink" => "edit the nested hyperlink separately",
        b"bdo" | b"dir" => "edit the bidirectional text wrapper (bdo or dir) separately",
        _ => "edit the unsupported text wrapper separately",
    }
}

// Prove coverage before visiting any properties. A nested table owns its
// own cells. Every other text container must be covered by the walk below.
#[derive(Default)]
struct Coverage {
    runs: bool,
    equations: bool,
}

fn coverage(children: &[Node]) -> Result<Coverage, &'static str> {
    let mut covered = Coverage::default();
    for p in children {
        if p.is("tcPr") || p.is("tbl") || marker(p) {
            continue;
        }
        if !p.is("p") {
            return Err(unsupported(p));
        }
        for item in &p.children {
            if item.is("pPr") {
                continue;
            }
            for node in inline_children(item) {
                if node.is("r") {
                    if node.has_ruby {
                        return Err("edit the ruby text and phonetic guides separately");
                    }
                    covered.runs = true;
                } else if node.equation {
                    covered.equations = true;
                } else if !(marker(node)
                    || (item.is("smartTag") && node.is("smartTagPr"))
                    || (item.is("customXml") && node.is("customXmlPr")))
                {
                    return Err(unsupported(node));
                }
            }
        }
    }
    Ok(covered)
}

fn inline_children(node: &Node) -> &[Node] {
    if wrapper(node) {
        &node.children
    } else {
        std::slice::from_ref(node)
    }
}

/// Reading and editing use exactly the same physical paragraphs, runs and
/// original namespace scopes. Nested tables and revision snapshots stay opaque.
pub(crate) fn cell_text(
    xml: &[u8],
    inherited: &[(Option<Vec<u8>>, Vec<u8>)],
    mode: CellText<'_>,
) -> Result<Option<Vec<u8>>, SpliceError> {
    let tree = scan(xml, b"tc", b"p", WRAPPERS, inherited)?.tree;
    paragraphs(xml, inherited, mode, &tree.children, "cell format", false)
}

/// The error of a read-only visit.
pub(crate) fn text_error(error: SpliceError) -> crate::document::Error {
    match error {
        SpliceError::Document(error) => error.into(),
        SpliceError::Transaction(error) => error,
        SpliceError::Refused(_) => {
            cell_refusal("check the cell's text properties before reading them").into()
        },
    }
}

/// Visit a single paragraph with the same wrapper and namespace rules as a cell.
pub(crate) fn paragraph_runs(
    xml: &[u8],
    inherited: &[(Option<Vec<u8>>, Vec<u8>)],
    mode: CellText<'_>,
) -> Result<Option<Vec<u8>>, SpliceError> {
    let tree = scan(xml, b"p", b"", WRAPPERS, inherited)?.tree;
    paragraphs(
        xml,
        inherited,
        mode,
        std::slice::from_ref(&tree),
        "paragraph text format",
        true,
    )
}

fn paragraphs(
    xml: &[u8],
    inherited: &[(Option<Vec<u8>>, Vec<u8>)],
    mut mode: CellText<'_>,
    children: &[Node],
    operation: &'static str,
    mirror_existing_mark: bool,
) -> Result<Option<Vec<u8>>, SpliceError> {
    let covered = match coverage(children) {
        Ok(covered) => covered,
        Err(_) if matches!(mode, CellText::Read { .. }) => return Ok(None),
        Err(reason) => return Err(text_refusal(operation, reason).into()),
    };
    if covered.equations
        && matches!(
            mode,
            CellText::Write {
                allow_equations: false,
                ..
            }
        )
    {
        return Err(text_refusal(
            operation,
            "format the text runs separately from the equation",
        )
        .into());
    }
    // The paragraph still owns its alignment and direction. A Word run
    // cannot establish a uniform font or emphasis for the equation.
    let visit_runs = !covered.equations || matches!(mode, CellText::Write { .. });
    let mut use_mark = visit_runs && !covered.runs;
    let mut edits = Vec::new();
    let mut staged = xml.len();
    for p in children.iter().filter(|node| node.is("p")) {
        let scope = child_scope(xml, p, inherited)?;
        let mut runs = Vec::new();
        for item in p.children.iter().filter(|_| visit_runs) {
            let inner = if wrapper(item) {
                child_scope(xml, item, &scope)?
            } else {
                scope.clone()
            };
            for r in inline_children(item).iter().filter(|node| node.is("r")) {
                let bytes = &xml[r.start..r.end];
                let current = crate::properties::parse_run(bytes, &inner)?;
                match &mut mode {
                    CellText::Read { run, .. } => run(&current),
                    CellText::Write { run, part, .. } => {
                        let mut target = current.clone();
                        run(&mut target);
                        if let Some(bytes) = splice_run(bytes, &current, &target, &inner, part)? {
                            staged = bounded_add(staged, bytes.len())?;
                            runs.push(Edit {
                                start: r.start - p.start,
                                end: r.end - p.start,
                                bytes,
                            });
                        }
                    },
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
        let current = crate::properties::parse_paragraph(bytes, &scope)?;
        match &mut mode {
            CellText::Read { paragraph, run } => {
                paragraph(&current);
                if use_mark && let Some(mark) = &current.mark {
                    run(mark);
                }
            },
            CellText::Write {
                paragraph,
                run,
                strict,
                part,
                ..
            } => {
                let mut target = current.clone();
                if use_mark || (mirror_existing_mark && current.mark.is_some()) {
                    let mut mark = target.mark.take().unwrap_or_default();
                    run(&mut mark);
                    if current.mark.is_some() || *mark != Run::default() {
                        target.mark = Some(mark);
                    }
                }
                paragraph(&mut target);
                if let Some(bytes) =
                    splice_paragraph(bytes, &current, &target, *strict, &scope, part)?.or(edited)
                {
                    staged = bounded_add(staged, bytes.len())?;
                    edits.push(Edit {
                        start: p.start,
                        end: p.end,
                        bytes,
                    });
                }
            },
        }
        use_mark = false;
    }
    if use_mark && matches!(mode, CellText::Write { .. }) {
        return Err(text_refusal(operation, "add a paragraph before formatting the text").into());
    }
    if edits.is_empty() {
        Ok(None)
    } else {
        apply(xml, edits).map(Some)
    }
}
