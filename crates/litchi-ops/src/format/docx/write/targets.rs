//! Resolve each selected DOCX node to its native edit position.

use super::super::{nav, nested, node};
use super::{
    Code, Error, Few, FileFormat, Kind, Node, Position, Result, Selection, Target, TargetKind,
    element,
};

pub(super) fn admit_targets(nodes: &[Node<'_>]) -> Result<Few<Target>> {
    let mut targets = Few::with_capacity(nodes.len());
    // Every node comes from one resolve_targets call on one immutable owner.
    // Cache only within this admission; later operations may have a new body.
    let mut body = None;
    for node in nodes {
        let kind = match node.element_kind() {
            Kind::Paragraph => TargetKind::Paragraph,
            Kind::Run => TargetKind::Run,
            Kind::Hyperlink => TargetKind::Hyperlink,
            Kind::Cell if !nav::load_body(node.docx)?.raw_positions_proven() => {
                return Err(element::refusal(
                    "resolve markup compatibility branches (AlternateContent) before editing the cell",
                ));
            },
            Kind::Cell => TargetKind::Cell,
            Kind::Table => TargetKind::Table,
            Kind::Row => TargetKind::Row,
            _ => {
                return Err(Error::new(
                    Code::UnsupportedElement,
                    "the DOCX write target must be a paragraph, run, hyperlink, cell, table or row",
                )
                .with_format(FileFormat::Docx));
            },
        };
        let selection = match kind {
            TargetKind::Paragraph | TargetKind::Run => {
                match node.write_selection_cached(&mut body) {
                    Ok(selection) => Selection::Body(selection),
                    // Not a direct-body paragraph or direct run: try the
                    // element path, which proves nested positions itself.
                    Err(error) if error.code() == Code::UnsupportedCapability => {
                        match element::element_path(node) {
                            Ok(path) => Selection::Element(path),
                            Err(error) if node.kind == Kind::Run => {
                                let parent = nested::parent_node(node.docx, node)?;
                                let node::Value::Paragraph { paragraph, .. } = &parent.value else {
                                    return Err(error);
                                };
                                let ordinal = Position::new(
                                    node.address.steps().last().ok_or(error)?.ordinal as usize,
                                );
                                if !matches!(
                                    paragraph.run_location(ordinal)?,
                                    Some(litchi_docx::paragraph::RunLocation::Wrapped(_))
                                ) {
                                    return Err(element::refusal(
                                        "the selected run has no editable owner",
                                    ));
                                }
                                Selection::Wrapped(element::element_path(&parent)?, ordinal)
                            },
                            Err(error) => return Err(error),
                        }
                    },
                    Err(error) => return Err(error),
                }
            },
            TargetKind::Hyperlink | TargetKind::Cell | TargetKind::Table | TargetKind::Row => {
                Selection::Element(element::element_path(node)?)
            },
        };
        targets.push(Target { selection, kind });
    }
    let first = targets[0].kind;
    if targets.iter().any(|target| target.kind != first) {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "one DOCX mutation cannot mix target kinds",
        )
        .with_format(FileFormat::Docx));
    }
    Ok(targets)
}
