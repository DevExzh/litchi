use super::super::find::{Search, at, commit_text, record};
use super::{
    BTreeMap, Chain, Commit, HeaderFooterSelector, HeaderKind, Iwork, LeafError, Owner, Package,
    Pages, Result, TargetArg, check_table_catalog, commit_cells, failure, resolve, template_of,
};

/// Search raw section text so inline markers remain hard match boundaries.
/// Paragraphs and sections project the same body, so visit it only once.
pub(in crate::format::iwork) fn find(
    file: &Iwork,
    package: &Package,
    target: &TargetArg<'_>,
    search: &mut Search<'_>,
) -> Result<Commit> {
    use litchi_pages::{DrawableSelector, body::Attachment, table::values::Value};
    file.check_regions()?;
    let mut nodes = resolve::<Pages>(file, target, search.limits.max_expanded_targets())?;
    let paragraphs = Search::paragraphs(&mut nodes, 1);
    let mut chain = Chain::new(package.clone());
    let mut cells = BTreeMap::<_, Vec<_>>::new();
    while let Some(node) = nodes.pop() {
        let item = node.item();
        let [section, line, row, slot] = item.leaf();
        let section = section as usize;
        match node.kind() {
            "document" => {
                for child in node.child_nodes() {
                    if child.kind() == "section" {
                        nodes.extend(child.child_nodes());
                    } else {
                        nodes.push(child);
                    }
                }
            },
            "body" | "section" | "paragraph" => {
                let whole = node.kind() == "body";
                let lines =
                    (node.kind() == "paragraph").then_some((&paragraphs, section as u32, 0));
                if whole {
                    check_table_catalog(file)?;
                    for child in node.child_nodes() {
                        if child.kind() == "table" {
                            nodes.push(child);
                        }
                    }
                    let (mut boxes, mut shapes) = (0, 0);
                    for (_, attachment) in package.body_attachments()? {
                        let (selector, text) = match attachment {
                            Attachment::TextBox(value) => {
                                boxes += 1;
                                (DrawableSelector::text_box(boxes - 1), value)
                            },
                            Attachment::Shape(value) => {
                                shapes += 1;
                                (DrawableSelector::shape(shapes - 1), value)
                            },
                            _ => continue,
                        };
                        let error = |e| {
                            let kind = if matches!(selector, DrawableSelector::TextBox(_)) {
                                "text box"
                            } else {
                                "shape"
                            };
                            at(
                                failure(LeafError::PagesShapeText(e)),
                                format_args!("body {kind} {}", selector.position().get() + 1),
                            )
                        };
                        for (span, change) in search.storage(text, None)? {
                            commit_text!(
                                chain,
                                change,
                                error,
                                chain.package.edit_body_drawable_text(selector),
                                replace,
                                span
                            );
                        }
                    }
                } else if lines.is_none() {
                    nodes.extend(node.child_nodes());
                }
                let sections = if whole {
                    0..package.sections().len()
                } else {
                    section..section + 1
                };
                for index in sections {
                    let error = |e| {
                        at(
                            failure(LeafError::PagesText(e)),
                            format_args!("/section[{}]", index + 1),
                        )
                    };
                    let text = package.section_text(index).map_err(error)?;
                    for (span, change) in search.storage(text, lines)? {
                        commit_text!(
                            chain,
                            change,
                            error,
                            chain.package.edit_section_text(index),
                            replace,
                            span
                        );
                    }
                }
            },
            "header" | "footer" => {
                let before = item.text().unwrap_or_default();
                if !search.contains(before) {
                    continue;
                }
                let kind = if row == 0 {
                    HeaderKind::Header
                } else {
                    HeaderKind::Footer
                };
                let selector =
                    HeaderFooterSelector::index(section, template_of(line), kind, slot as usize);
                let error = |e| {
                    at(
                        failure(LeafError::PagesHeaderFooter(e)),
                        format_args!("{}", node.path()),
                    )
                };
                let mut edit = chain
                    .package
                    .edit_header_footer_text(selector)
                    .map_err(error)?;
                // Aliased templates expose one physical header. Count it
                // only when the original storage is still present.
                if edit.original_text().map_err(error)? != before {
                    continue;
                }
                let Some(change) = search.rewrite(before)? else {
                    continue;
                };
                commit_text!(chain, change, error, Ok(edit), set_replacements);
            },
            "table" | "row" | "footnotes" | "endnotes" => nodes.extend(node.child_nodes()),
            "cell" => {
                if let Some(text) = search.cell(&node)? {
                    cells
                        .entry(section)
                        .or_default()
                        .push((line, row, Value::Text(text)));
                }
            },
            "drawing" | "footnote" | "endnote" => {
                search
                    .fixed(item.text().unwrap_or_default())
                    .map_err(|e| at(e, format_args!("{}", node.path())))?;
                if let Some(mark) = item.value("mark").and_then(crate::node::Value::as_str) {
                    search
                        .fixed(mark)
                        .map_err(|e| at(e, format_args!("{}", node.path())))?;
                }
            },
            _ => {},
        }
        file.check_expansion(node.at())?;
    }
    for (table, values) in cells {
        let (row, col, _) = values[0];
        commit_cells(&mut chain, table, values).map_err(|e| {
            at(
                e,
                format_args!(
                    "/body/tbl[{}]/tr[{}]/tc[{}] and the other matched cells",
                    table + 1,
                    row + 1,
                    col + 1
                ),
            )
        })?;
        record(&mut chain.patches)?;
    }
    search.finish(file, Owner::Pages(chain.package), chain.changed)
}
