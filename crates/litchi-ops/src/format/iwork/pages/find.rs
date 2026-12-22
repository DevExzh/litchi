use super::super::find::{Search, record};
use super::{
    BTreeMap, Chain, Commit, HeaderFooterSelector, HeaderKind, Iwork, LeafError, Owner, Package,
    Pages, Patch, Result, TargetArg, check_table_catalog, commit_cells, failure, finish, push,
    resolve, template_of,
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
                        let error = |e| failure(LeafError::PagesShapeText(e));
                        for (span, change) in search.storage(text, None)? {
                            let mut edit = chain
                                .package
                                .edit_body_drawable_text(selector)
                                .map_err(error)?;
                            edit.replace(span, &change.text).map_err(error)?;
                            let (package, patch) = edit
                                .commit_replacements(&change.spans)
                                .map_err(error)?
                                .into_parts();
                            push(&mut chain, package, Patch::DrawingText(patch));
                            record(&mut chain.patches)?;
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
                    let error = |e| failure(LeafError::PagesText(e));
                    let text = package.section_text(index).map_err(error)?;
                    for (span, change) in search.storage(text, lines)? {
                        let mut edit = chain.package.edit_section_text(index).map_err(error)?;
                        edit.replace(span, &change.text).map_err(error)?;
                        let (package, patch) = edit
                            .commit_replacements(&change.spans)
                            .map_err(error)?
                            .into_parts();
                        push(&mut chain, package, Patch::Text(patch));
                        record(&mut chain.patches)?;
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
                let error = |e| failure(LeafError::PagesHeaderFooter(e));
                let mut edit = chain
                    .package
                    .edit_header_footer_text(selector)
                    .map_err(error)?;
                // Aliased templates expose one physical header. Count it
                // only when the original storage is still present.
                if edit.before().map_err(error)? != before {
                    continue;
                }
                let Some(change) = search.rewrite(before)? else {
                    continue;
                };
                edit.set(&change.text).map_err(error)?;
                let (package, patch) = edit
                    .commit_replacements(&change.spans)
                    .map_err(error)?
                    .into_parts();
                push(&mut chain, package, Patch::HeaderFooter(patch));
                record(&mut chain.patches)?;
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
                search.fixed(item.text().unwrap_or_default())?;
                if let Some(mark) = item.value("mark").and_then(crate::node::Value::as_str) {
                    search.fixed(mark)?;
                }
            },
            _ => {},
        }
        file.check_expansion(node.at())?;
    }
    for (table, values) in cells {
        commit_cells(&mut chain, table, values)?;
        record(&mut chain.patches)?;
    }
    finish(
        file,
        chain.changed,
        Owner::Pages(chain.package),
        chain.patches,
        1,
        search.limits,
    )
}
