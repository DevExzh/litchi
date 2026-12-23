use super::super::super::find::{Search, at, commit_text, record};
use super::{
    Chain, Code, Commit, DRAWABLE, Iwork, Keynote, LeafError, NOTES, Owner, Package, Pending,
    Result, Role, SlideSelector, TITLE, TableCellValue, TargetArg, Text, element_refusal, failure,
    refusal, resolve,
};

impl From<litchi_keynote::slide::drawable::Error> for crate::Error {
    fn from(error: litchi_keynote::slide::drawable::Error) -> Self {
        failure(LeafError::KeynoteDrawables(error))
    }
}

/// Search placeholder and notes storage once, independently of the run
/// projection. A slide's table cells share one drawable transaction.
pub(crate) fn find(
    file: &Iwork,
    package: &Package,
    target: &TargetArg<'_>,
    search: &mut Search<'_>,
) -> Result<Commit> {
    let mut nodes = resolve::<Keynote>(file, target, search.limits.max_expanded_targets())?;
    let paragraphs = Search::paragraphs(&mut nodes, 2);
    let mut chain = Chain::new(package.clone());
    let mut pending = Pending::default();
    let mut shapes = Vec::new();
    let mut cells = Vec::new();
    while let Some(node) = nodes.pop() {
        let [slide, role, line, drawable] = node.item().leaf();
        let slide = slide as usize;
        match node.kind() {
            "presentation" | "slide" | "table" | "tr" => nodes.extend(node.child_nodes()),
            "tc" => {
                if let Some(text) = search.cell(&node)? {
                    pending.cells.insert(
                        (slide, drawable as usize, line, node.item().ordinal()),
                        (TableCellValue::Text(text), cells.len()),
                    );
                    cells.push(node);
                }
            },
            "placeholder" | "notes" | "paragraph" if role as usize != DRAWABLE => {
                let lines =
                    (node.kind() == "paragraph").then_some((&paragraphs, slide as u32, role));
                let text = Text::of(&node)
                    .and_then(|text| text.item(file))
                    .and_then(|item| item.text())
                    .ok_or_else(|| {
                        refusal(Code::UnsupportedCapability, "the slide text is missing")
                    })?;
                let selector = SlideSelector::index(slide);
                for (span, change) in search.storage(text, lines)? {
                    if role as usize == NOTES {
                        let error = |e| {
                            at(
                                failure(LeafError::KeynoteNotes(e)),
                                format_args!("{}", node.path()),
                            )
                        };
                        commit_text!(
                            chain,
                            change,
                            error,
                            chain.package.edit_slide_notes(selector),
                            replace,
                            span
                        );
                    } else {
                        let error = |e| {
                            at(
                                failure(LeafError::KeynoteText(e)),
                                format_args!("{}", node.path()),
                            )
                        };
                        let role = if role as usize == TITLE {
                            Role::Title
                        } else {
                            Role::Body
                        };
                        commit_text!(
                            chain,
                            change,
                            error,
                            chain.package.edit_slide_text(selector, role),
                            replace,
                            span
                        );
                    }
                }
            },
            "shape" | "group" | "paragraph" => {
                if node.kind() == "paragraph"
                    || search.contains(node.item().text().unwrap_or_default())
                {
                    shapes.push(node);
                }
            },
            "run" => return Err(element_refusal("find", &node)),
            _ => {},
        }
        file.check_expansion(node.at())?;
    }
    if !shapes.is_empty() {
        let mut edit = chain.package.edit_slide_drawables();
        let mut changed = false;
        for node in &shapes {
            let leaf = node.item().leaf();
            let lines = (node.kind() == "paragraph").then_some(&paragraphs);
            edit.replace_text_matches::<crate::Error>(
                SlideSelector::index(leaf[0] as usize),
                litchi_keynote::DrawableSelector::index(leaf[3] as usize),
                &mut |current| {
                    let change = search.shape(current, lines, leaf)?;
                    changed |= change.is_some();
                    Ok(change.map(|change| (change.text, change.spans)))
                },
            )
            .map_err(|e| at(e, format_args!("{}", node.path())))?;
        }
        if changed {
            let commit = edit.commit().map_err(|e| {
                at(
                    e.into(),
                    format_args!("shape or group matches starting at {}", shapes[0].path()),
                )
            })?;
            super::super::super::find::reject_noop(commit.patch().is_noop())?;
            chain.package = commit.into_package();
            chain.changed = true;
        }
    }
    if !pending.is_empty() {
        pending.flush(&mut chain).map_err(|(error, index)| {
            let cell = cells[index.unwrap_or(0)];
            at(
                error,
                format_args!("table matches including {}", cell.path()),
            )
        })?;
        record(&mut chain.patches)?;
    }
    search.finish(file, Owner::Keynote(chain.package), chain.changed)
}
