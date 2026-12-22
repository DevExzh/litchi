use super::super::super::find::{Search, record};
use super::{
    Chain, Code, Commit, DRAWABLE, Iwork, Keynote, LeafError, NOTES, Owner, Package, Patch,
    Pending, Result, Role, SlideSelector, TITLE, TableCellValue, TargetArg, Text, element_refusal,
    failure, finish, push, refusal, resolve,
};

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
    while let Some(node) = nodes.pop() {
        let [slide, role, line, drawable] = node.item().leaf();
        let slide = slide as usize;
        match node.kind() {
            "presentation" | "slide" | "table" | "tr" => nodes.extend(node.child_nodes()),
            "tc" => {
                if let Some(text) = search.cell(&node)? {
                    pending.cells.insert(
                        (slide, drawable as usize, line, node.item().ordinal()),
                        (TableCellValue::Text(text), 0),
                    );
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
                        let error = |e| failure(LeafError::KeynoteNotes(e));
                        let mut edit = chain.package.edit_slide_notes(selector).map_err(error)?;
                        edit.replace(span, &change.text).map_err(error)?;
                        let (package, patch) = edit
                            .commit_replacements(&change.spans)
                            .map_err(error)?
                            .into_parts();
                        push(&mut chain, package, Patch::Notes(patch));
                    } else {
                        let error = |e| failure(LeafError::KeynoteText(e));
                        let role = if role as usize == TITLE {
                            Role::Title
                        } else {
                            Role::Body
                        };
                        let mut edit = chain
                            .package
                            .edit_slide_text(selector, role)
                            .map_err(error)?;
                        edit.replace(span, &change.text).map_err(error)?;
                        let (package, patch) = edit
                            .commit_replacements(&change.spans)
                            .map_err(error)?
                            .into_parts();
                        push(&mut chain, package, Patch::Text(patch));
                    }
                    record(&mut chain.patches)?;
                }
            },
            "run" | "paragraph" => return Err(element_refusal("find", &node)),
            _ => {},
        }
        file.check_expansion(node.at())?;
    }
    if !pending.is_empty() {
        pending.flush(&mut chain).map_err(|(error, _)| error)?;
        record(&mut chain.patches)?;
    }
    finish(
        file,
        chain.changed,
        Owner::Keynote(chain.package),
        chain.patches,
        1,
        search.limits,
    )
}
