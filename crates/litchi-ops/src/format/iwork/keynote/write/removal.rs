//! Remove a slide table together with its private storage and calculation owners.

use litchi_keynote::slide::table::lifecycle::Error;

use super::{
    Chain, Code, FileFormat, Node, Package, Patch, Result, SlideSelector, TableSelector, push,
    refusal,
};

pub(super) fn table(
    chain: &mut Chain<Package>,
    slide: usize,
    table: usize,
    node: Node<'_>,
) -> Result<()> {
    let commit = chain
        .package
        .edit_slide_table_lifecycle()
        .remove(SlideSelector::index(slide), TableSelector::index(table))
        .and_then(|edit| edit.commit())
        .map_err(|error| {
            let code = match error {
                Error::Refused(reason) => crate::error::refusal_code(reason.kind()),
                Error::Limit { .. } => Code::LimitExceeded,
                Error::InvalidSource => Code::CorruptFile,
                _ => Code::InternalError,
            };
            refusal(
                code,
                format!("cannot remove {} because {error}", node.path()),
            )
            .with_format(FileFormat::Keynote)
            .with_suggestion("check references to this table in Keynote before removing it")
        })?;
    let (package, patch) = commit.into_parts();
    push(chain, package, Patch::TableRemoval(patch));
    Ok(())
}
