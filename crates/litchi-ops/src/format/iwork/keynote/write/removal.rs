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
        .remove_slide_table(SlideSelector::index(slide), TableSelector::index(table))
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
            .with_suggestion("in Keynote, check the references to this table and the animations that start automatically after its own")
        })?;
    let (package, patch) = commit.into_parts();
    push(chain, package, Patch::TableRemoval(patch));
    Ok(())
}

/// Removal is a whole command. With a property set the warning policy can
/// skip just the visibility change and retry the remaining keys.
pub(super) fn visibility_error(
    error: litchi_keynote::slide::placeholder::Error,
    setting: bool,
) -> crate::Error {
    use litchi_keynote::slide::placeholder::{Error, Refusal};
    if setting
        && matches!(
            error,
            Error::Refused(Refusal::Animation | Refusal::StyleVisibility)
        )
    {
        return refusal(Code::UnsupportedProperty, error.to_string()).with_property_wire("hidden");
    }
    super::failure(super::LeafError::KeynotePlaceholder(error))
}
