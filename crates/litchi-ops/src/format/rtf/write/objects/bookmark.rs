//! Point bookmarks use the same paired destinations as native rename and removal.
use super::{
    Code, Commit, Error, FileFormat, Path, Position, Predicate, Rtf, SemanticLimits, Step,
    native_edit, publish_format, update::unsupported,
};
use crate::{Props, Result};

pub(super) fn add(
    file: &Rtf,
    p: usize,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    let mut name = None;
    for (key, value) in props.iter() {
        let key = key.as_str();
        if !key.eq_ignore_ascii_case("name") || name.is_some() {
            return Err(unsupported(key, "an RTF point bookmark accepts one name"));
        }
        name = Some(value.as_text().ok_or_else(|| {
            Error::new(Code::InvalidValue, "invalid RTF bookmark name").with_property_wire(key)
        })?);
    }
    let name = name.ok_or_else(|| {
        Error::new(Code::MissingProperty, "a bookmark needs its name")
            .with_property_wire("name")
            .with_format(FileFormat::Rtf)
    })?;
    let mut edit = native_edit(file, limits)?;
    edit.insert_bookmark(p, name)?;
    let commit = publish_format(file, edit.commit()?, limits)?;
    let i = commit
        .after
        .0
        .package
        .raw()
        .bookmarks()
        .bookmarks()
        .iter()
        .position(|b| b.name == name)
        .ok_or_else(|| {
            Error::new(
                Code::UnsupportedCapability,
                "the RTF bookmark did not read back",
            )
        })?;
    Ok((
        commit,
        Path::from_steps([Step::new("bookmark").with(Predicate::Index(Position::new(i)))]),
    ))
}
