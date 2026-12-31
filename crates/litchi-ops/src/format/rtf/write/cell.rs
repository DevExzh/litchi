//! Route exact cell descendants through the ordinary paragraph and run editor.

use super::super::node::Item;
use super::{
    Code, Commit, Error, FileFormat, NewNode, Path, PathArg, Placement, Props, Result, Rtf,
    SemanticLimits, Step, coalesce::name_is,
};
use crate::target::IntoTarget;
use litchi_rtf::edit::StoryPlaces;

pub(super) enum Change<'a> {
    Set(&'a Props<'a>),
    Add(&'a NewNode<'a>, bool),
    Remove,
    Find(&'a crate::find::Spec<'a>, &'a mut usize),
}

pub(super) fn applies(path: &PathArg<'_>, add: bool) -> bool {
    let steps = path.path().steps();
    path.is_absolute()
        && match steps {
            // A story owns its cell indices. Resolve the story first, then the
            // local body path, so the same cell number in the body stays put.
            [_, _, _, cell, rest @ ..]
                if (name_is(cell, "tc") || name_is(cell, "cell"))
                    && !super::story::within(path) =>
            {
                match rest {
                    [] => add,
                    [p] => name_is(p, "p") || name_is(p, "paragraph"),
                    [p, r] => {
                        !add && (name_is(p, "p") || name_is(p, "paragraph"))
                            && (name_is(r, "run") || name_is(r, "r"))
                    },
                    _ => false,
                }
            },
            _ => false,
        }
}

fn inner(path: &PathArg<'_>) -> PathArg<'static> {
    let steps =
        std::iter::once(Step::new("body")).chain(path.path().steps().iter().skip(4).cloned());
    PathArg::from(Path::from_steps(steps).into_owned())
}

pub(super) fn edit(
    file: &Rtf,
    path: &PathArg<'_>,
    change: Change<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Option<Path<'static>>)> {
    let props = match change {
        Change::Add(node, _) => Some(node.props()),
        Change::Set(p) => Some(p),
        _ => None,
    };
    if let Some(props) = props {
        for (i, (key, _)) in props.iter().enumerate() {
            let canonical = super::super::paragraph::canonical;
            if props
                .iter()
                .take(i)
                .any(|(k, _)| canonical(k.as_str()).eq_ignore_ascii_case(canonical(key.as_str())))
            {
                return Err(
                    Error::new(Code::InvalidValue, "duplicate RTF cell text property")
                        .with_property_wire(key.as_str())
                        .with_format(FileFormat::Rtf),
                );
            }
        }
    }
    let mut cell =
        PathArg::from(Path::from_steps(path.path().steps()[..4].iter().cloned()).into_owned());
    cell.raw = path.raw;
    let parent = super::resolve_exact(file, &cell)?;
    let Item::Cell {
        table, row, cell, ..
    } = parent.item
    else {
        return Err(Error::new(
            Code::UnsupportedPath,
            "choose an RTF table cell",
        ));
    };
    let key = (table, row, cell);
    let apply = || -> Result<_> {
        let places = StoryPlaces::for_cells(&file.0.package)?;
        let doc = file.with_package(places.cell_document(key, true)?);
        let target = inner(path);
        let mut added = None;
        let commit = match change {
            Change::Find(spec, count) => {
                let (commit, matches) = doc.find_replace(&target.into_target()?, spec, limits)?;
                *count = matches;
                commit
            },
            Change::Set(props) => {
                super::set_properties(&doc, target.into_target()?, props.clone(), limits)?
            },
            // Word needs a final paragraph in every cell. Clearing its
            // text keeps the mark, including any producer-specific controls.
            Change::Remove
                if target.path().steps().len() == 2 && doc.0.package.paragraph_count() == 1 =>
            {
                let p = super::resolve_exact(&doc, &target)?;
                if p.body_paragraph().is_some_and(|p| p.is_empty()) {
                    return Err(Error::new(
                        Code::UnsupportedCapability,
                        "an RTF cell must keep its last empty paragraph",
                    )
                    .with_format(FileFormat::Rtf));
                }
                super::set_properties(
                    &doc,
                    target.into_target()?,
                    Props::from_wire([("text", "")]),
                    limits,
                )?
            },
            Change::Remove => super::remove_with_limits(&doc, target.into_target()?, limits)?,
            Change::Add(node, replay) => {
                let place = |sibling: &PathArg<'_>| {
                    if !sibling
                        .path()
                        .steps()
                        .starts_with(&path.path().steps()[..4])
                    {
                        return Err(Error::new(
                            Code::UnsupportedType,
                            "place the new RTF text in the same cell",
                        )
                        .with_format(FileFormat::Rtf));
                    }
                    Ok(inner(sibling))
                };
                let mut inside =
                    NewNode::wire(node.kind_name()).with_props(node.props().clone())?;
                if let Some(placement) = node.placement() {
                    inside = inside.at(match placement {
                        Placement::Before(s) => Placement::Before(place(s)?),
                        Placement::After(s) => Placement::After(place(s)?),
                        Placement::Into(s, at) => Placement::Into(place(s)?, *at),
                        Placement::Start => Placement::Start,
                        Placement::End => Placement::End,
                        Placement::Position(at) => Placement::Position(*at),
                    });
                }
                let (commit, local) = super::add_command(&doc, target, inside, limits, replay)?;
                let root = parent.path().to_path();
                added = Some(
                    Path::from_steps(
                        root.steps()
                            .iter()
                            .chain(local.steps().iter().skip(1))
                            .cloned(),
                    )
                    .into_owned(),
                );
                commit
            },
        };
        let native = super::native_edit(file, limits)?;
        let result = if commit.patch.is_noop() {
            native.commit()?
        } else {
            native.commit_cell_document(&places, key, &commit.after.0.package)?
        };
        Ok((super::publish_format(file, result, limits)?, added))
    };
    apply().map_err(|error| {
        if error.code() != Code::UnsupportedCapability || error.property_wire().is_some() {
            return error;
        }
        let key = props.and_then(|p| p.iter().next()).map(|(k, _)| k.as_str());
        super::scripts::named_refusal(key, error)
    })
}
