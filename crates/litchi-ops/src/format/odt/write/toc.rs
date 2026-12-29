//! Outline index operations. Paths enumerate indexes, insertion positions
//! enumerate body blocks, as in the DOCX writer.
use super::{
    Code, Coerced, Commit, Kind, LeafPlacement, LimitKind, NewNode, Node, Odt, Path, Placement,
    Position, Predicate, Props, Result, SemanticLimits, Step, bound, coerce, finish, refusal, spec,
    staging_error, wrong,
};
use crate::format::odt::node::Part;
use litchi_odt::body::ContentsUpdate;

impl Odt {
    pub(crate) fn kept_index_entries(&self) -> bool {
        self.0.kept_index_entries.get().is_some()
    }
}

fn unsupported(name: &str) -> crate::Error {
    refusal(
        Code::UnsupportedProperty,
        "cannot apply this property to the ODT table of contents",
    )
    .with_property_wire(name)
}

fn settings(file: &Odt, props: &Props<'_>, add: bool) -> Result<(ContentsUpdate, Option<usize>)> {
    let mut update = ContentsUpdate::default();
    let mut cache = None;
    let mut seen = 0u8;
    let rebound = file.body()?.has_rebound_prefixes();
    for (key, value) in props.iter() {
        let name = key.as_str();
        let Some((i, spec)) = spec::TOC_PROPS.iter().enumerate().find(|(_, p)| {
            p.name.eq_ignore_ascii_case(name) && (p.access.set || add && p.access.add)
        }) else {
            return Err(unsupported(name));
        };
        if seen & (1 << i) != 0 {
            return Err(
                refusal(Code::InvalidArgument, "repeated table of contents property")
                    .with_property_wire(name),
            );
        }
        seen |= 1 << i;
        let scalar = coerce(value, spec.ty, spec.name).map_err(|error| {
            if i == 5
                && value
                    .as_text()
                    .is_some_and(|v| v.eq_ignore_ascii_case("heavy"))
            {
                unsupported(name)
            } else {
                error.with_property_wire(name)
            }
        })?;
        match (i, scalar) {
            (0, Some(Coerced::Text(range))) => {
                let bad = || {
                    refusal(Code::InvalidValue, "levels are a range such as 1-3")
                        .with_property_wire(name)
                };
                let (first, last) = range.split_once('-').ok_or_else(bad)?;
                let first = first.trim().parse::<u8>().map_err(|_| bad())?;
                let last = last.trim().parse::<u8>().map_err(|_| bad())?;
                if first == 0 || first > last || last > 10 {
                    return Err(bad());
                }
                if first != 1 {
                    return Err(unsupported(name));
                }
                update.levels = Some(last);
            },
            (1, Some(Coerced::Text(title))) => update.title = Some(title),
            (1, None) => update.title = Some(String::new()),
            (2, Some(Coerced::Bool(v))) => update.hyperlinks = Some(v),
            (3, Some(Coerced::Bool(v))) => update.page_numbers = Some(v),
            (5, Some(Coerced::Token(v))) => {
                update.leader = Some(match v {
                    "dot" => Some('.'),
                    "hyphen" => Some('-'),
                    "underscore" => Some('_'),
                    "middleDot" => Some('·'),
                    _ => None,
                })
            },
            (6, Some(Coerced::Int(n @ 0..=1_000_000))) => cache = Some(n as usize),
            _ => return Err(wrong(spec.name).with_property_wire(name)),
        }
        if rebound {
            return Err(super::comment::rebound(name));
        }
    }
    if rebound {
        return Err(super::comment::rebound("toc"));
    }
    Ok((update, cache))
}

pub(super) fn add(
    file: &Odt,
    parent: &Node<'_>,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    if parent.kind != Kind::Body {
        return Err(refusal(
            Code::UnsupportedCapability,
            "a table of contents is added under the body",
        ));
    }
    let (settings, cache) = settings(file, node.props(), true)?;
    bound(
        LimitKind::StagedBytes,
        settings.title.as_ref().map_or(0, String::len),
        limits.max_staged_bytes(),
    )?;
    let place = match node.placement() {
        Some(Placement::Position(pos) | Placement::Into(_, Some(pos))) => {
            let mut blocks = file.body()?.root().children();
            if pos.get() == 0 {
                LeafPlacement::Start
            } else if let Some(n) = blocks.nth(pos.get()) {
                LeafPlacement::Before(n.id())
            } else if pos.get() == file.body()?.root().children().count() {
                LeafPlacement::End
            } else {
                return Err(refusal(
                    Code::OutOfRange,
                    "the ODT insertion position is outside the parent",
                ));
            }
        },
        placement => super::placement_in(file, parent, Kind::Toc, placement, None)?.0,
    };
    let mut edit = file.body_edit()?;
    let index = edit
        .insert_contents(place, &settings, cache)
        .map_err(staging_error)?;
    let path = Path::from_steps([Step::new("toc").with(Predicate::Index(Position::new(index)))]);
    Ok((finish(file, edit, 1, limits)?, path))
}

pub(super) fn modify(
    file: &Odt,
    nodes: &[Node<'_>],
    props: Option<&Props<'_>>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    if props.is_none() && file.body()?.has_rebound_prefixes() {
        return Err(super::comment::rebound("toc"));
    }
    let settings = props
        .map(|p| settings(file, p, false).map(|pair| pair.0))
        .transpose()?;
    let bytes = settings
        .as_ref()
        .and_then(|s| s.title.as_ref())
        .map_or(0, String::len);
    bound(
        LimitKind::StagedBytes,
        bytes.saturating_mul(nodes.len()),
        limits.max_staged_bytes(),
    )?;
    bound(LimitKind::Operations, nodes.len(), limits.max_operations())?;
    let mut edit = file.body_edit()?;
    for node in nodes {
        let Some(Part::Toc(index)) = node.part() else {
            return Err(refusal(
                Code::InvalidSelector,
                "select only tables of contents",
            ));
        };
        edit.edit_contents(index as usize, settings.as_ref(), false)
            .map_err(|e| {
                if matches!(
                    e,
                    litchi_odf_common::Error::Core(litchi_core::Error::Unsupported(_))
                ) {
                    let name = props
                        .and_then(|p| {
                            p.iter()
                                .find(|(k, _)| k.as_str().eq_ignore_ascii_case("title"))
                        })
                        .or_else(|| props.and_then(|p| p.iter().next()))
                        .map_or("toc", |(k, _)| k.as_str());
                    unsupported(name)
                } else {
                    staging_error(e)
                }
            })?;
    }
    let kept = edit.kept_index_entries();
    let commit = finish(file, edit, nodes.len(), limits)?;
    if kept && !commit.patch.is_noop() {
        let _ = commit.after.0.kept_index_entries.set(());
    }
    Ok(commit)
}
