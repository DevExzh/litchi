//! Traverse internal OPC edges once and remap only private dependencies.
//! XML vocabulary does not determine which parts belong to a copy.
use super::{
    BlobPart, Error, HashMap, HashSet, OpcPart, PackURI, Result, SlideCopyRefusal, TargetMode,
    VecDeque, office_relationship,
};
use litchi_drawingml::diagram::MS_DIAGRAM_DRAWING_REL;
use litchi_opc::{Relationship, Relationships};

// A successful closure is a set. Only a refusal needs a second walk
// in relationship ID order to select a stable cause.
pub(super) fn retry_ordered<T>(visit: impl Fn(bool) -> Result<T>) -> Result<T> {
    match visit(false) {
        success @ Ok(_) | success @ Err(Error::Allocation { .. }) => success,
        Err(_) => visit(true),
    }
}

pub(super) fn relationships(
    links: &Relationships,
    ordered: bool,
) -> Result<impl Iterator<Item = &Relationship>> {
    let mut ordinary = Some(links.iter());
    let mut sorted = Vec::new();
    if ordered && links.len() > 1 {
        ordinary = None;
        sorted = by_id(links)?;
    }
    Ok(ordinary.into_iter().flatten().chain(sorted))
}

pub(crate) fn by_id(links: &Relationships) -> Result<Vec<&Relationship>> {
    let mut sorted = Vec::new();
    sorted
        .try_reserve_exact(links.len())
        .map_err(|source| Error::Allocation {
            resource: "slide-copy relationships",
            source,
        })?;
    sorted.extend(links.iter());
    sorted.sort_unstable_by_key(|r| r.r_id());
    Ok(sorted)
}

pub(super) fn walk(
    roots: Vec<PackURI>,
    limit: usize,
    visit: &mut dyn FnMut(PackURI, &mut VecDeque<PackURI>) -> Result<()>,
) -> Result<HashSet<PackURI>> {
    let mut queue = VecDeque::from(roots);
    let mut seen = HashSet::new();
    while let Some(name) = queue.pop_front() {
        if !seen.insert(name.clone()) {
            continue;
        }
        if seen.len() > limit {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Parts,
                observed: seen.len(),
                maximum: limit,
            });
        }
        visit(name, &mut queue)?;
    }
    Ok(seen)
}

pub(crate) fn dependencies<'a>(
    roots: &[PackURI],
    limit: usize,
    same_deck: bool,
    rels: &dyn Fn(&PackURI) -> Result<&'a Relationships>,
) -> Result<Vec<PackURI>> {
    let seen = retry_ordered(|ordered| {
        walk(roots.to_vec(), limit, &mut |name, queue| {
            for edge in relationships(rels(&name)?, ordered)?.filter(|r| !r.is_external()) {
                if !same_deck && (edge.target_query().is_some() || edge.target_fragment().is_some())
                {
                    return Err(super::invalid(
                        "opened-presentation transfer dependency has a query or fragment",
                    ));
                }
                if same_deck && shared(edge.reltype()) {
                    continue;
                }
                let target = edge.target_partname()?;
                if same_deck && let Err(err) = rels(&target) {
                    if !matches!(err, Error::Opc(litchi_opc::OpcError::PartNotFound(_))) {
                        return Err(err);
                    }
                    // SmartArt can be laid out again from the data model. Discard
                    // an absent render cache only on the new, independent slide.
                    if edge.reltype() == MS_DIAGRAM_DRAWING_REL {
                        continue;
                    }
                    return Err(Error::Relationship(format!(
                        "cannot copy {} through {} because {} is missing",
                        name.as_str(),
                        edge.reltype(),
                        target.as_str()
                    )));
                }
                queue.push_back(target);
            }
            Ok(())
        })
    })?;
    let mut names: Vec<_> = seen.into_iter().collect();
    names.sort_unstable_by(|a, b| a.as_str().cmp(b.as_str()));
    Ok(names)
}

pub(in crate::opened) fn shared(kind: &str) -> bool {
    office_relationship(kind, "slide")
        || office_relationship(kind, "slideLayout")
        || office_relationship(kind, "slideMaster")
        || office_relationship(kind, "theme")
        || office_relationship(kind, "notesMaster")
        || office_relationship(kind, "image")
        || office_relationship(kind, "audio")
        || office_relationship(kind, "video")
        || kind == super::rt::MEDIA
}

pub(in crate::opened) fn part(
    source: &dyn OpcPart,
    name: &PackURI,
    mapping: &HashMap<PackURI, PackURI>,
) -> Result<BlobPart> {
    let mut copied = BlobPart::new_shared(
        name.clone(),
        source.content_type().to_owned(),
        source.blob_arc(),
    );
    for rel in source.rels().iter() {
        let (target, mode) = if rel.is_external() {
            (rel.target_ref().to_owned(), TargetMode::External)
        } else {
            let original = rel.target_partname()?;
            if rel.reltype() == MS_DIAGRAM_DRAWING_REL && !mapping.contains_key(&original) {
                continue;
            }
            let target = if shared(rel.reltype()) && !mapping.contains_key(&original) {
                &original
            } else {
                mapping
                    .get(&original)
                    .ok_or_else(|| Error::slide_copy_refused(SlideCopyRefusal::AmbiguousTopology))?
            };
            {
                let mut path = target.relative_ref(name.base_uri());
                if let Some(start) = rel.target_ref().find(['?', '#']) {
                    path.push_str(&rel.target_ref()[start..]);
                }
                (path, TargetMode::Internal)
            }
        };
        copied.rels_mut().try_add_relationship(
            rel.reltype().to_owned(),
            target,
            rel.r_id().to_owned(),
            mode,
        )?;
    }
    Ok(copied)
}
