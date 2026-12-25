//! Inbound relationships in the current package graph.

use super::{OpcPackage, cmp_ascii_case_insensitive};
use crate::{PackURI, Relationship, Result};
use std::collections::HashSet;

/// How to handle an internal target that cannot be resolved to a part name.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum BrokenTarget {
    /// Ignore the malformed relationship.
    Skip,
    /// Return its resolution error.
    Report,
}

/// Edges that will disappear in the proposed edit. IDs are scoped to one owner.
#[derive(Clone, Copy, Debug)]
pub enum Exclude<'a> {
    /// Include every owner, including the target itself.
    None,
    /// Ignore all outgoing relationships of these parts.
    Owners(&'a [&'a PackURI]),
    /// Ignore one relationship of a part.
    Relationship(&'a PackURI, &'a str),
    /// Ignore a set of relationships of a part.
    Relationships(&'a PackURI, &'a HashSet<String>),
}

/// A metadata-only query against the current graph.
#[derive(Clone, Copy)]
pub struct Inbound<'a> {
    package: &'a OpcPackage,
    target: &'a PackURI,
    exclude: Exclude<'a>,
}

impl OpcPackage {
    /// Find internal relationships to a part name, even if the part is absent.
    /// Includes the package root and self references. Relative paths, queries
    /// and fragments resolve as in [`Relationship::target_partname`].
    #[must_use]
    pub fn inbound<'a>(&'a self, target: &'a PackURI) -> Inbound<'a> {
        Inbound {
            package: self,
            target,
            exclude: Exclude::None,
        }
    }

    fn internal_relationships(
        &self,
        exclude: Exclude<'_>,
    ) -> impl Iterator<Item = (Option<&PackURI>, &Relationship)> {
        let owners = self.iter_parts().map(|p| (Some(p.partname()), p.rels()));
        std::iter::once((None, self.rels()))
            .chain(owners)
            .filter(move |(owner, _)| match (owner, exclude) {
                (Some(name), Exclude::Owners(parts)) => {
                    !parts.iter().any(|p| p.is_equivalent_to(name))
                },
                _ => true,
            })
            .flat_map(move |(owner, rels)| {
                rels.iter().filter_map(move |rel| {
                    if rel.is_external() {
                        return None;
                    }
                    let excluded = match (owner, exclude) {
                        (Some(name), Exclude::Relationship(part, id)) => {
                            rel.r_id() == id && name.is_equivalent_to(part)
                        },
                        (Some(name), Exclude::Relationships(part, ids)) => {
                            name.is_equivalent_to(part) && ids.contains(rel.r_id())
                        },
                        _ => false,
                    };
                    (!excluded).then_some((owner, rel))
                })
            })
    }

    /// Count incoming relationships to every stored part in a single traversal.
    /// Use this for repeated queries on an unchanged graph. The index borrows
    /// part names so its size is bounded by the number of parts.
    ///
    /// # Errors
    /// Returns a resolution error under [`BrokenTarget::Report`].
    pub fn inbound_index(&self, broken: BrokenTarget) -> Result<InboundIndex<'_>> {
        let mut parts: Vec<_> = self.iter_parts().map(|p| (p.partname(), 0)).collect();
        parts.sort_unstable_by(|a, b| cmp_ascii_case_insensitive(a.0.as_str(), b.0.as_str()));
        let mut index = InboundIndex(parts);
        for (_, rel) in self.internal_relationships(Exclude::None) {
            let target = match rel.target_partname() {
                Ok(name) => name,
                Err(_) if broken == BrokenTarget::Skip => continue,
                Err(error) => return Err(error),
            };
            if let Some(i) = index.position(&target) {
                index.0[i].1 += 1;
            }
        }
        Ok(index)
    }
}

/// Inbound counts for stored parts, borrowed from an [`OpcPackage`].
pub struct InboundIndex<'a>(Vec<(&'a PackURI, usize)>);

impl InboundIndex<'_> {
    fn position(&self, target: &PackURI) -> Option<usize> {
        self.0
            .binary_search_by(|(name, _)| {
                cmp_ascii_case_insensitive(name.as_str(), target.as_str())
            })
            .ok()
    }

    /// Number of internal references, or `None` if the part is absent.
    #[must_use]
    pub fn count(&self, target: &PackURI) -> Option<usize> {
        self.position(target).map(|i| self.0[i].1)
    }
}

impl<'a> Inbound<'a> {
    /// Omit the specified edges from this query.
    #[must_use]
    pub fn excluding(mut self, exclude: Exclude<'a>) -> Self {
        self.exclude = exclude;
        self
    }

    /// Yield matching owners and relationships, package root (`None`) first.
    /// Under [`BrokenTarget::Report`], malformed targets yield errors in scan order.
    pub fn matches(
        self,
        broken: BrokenTarget,
    ) -> impl Iterator<Item = Result<(Option<&'a PackURI>, &'a Relationship)>> {
        let filename = self.target.filename();
        self.package
            .internal_relationships(self.exclude)
            .filter_map(move |(owner, rel)| {
                // Resolving a relative target cannot change a final ordinary segment.
                // Reporting errors still requires resolving even definite nonmatches.
                if broken == BrokenTarget::Skip {
                    let last = rel.target_path().rsplit('/').next().unwrap_or_default();
                    if !matches!(last, "" | "." | "..") && !last.eq_ignore_ascii_case(filename) {
                        return None;
                    }
                }
                match rel.target_partname() {
                    Ok(name) if name.is_equivalent_to(self.target) => Some(Ok((owner, rel))),
                    Err(error) if broken == BrokenTarget::Report => Some(Err(error)),
                    _ => None,
                }
            })
    }

    /// Whether any resolvable relationship targets this name. Skips malformed targets.
    #[must_use]
    pub fn any(self) -> bool {
        self.matches(BrokenTarget::Skip).next().is_some()
    }

    /// Whether any internal relationship targets this name.
    ///
    /// # Errors
    /// Returns a resolution error encountered before the first match.
    pub fn try_any(self) -> Result<bool> {
        Ok(self
            .matches(BrokenTarget::Report)
            .next()
            .transpose()?
            .is_some())
    }

    /// Count every matching edge, including distinct IDs of the same owner.
    ///
    /// # Errors
    /// Returns an error if any internal target cannot be resolved.
    pub fn try_count(self) -> Result<usize> {
        self.matches(BrokenTarget::Report)
            .try_fold(0, |count, edge| edge.map(|_| count + 1))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{BlobPart, Part, SourceLimits};

    #[test]
    fn aliases_root_and_self_survive_a_package_round_trip() {
        let mut pkg = OpcPackage::new();
        let name = PackURI::new("/ppt/media/A%2Bb.png").unwrap();
        let alias = PackURI::new("/PPT/Media/a%2bb.PNG").unwrap();
        let mut part = BlobPart::new(name.clone(), "image/png".into(), vec![1]);
        part.relate_to("#preview", "urn:self");
        let slide = PackURI::new("/ppt/slides/slide.xml").unwrap();
        let mut owner = BlobPart::new(slide.clone(), "application/xml".into(), b"<x/>".to_vec());
        owner.relate_to("../MEDIA/./A%2bb.png?x#y", "urn:one");
        owner.relate_to("/ppt/media/a%2Bb.png", "urn:two");
        owner.relate_to_ext("/ppt/media/A%2Bb.png", "urn:external");
        pkg.add_part(Box::new(part));
        pkg.add_part(Box::new(owner));
        pkg.relate_to("PPT/media/A%2Bb.png", "urn:root");
        let mut bytes = Vec::new();
        pkg.write_to(&mut bytes).unwrap();
        let pkg = OpcPackage::from_bytes(&bytes, SourceLimits::default()).unwrap();
        let query = pkg.inbound(&alias);
        assert_eq!(query.try_count().unwrap(), 4);
        assert_eq!(query.matches(BrokenTarget::Skip).count(), 4);
        let (source, _) = query.matches(BrokenTarget::Report).next().unwrap().unwrap();
        assert!(source.is_none());
        let id = pkg
            .get_part(&slide)
            .unwrap()
            .rels()
            .iter()
            .find(|r| r.reltype() == "urn:one")
            .unwrap()
            .r_id();
        let upper = PackURI::new("/PPT/slides/SLIDE.xml").unwrap();
        assert_eq!(
            query
                .excluding(Exclude::Relationship(&upper, id))
                .try_count()
                .unwrap(),
            3
        );
        let ids = pkg
            .get_part(&slide)
            .unwrap()
            .rels()
            .iter()
            .map(|r| r.r_id().to_owned())
            .collect();
        assert_eq!(
            query
                .excluding(Exclude::Relationships(&slide, &ids))
                .try_count()
                .unwrap(),
            2
        );
        assert_eq!(
            query
                .excluding(Exclude::Owners(&[&alias, &slide]))
                .try_count()
                .unwrap(),
            1
        );
        let index = pkg.inbound_index(BrokenTarget::Report).unwrap();
        assert_eq!(index.count(&alias), Some(4));
        assert_eq!(index.count(&slide), Some(0));
    }

    #[test]
    fn malformed_targets_are_distinct_from_dangling_and_external_edges() {
        let mut pkg = OpcPackage::new();
        let name = PackURI::new("/missing.xml").unwrap();
        pkg.relate_to("../escape", "urn:broken");
        let mut part = BlobPart::new(
            PackURI::new("/source.xml").unwrap(),
            "application/xml".into(),
            vec![],
        );
        part.relate_to_ext("missing.xml", "urn:external");
        pkg.add_part(Box::new(part));
        assert!(!pkg.inbound(&name).any());
        assert!(pkg.inbound(&name).try_any().is_err());
        assert!(pkg.inbound_index(BrokenTarget::Report).is_err());
        pkg.get_part_mut(&PackURI::new("/source.xml").unwrap())
            .unwrap()
            .relate_to("MISSING.xml", "urn:dangling");
        assert!(pkg.inbound(&name).any());
        assert_eq!(
            pkg.inbound_index(BrokenTarget::Skip).unwrap().count(&name),
            None
        );
    }
}
