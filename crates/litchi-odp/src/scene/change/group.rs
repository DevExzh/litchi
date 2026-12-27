//! Grouping leaves member coordinates and opaque member content untouched.
use super::{
    Fragment, Object, ObjectKind, ObjectRef, Planner, Result, Scene, escape_attribute, invalid,
    missing, unsupported,
};

use litchi_odf_common::core::{AuthoredXmlFragment, XmlSourcePart};
use std::ops::Range;

/// Only the group wrapper is authored. The members can contain arbitrary
/// balanced producer markup, including noncompact attribute spacing.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct GroupMarkup {
    pub(super) xml: String,
    opening: usize,
    members: Vec<Range<usize>>,
}

impl GroupMarkup {
    pub(crate) fn verified(&self, part: &XmlSourcePart) -> Result<AuthoredXmlFragment> {
        let mut group = AuthoredXmlFragment::start_tag(&self.xml.as_bytes()[..self.opening])?;
        let mut end = self.opening;
        for member in &self.members {
            group = group.followed_by(AuthoredXmlFragment::relocated(part, member.clone())?);
            end += member.len();
        }
        Ok(group.followed_by(AuthoredXmlFragment::end_tag(&self.xml.as_bytes()[end..])?))
    }
}

impl Scene {
    /// Whether removing the wrapper would preserve the members' namespace,
    /// geometry and paint and leave no references to a deleted group ID.
    #[doc(hidden)]
    pub fn can_ungroup(&self, xml: &str, group: &Object) -> bool {
        let Some(draw) = self.prefixes.draw.as_deref() else {
            return false;
        };
        let Some(tag) = xml.get(group.start_tag.clone()) else {
            return false;
        };
        group.kind() == ObjectKind::Group
            && !group.children().is_empty()
            && super::super::parts::raw_attributes(tag.as_bytes())
                .all(|(key, _)| key.strip_prefix(draw.as_bytes()) == Some(b":name"))
    }
}

impl Planner<'_> {
    pub(super) fn group(
        &mut self,
        page: usize,
        members: &[usize],
        name: Option<&str>,
    ) -> Result<()> {
        let objects = self.page(page)?.objects();
        let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
        let Some((&top, rest)) = members.split_last() else {
            return Err(invalid("a group needs members"));
        };
        if rest.is_empty() || members.windows(2).any(|w| w[1] <= w[0]) {
            return Err(invalid("a group needs distinct objects in drawing order"));
        }
        let last = objects.get(top).ok_or_else(|| missing("group member"))?;
        let mut xml = format!("<{draw}:g");
        if let Some(label) = name {
            xml.push_str(&format!(r#" {draw}:name="{}""#, escape_attribute(label)));
        }
        xml.push('>');
        let opening = xml.len();
        let mut ranges = Vec::with_capacity(members.len());
        for &i in members {
            let range = objects[i].range();
            xml.push_str(&self.xml[range.clone()]);
            ranges.push(range.clone());
            if i != top {
                self.push(range, Fragment::Delete);
            }
        }
        xml.push_str(&format!("</{draw}:g>"));
        self.push(
            last.range(),
            Fragment::Group(Box::new(GroupMarkup {
                xml,
                opening,
                members: ranges,
            })),
        );
        Ok(())
    }

    pub(super) fn ungroup(&mut self, at: &ObjectRef) -> Result<()> {
        let object = self.object(at)?;
        if !self.scene.can_ungroup(self.xml, object) {
            return Err(unsupported("cannot discard attributes of the group"));
        }
        let inner = &self.xml[object.start_tag.end..object.range.end];
        let (content, _) = inner
            .rsplit_once("</")
            .ok_or_else(|| invalid("missing group end"))?;
        self.push(object.start_tag.clone(), Fragment::Delete);
        self.push(
            object.start_tag.end + content.len()..object.range.end,
            Fragment::Delete,
        );
        Ok(())
    }
}
