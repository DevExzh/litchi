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

impl Object {
    /// The XML unit that must travel together, including a shape's click target.
    pub(super) fn drawing_range(&self, xml: &str) -> Option<Range<usize>> {
        if !self.wrapped {
            return Some(self.range());
        }
        let (open, close) = super::super::parts::wrapper_ranges(xml, self)?;
        Some(open.start..close.end)
    }
}

impl Scene {
    /// Group membership changes must not strand a timed effect on another
    /// drawing level. Connector references remain valid by XML ID.
    #[doc(hidden)]
    pub fn can_reparent(&self, xml: &str, members: &mut dyn Iterator<Item = &Object>) -> bool {
        use quick_xml::events::Event;
        let mut ids = std::collections::HashSet::new();
        let mut descendants = Vec::new();
        while let Some(member) = descendants.pop().or_else(|| members.next()) {
            // PowerPoint drops a draw:a and its child inside draw:g, even
            // when the wrapper travels with precisely its original child.
            if member.wrapped {
                return false;
            }
            if let Some(id) = member.id() {
                ids.insert(id);
            }
            descendants.extend(member.children());
        }
        if ids.is_empty()
            || ![":targetElement", ":shape-id", ":begin", ":end"]
                .iter()
                .any(|s| xml.contains(s))
        {
            return true;
        }
        let mut reader = quick_xml::Reader::from_str(xml);
        loop {
            match reader.read_event() {
                Ok(Event::Start(tag) | Event::Empty(tag)) => {
                    for attr in tag.attributes().flatten() {
                        let local = attr.key.local_name();
                        let name = local.as_ref();
                        if !matches!(name, b"targetElement" | b"shape-id" | b"begin" | b"end") {
                            continue;
                        }
                        let raw = super::super::parts::unescape(&attr.value);
                        if raw.split(';').any(|s| {
                            let target = s.trim().trim_start_matches('#');
                            ids.contains(target)
                                || target
                                    .rsplit_once('.')
                                    .is_some_and(|(id, _)| ids.contains(id))
                        }) {
                            return false;
                        }
                    }
                },
                Ok(Event::Eof) => return true,
                Err(_) => return false,
                _ => {},
            }
        }
    }

    /// Whether removing the wrapper would preserve the members' namespace,
    /// geometry and paint and leave no references to a deleted group ID.
    #[doc(hidden)]
    pub fn can_ungroup(&self, xml: &str, group: &Object) -> bool {
        group.title.is_none() && group.description.is_none() && self.can_recreate_group(xml, group)
    }

    /// Replay can restore a group's labels after grouping its members.
    /// Ungrouping in place would discard those labels.
    #[doc(hidden)]
    pub fn can_recreate_group(&self, xml: &str, group: &Object) -> bool {
        let Some(draw) = self.prefixes.draw.as_deref() else {
            return false;
        };
        let Some(tag) = xml.get(group.start_tag.clone()) else {
            return false;
        };
        if group.kind() != ObjectKind::Group
            || group.wrapped
            || group.children().is_empty()
            || !super::super::parts::raw_attributes(tag.as_bytes()).all(|(key, _)| {
                match key.strip_prefix(draw.as_bytes()) {
                    Some(b":name" | b":z-index") => true,
                    // PowerPoint gives its labelled groups a drawing ID.
                    Some(b":id") => group.title.is_some() || group.description.is_some(),
                    _ => false,
                }
            })
        {
            return false;
        }
        let mut cursor = group.start_tag.end;
        let mut labels = [&group.title, &group.description];
        if let [Some(a), Some(b)] = labels
            && a.range.start > b.range.start
        {
            labels.swap(0, 1);
        }
        for label in labels.into_iter().flatten() {
            if !xml
                .get(cursor..label.range.start)
                .is_some_and(|gap| gap.trim_ascii().is_empty())
            {
                return false;
            }
            cursor = label.range.end;
        }
        for member in group.children() {
            let Some(range) = member.drawing_range(xml) else {
                return false;
            };
            if !xml
                .get(cursor..range.start)
                .is_some_and(|s| s.trim_ascii().is_empty())
            {
                return false;
            }
            cursor = range.end;
        }
        xml.get(cursor..group.range.end)
            .and_then(|tail| tail.rsplit_once("</"))
            .is_some_and(|(gap, _)| gap.trim_ascii().is_empty())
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
        if !self
            .scene
            .can_reparent(self.xml, &mut members.iter().map(|&i| &objects[i]))
        {
            return Err(unsupported(
                "grouping would change a drawing hyperlink or animation",
            ));
        }
        let mut xml = format!("<{draw}:g");
        if let Some(label) = name {
            xml.push_str(&format!(r#" {draw}:name="{}""#, escape_attribute(label)));
        }
        xml.push('>');
        let opening = xml.len();
        let mut ranges = Vec::with_capacity(members.len());
        for &i in members {
            // can_reparent established that every member is unwrapped.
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
        if object.z_index().is_some()
            || !self.scene.can_ungroup(self.xml, object)
            || !self
                .scene
                .can_reparent(self.xml, &mut object.children().iter())
        {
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
