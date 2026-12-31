//! One node per ODT changed region, including deleted content.
use super::{
    Kind, Node, Odt, core_error,
    node::{Address, Step, Target},
};
use crate::Result;
use litchi_odt::parser::{ChangeType, TrackChange};

pub(super) fn property(change: &TrackChange, index: usize) -> Option<&str> {
    match index {
        0 => Some(match change.change_type {
            ChangeType::Insertion => "ins",
            ChangeType::Deletion => "del",
            ChangeType::FormatChange => "format",
        }),
        1 => change.author.as_deref(),
        2 => change.date.as_deref(),
        3 => Some(&change.id),
        4 => Some(&change.content),
        _ => None,
    }
}

impl Odt {
    pub(super) fn revisions(&self) -> Result<&[TrackChange]> {
        self.body()?.revisions().map_err(core_error)
    }
}

impl<'f> Node<'f> {
    pub(super) fn revision(odt: &'f Odt, i: usize, change: &'f TrackChange) -> Self {
        Self::new(
            odt,
            Kind::Revision,
            Target::Revision(change),
            Address::root().with(Step::new(Kind::Revision, i as u32)),
        )
    }

    pub(crate) fn has_revisions(&self) -> Result<bool> {
        Ok(self.odt.body()?.revision_count() != 0)
    }
}
