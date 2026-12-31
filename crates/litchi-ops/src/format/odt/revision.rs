//! One node per ODT changed region, including deleted content.
use super::{
    Kind, Node, Odt,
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
        let body = self.body()?;
        let changes = body.revisions();
        let problem = match &changes {
            Err(litchi_core::Error::InvalidFormat(message)) => Some(message.clone()),
            Err(_) => return changes.map_err(super::core_error),
            Ok(_) => body.revision_warning().map(str::to_owned),
        };
        if body.has_story_changes() {
            self.0.revision_warning.get_or_init(|| {
                let story=body.story_warning().unwrap_or_else(||"the styles part contains unlisted changes".into());
                Box::new(crate::Error::new(crate::Code::UnsupportedCapability,format!(
                    "{story}. Review header and footer changes in Writer before reviewing all body revisions."
                )))
            });
        }
        if let Some(problem) = problem {
            self.0.revision_warning.get_or_init(|| Box::new(crate::Error::new(
                crate::Code::UnsupportedCapability,
                format!("Some ODT revisions could not be listed ({problem}). Repair the history in Writer."),
            )));
        }
        Ok(changes.unwrap_or_default())
    }

    /// A problem encountered while listing changes. Does not load the document.
    #[doc(hidden)]
    pub fn revision_warning(&self) -> Option<&crate::Error> {
        self.0.revision_warning.get().map(AsRef::as_ref)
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
        let body = self.odt.body()?;
        Ok(body.revision_count() != 0 || body.has_story_changes())
    }
}
