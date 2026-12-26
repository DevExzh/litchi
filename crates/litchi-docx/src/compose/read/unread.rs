//! Formatting that the model has no place for, counted by property.

use std::cell::RefCell;

use super::dom::Node;
use super::props::enabled;
use crate::compose::notice::{Aspect, Cause, Place, Recorder};

/// The properties that were met and left out.
#[derive(Default)]
pub(super) struct Unread(RefCell<Vec<(Aspect, &'static str, u32)>>);

impl Unread {
    /// Notes the elements of a property container that carry formatting.
    pub(super) fn all(&self, aspect: Aspect, container: Node<'_>) {
        for element in container.elements() {
            self.element(aspect, element);
        }
    }

    /// Notes an element that no property was read from.
    pub(super) fn element(&self, aspect: Aspect, element: Node<'_>) {
        let name = match element.name() {
            "shadow" | "textOutline" | "textFill" | "glow" | "reflection" | "props3d"
            | "scene3d" => "text effects",
            "effect" if element.attr("val") != Some("none") => "text animation",
            "fitText" => "fitted text",
            "eastAsianLayout" => "East Asian layout",
            "snapToGrid" if !enabled(element) => "text off the grid",
            "adjustRightInd" if !enabled(element) => "right indent off the grid",
            "textAlignment" if element.attr("val") != Some("auto") => "vertical text alignment",
            "framePr" => "text frame",
            "tblpPr" => "table position",
            "gridBefore" | "gridAfter" if element.attr("val") != Some("0") => {
                "skipped table columns"
            },
            "hideMark" if enabled(element) => "ignored cell mark",
            "pgBorders" if element.elements().next().is_some() => "page borders",
            "footnotePr" | "endnotePr" if element.elements().next().is_some() => {
                "numbering of notes"
            },
            "ffData" => "form field settings",
            "permStart" => "editing permissions",
            _ => return,
        };
        let mut counts = self.0.borrow_mut();
        match counts.iter_mut().find(|(_, known, _)| *known == name) {
            Some((.., count)) => *count = count.saturating_add(1),
            None => counts.push((aspect, name, 1)),
        }
    }

    pub(super) fn report(self, recorder: &mut Recorder) -> crate::Result<()> {
        for (aspect, name, count) in self.0.into_inner() {
            recorder.dropped(aspect, Place::Document, Cause::Property { name, count })?;
        }
        Ok(())
    }
}
