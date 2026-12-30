//! Formatting that the model has no place for, counted by property.

use std::cell::RefCell;

use super::dom::Node;
use super::props::enabled;
use crate::compose::notice::{Aspect, Cause, Place, Recorder};

fn set(element: Node<'_>, attribute: &str) -> bool {
    element.attr(attribute).is_some_and(|value| value != "0")
}

fn diagonal(borders: Node<'_>) -> bool {
    ["tl2br", "tr2bl"].iter().any(|line| {
        borders
            .child_val(line)
            .is_some_and(|value| !matches!(value, "nil" | "none"))
    })
}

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
            "hidden" if enabled(element) => "hidden table rows",
            "tcBorders" if diagonal(element) => "diagonal cell lines",
            "paperSrc" if set(element, "first") || set(element, "other") => "paper source",
            "pgNumType" if element.attr("chapStyle").is_some() => "chapter page numbers",
            "hideMark" if enabled(element) => "ignored cell mark",
            "pgBorders" if element.elements().next().is_some() => "page borders",
            "footnotePr" | "endnotePr" if element.elements().next().is_some() => {
                "numbering of notes"
            },
            "ffData" => "form field settings",
            "permStart" => "editing permissions",
            "ins" | "cellIns" if aspect == Aspect::Tables => {
                return self.note(Aspect::TrackedChanges, "tracked table insertions kept");
            },
            "rPrChange" | "pPrChange" | "tblPrChange" | "tcPrChange" | "trPrChange"
            | "sectPrChange" => {
                return self.note(
                    Aspect::TrackedChanges,
                    "current formatting kept without revision history",
                );
            },
            _ => return,
        };
        self.note(aspect, name);
    }

    /// Notes one place that lost the property `name`.
    pub(super) fn note(&self, aspect: Aspect, name: &'static str) {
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
