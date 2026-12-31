//! Connector attachments and direct drawing removal.
use super::{Edit, Position, Result, Target};
use crate::slide_order::ConnectionSite;

impl Edit {
    /// Bind the two ends of a connector to shape IDs on its slide.
    /// A missing end is free. Optional x, y, width and height in master
    /// units and mirror flags override the calculated frame.
    ///
    /// # Errors
    ///
    /// Refuses an ambiguous drawing, absent target or unrepresentable anchor.
    pub fn set_connector(
        &mut self,
        target: Target,
        ends: [Option<(u32, ConnectionSite)>; 2],
        axes: [Option<i32>; 4],
        flips: [Option<bool>; 2],
    ) -> Result<()> {
        self.stage(1, |edit| edit.connect(target, ends, axes, flips))
    }

    /// Group at least two distinct direct drawings, selected by their
    /// zero-based positions on the slide. Returns the new group ID.
    ///
    /// # Errors
    ///
    /// Refuses placeholders, missing anchors and inconsistent drawing IDs.
    pub fn group_drawings(
        &mut self,
        slide: Position,
        drawings: &[Position],
        name: Option<String>,
    ) -> Result<u32> {
        self.stage(1, |edit| edit.group_drawings(slide, drawings, name))
    }

    /// Promote a direct group's children into the slide in stacking order.
    ///
    /// # Errors
    ///
    /// Refuses a missing group, invalid coordinates and dependencies on
    /// the group itself that would dangle.
    pub fn ungroup(&mut self, slide: Position, id: u32) -> Result<()> {
        self.stage(1, |edit| edit.ungroup(slide, id))
    }

    /// Remove a drawing by ID, including all members of a group or table,
    /// its connector rules and unshared picture data. A group with only one
    /// remaining drawing dissolves into its parent.
    ///
    /// # Errors
    ///
    /// Refuses a missing drawing or dependencies that would dangle.
    pub fn remove_drawing(&mut self, slide: Position, id: u32) -> Result<()> {
        self.stage(1, |edit| edit.remove_drawing(slide, id))
    }
}
