//! Update a group without dropping its alternate-content identity or axis settings.

use super::{Colors, Group, Groups, Limits, Result, Sparkline, SparklineType, validate_group};

impl Groups {
    /// Take the groups in worksheet order.
    pub fn into_vec(self) -> Vec<Group> {
        self.groups
    }
}

impl Group {
    /// Replace the visual type and colors while retaining both axes.
    #[must_use]
    pub fn with_appearance(mut self, kind: SparklineType, colors: Colors) -> Self {
        self.kind = kind;
        self.colors = colors;
        self
    }

    /// Replace this group's members, keeping the original group identity.
    ///
    /// # Errors
    ///
    /// Returns an error for an empty group or a limit violation.
    pub fn with_sparklines(mut self, items: Vec<Sparkline>, limits: Limits) -> Result<Self> {
        self.items = items;
        validate_group(&self, limits)?;
        Ok(self)
    }
}
