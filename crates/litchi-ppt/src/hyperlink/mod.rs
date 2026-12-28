//! Hyperlink definitions and `PowerPoint` 9 hyperlink extensions.

mod codec;
pub(crate) mod edit;
mod model;
#[cfg(test)]
mod tests;

pub(crate) use model::SlideAddress;
pub use model::{
    Hyperlink, HyperlinkExtension, Hyperlinks, Interaction, InteractionAction, InteractionJump,
    InteractionLimits, InteractionLinkTarget, InteractionTrigger, InteractiveInfoAtom,
    MacroNameAtom, ShapeInteractionEntry,
};

pub(crate) use codec::{encode_record, interaction_source_limits};
#[doc(hidden)]
pub use edit::ClickAction;
pub use edit::{Click, Target};
