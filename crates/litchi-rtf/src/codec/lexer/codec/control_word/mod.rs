//! RTF control-word vocabulary and specification dispatch.

mod dispatch;
mod formatting;
mod model;
mod repair;

pub(super) use dispatch::match_control_word;
pub(crate) use model::ControlWord;
