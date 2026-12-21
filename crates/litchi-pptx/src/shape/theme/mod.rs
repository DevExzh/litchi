//! Layered `PresentationML` theme semantics.
//!
//! `DrawingML` color/font schemes and their XML codecs are owned by
//! `litchi-drawingml`; this module retains only `PresentationML` package
//! relationships and the format-specific summary projection.

pub mod package;
pub mod part;

pub use litchi_drawingml::theme::{Color, Face, FontSet, Override, Palette, Script, Slot, System};
pub use package::{
    Authored, ThemeRead, load, load_override, next_part_uri, presentation_theme, validate,
};
pub use part::{
    Color as ParsedColor, Font as ParsedFont, Part as ThemePart, Summary as ThemeSummary,
};

mod edit;
pub use edit::{Commit, Diagnostics, Edit, Error, LimitKind, Patch};
