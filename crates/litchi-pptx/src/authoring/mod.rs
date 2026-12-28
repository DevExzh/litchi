//! A typed, format-neutral presentation model with a from-scratch PPTX
//! writer and a whole-presentation reader.
//!
//! [`Deck`] holds slides with full shape trees (preset and custom geometry,
//! groups, fills, outlines, rich text, placeholders, pictures, tables),
//! notes, comments, transitions and typed timing sequences, and the masters,
//! layouts and themes
//! they follow. [`write()`] serializes a deck as a new package; [`read()`]
//! reads any package into a deck, resolving placeholder inheritance, and
//! lists what it approximated in [`Deck::issues`].
//!
//! Measurements are EMUs, angles 60000ths of a degree and font sizes
//! hundredths of a point, as DrawingML stores them.
//!
//! ```
//! use litchi_pptx::authoring::{self, Deck, Shape, ShapeKind, Slide, Xfrm};
//!
//! let mut deck = Deck { width: 9_144_000, height: 6_858_000, ..Deck::default() };
//! let mut shape = Shape::new(2, ShapeKind::Shape { text_box: true });
//! shape.xfrm = Some(Xfrm { x: 914_400, y: 914_400, cx: 3_657_600, cy: 914_400, ..Xfrm::default() });
//! shape.text = Some(authoring::TextBody::plain("Hello"));
//! deck.slides.push(Slide::new(vec![shape]));
//! let package = authoring::write(&deck)?;
//! let read = authoring::read(&package)?;
//! assert_eq!(read.slides[0].shapes[0].text.as_ref().unwrap().text(), "Hello");
//! # Ok::<(), litchi_pptx::Error>(())
//! ```

mod chart_part;
mod model;
mod reader;
mod sounds;
mod text;
mod tree;
mod writer;

#[cfg(test)]
mod tests;

pub use model::*;
pub(crate) use reader::placeholder_family;
pub use reader::{
    DrawingActions, adjust_hsl, read, read_for_conversion, read_slide_content,
    read_slide_content_with_media,
};
pub use sounds::{ClickSite, MediaAssets, SoundCue, SoundTrigger};
pub use writer::{assemble, assemble_with_media, assemble_with_tips, write};

/// DrawingML chart data and appearance for native chart frames.
pub use litchi_drawingml::chart::{authoring as chart, types::LegendPosition};
