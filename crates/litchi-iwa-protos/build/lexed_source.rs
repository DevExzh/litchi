//! Handwritten sources split into code, comments and literals, kept while the
//! source rules look for their markers.

use std::{cell::RefCell, rc::Rc};

use super::{production_codec_source, rust_code_maps};

/// A source without its test items, and which of its bytes are code.
pub(super) struct LexedSource {
    source: String,
    pub(super) production: String,
    /// Bytes outside comments.
    pub(super) code: Vec<bool>,
    /// Bytes outside comments and literals.
    pub(super) marker_start: Vec<bool>,
}

thread_local! {
    /// The sources lexed last, newest first. A rule looks for many markers in
    /// one source, and lexing it again for each took most of this script's
    /// time.
    static LEXED: RefCell<Vec<Rc<LexedSource>>> = const { RefCell::new(Vec::new()) };
}

impl LexedSource {
    pub(super) fn of(source: &str) -> Rc<Self> {
        const KEPT: usize = 4;
        LEXED.with_borrow_mut(|kept| {
            let lexed = match kept.iter().position(|lexed| lexed.source == source) {
                Some(index) => kept.remove(index),
                None => Rc::new(Self::new(source)),
            };
            kept.insert(0, Rc::clone(&lexed));
            kept.truncate(KEPT);
            lexed
        })
    }

    fn new(source: &str) -> Self {
        let production = production_codec_source(source).into_owned();
        let (code, marker_start) = rust_code_maps(production.as_bytes());
        Self {
            source: source.to_owned(),
            production,
            code,
            marker_start,
        }
    }
}
