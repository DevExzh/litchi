//! The character formatting that all runs of a paragraph share.
use std::cell::OnceCell;

use litchi_docx::Paragraph;
use litchi_docx::properties as direct;

use super::Docx;
use super::props::run;
use super::spec::{PARAGRAPH_PROPS, RUN_PROPS, index_of};
use crate::node::Value;

/// The keys, in the order of the paragraph properties.
const KEYS: [&str; 12] = [
    "font.latin",
    "font.ea",
    "font.cs",
    "font.asciiTheme",
    "font.hAnsiTheme",
    "font.eaTheme",
    "font.csTheme",
    "size.cs",
    "bold.cs",
    "italic.cs",
    "underline.color",
    "rStyle",
];

/// Their places in the run properties.
const RUN: [usize; KEYS.len()] = {
    let first = index_of(PARAGRAPH_PROPS, KEYS[0]);
    let mut places = [0; KEYS.len()];
    let mut at = 0;
    while at < places.len() {
        assert!(index_of(PARAGRAPH_PROPS, KEYS[at]) == first + at);
        places[at] = index_of(RUN_PROPS, KEYS[at]);
        at += 1;
    }
    places
};

type Values = [Option<Value<'static>>; KEYS.len()];

/// Read when a value is asked for.
pub(crate) struct Text<'a> {
    paragraph: Option<&'a Paragraph>,
    values: OnceCell<Option<Box<Values>>>,
}

impl<'a> Text<'a> {
    /// Without a paragraph no key has a value.
    pub(super) const fn new(paragraph: Option<&'a Paragraph>) -> Self {
        Self {
            paragraph,
            values: OnceCell::new(),
        }
    }

    pub(super) fn empty(&self) -> bool {
        self.paragraph
            .is_some_and(|p| p.text().is_ok_and(|t| t.is_empty()))
    }

    /// The value of the key at `at`, or `None` when a run differs or has
    /// none.
    pub(super) fn value(&self, docx: &Docx, at: usize) -> Option<Value<'static>> {
        let values = self.values.get_or_init(|| self.read(docx));
        values.as_ref()?.get(at)?.clone()
    }

    #[cold]
    fn read(&self, docx: &Docx) -> Option<Box<Values>> {
        // Most paragraphs have none of the elements, which costs no parsing.
        let stated = |xml: &[u8]| {
            [&b"rFonts"[..], b"rStyle", b"Cs", b"color="]
                .iter()
                .any(|name| memchr::memmem::find(xml, name).is_some())
        };
        let mut values: Option<Box<Values>> = None;
        let mut visit = |properties: &direct::Run| match &mut values {
            None => values = Some(Box::new(RUN.map(|at| run(properties, at)))),
            Some(values) => {
                for (value, at) in values.iter_mut().zip(RUN) {
                    if value.is_some() && *value != run(properties, at) {
                        *value = None;
                    }
                }
            },
        };
        self.paragraph?
            .visit_text_properties(&stated, &mut visit)
            .ok()?;
        // A selected compatibility branch can hide other runs.
        values.filter(|_| super::nav::load_body(docx).is_ok_and(|body| body.raw_positions_proven()))
    }
}
