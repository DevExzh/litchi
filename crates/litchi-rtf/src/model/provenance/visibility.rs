//! Visibility of link text and of positions where a link can be inserted.
use crate::lexer::ControlWord;
use crate::stylesheet::{Style, StyleDeclarations, StyleProperty, StyleType};
use std::collections::HashMap;

type Key = (StyleType, u16);

#[derive(Default)]
pub(crate) struct Styles(HashMap<Key, Option<bool>>);

impl Styles {
    /// Resolve each style once, including an explicit reset in a derived style.
    pub(crate) fn new(styles: &[Style<'_>], declarations: &[StyleDeclarations]) -> Self {
        let mut resolved = Self::default();
        if !styles.iter().any(|s| s.formatting.hidden) {
            return resolved;
        }
        let mut parents = HashMap::new();
        for (style, declared) in styles.iter().zip(declarations) {
            let key = (style.style_type, style.id);
            if declared.mask & StyleProperty::Hidden.bit() != 0 {
                resolved.0.insert(key, Some(style.formatting.hidden));
            } else if !declared.complete
                && let Some(parent) = style.based_on
            {
                parents.insert(key, (style.style_type, parent));
            }
        }
        let mut path = Vec::new();
        for &key in parents.keys() {
            let mut next = key;
            while !resolved.0.contains_key(&next) && path.len() < styles.len() {
                let Some(&parent) = parents.get(&next) else {
                    break;
                };
                path.push(next);
                next = parent;
            }
            let value = resolved.0.get(&next).copied().flatten();
            for item in path.drain(..) {
                resolved.0.insert(item, value);
            }
        }
        resolved
    }

    fn get(&self, kind: StyleType, id: u16) -> Option<bool> {
        self.0.get(&(kind, id)).copied().flatten()
    }
}

#[derive(Clone, Copy, Default)]
pub(crate) struct Visibility {
    direct: Option<bool>,
    character: Option<bool>,
    paragraph: Option<bool>,
}

impl Visibility {
    pub(crate) fn new(
        styles: &Styles,
        paragraph: Option<u16>,
        character: Option<u16>,
        direct: Option<bool>,
    ) -> Self {
        Self {
            direct,
            character: character.and_then(|n| styles.get(StyleType::Character, n)),
            paragraph: styles.get(StyleType::Paragraph, paragraph.unwrap_or(0)),
        }
    }

    pub(crate) fn hidden(self) -> bool {
        self.direct.unwrap_or_else(|| self.style_hidden())
    }

    pub(crate) fn style_hidden(self) -> bool {
        self.character.or(self.paragraph).unwrap_or(false)
    }

    pub(crate) fn control(&mut self, word: &ControlWord<'_>, styles: &Styles) {
        match *word {
            ControlWord::Hidden(hidden) => self.direct = Some(hidden),
            ControlWord::Plain => {
                self.direct = None;
                self.character = None;
            },
            ControlWord::CharacterStyle(Some(n)) => {
                self.character = u16::try_from(n)
                    .ok()
                    .and_then(|id| styles.get(StyleType::Character, id));
            },
            ControlWord::ParagraphStyle(Some(n)) => {
                self.paragraph = u16::try_from(n)
                    .ok()
                    .and_then(|id| styles.get(StyleType::Paragraph, id));
            },
            ControlWord::Pard => self.paragraph = styles.get(StyleType::Paragraph, 0),
            _ => {},
        }
    }
}
