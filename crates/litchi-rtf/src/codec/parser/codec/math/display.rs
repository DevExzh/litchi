//! Word writes each line of a display in its own oMath container.
use super::{ControlWord, Parser, Token, ceiling};
use crate::{
    MathElement, MathElementRole, MathObject, MathStructure, MathStructureChild, MathStructureKind,
};

#[derive(Default)]
pub(super) struct Lines<'a>(Vec<MathStructureChild<'a>>);

impl<'a> Lines<'a> {
    pub(super) fn started(&self) -> bool {
        !self.0.is_empty()
    }

    pub(super) fn push(&mut self, content: &mut Vec<MathObject<'a>>) -> crate::Result<()> {
        ceiling::MATH_OBJECT_COUNT.check(self.0.len() + 1)?;
        self.0.push(MathStructureChild::Element(MathElement {
            role: MathElementRole::Element,
            argument_properties: None,
            content: std::mem::take(content),
        }));
        Ok(())
    }

    pub(super) fn finish(mut self, content: &mut Vec<MathObject<'a>>) -> crate::Result<()> {
        if self.started() {
            self.push(content)?;
            content.push(MathObject::Structure(MathStructure::new(
                MathStructureKind::EquationArray,
                None,
                self.0,
            )?));
        }
        Ok(())
    }
}

impl Parser<'_> {
    /// Consume only a standalone break, keeping all other groups on the
    /// normal path so unsupported or mixed content stays opaque.
    pub(super) fn math_line_break(&mut self) -> bool {
        let mut i = self.pos + 1;
        while let Some(Token::Control(word)) = self.tokens.get(i) {
            if *word == ControlWord::Line {
                i += 1;
                while matches!(self.tokens.get(i), Some(Token::Text(t)) if t.trim().is_empty()) {
                    i += 1;
                }
                if matches!(self.tokens.get(i), Some(Token::CloseBrace)) {
                    self.pos = i + 1;
                    return true;
                }
                return false;
            }
            if !Self::math_character_control(word) {
                break;
            }
            i += 1;
        }
        false
    }
}
