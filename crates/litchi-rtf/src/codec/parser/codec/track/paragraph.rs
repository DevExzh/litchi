//! A saved paragraph definition belongs to the current paragraph, not
//! to the next run. Its author and time occur outside the saved group.
use super::super::State;
use super::{C, Detail, Kind, Parser, Role, Token};

impl Parser<'_> {
    pub(super) fn paragraph_change(&mut self, start: usize) {
        let mut author = None;
        let mut date = None;
        let mut from = start;
        while let Some(token) = from.checked_sub(1).and_then(|j| self.tokens.get(j)) {
            match token {
                Token::Control(C::ParagraphRevisionAuthor(n)) => author = Some(*n),
                Token::Control(C::ParagraphRevisionDate(n)) => date = Some(*n),
                Token::Control(C::Pard | C::Par | C::TableCell | C::TableRow) => break,
                Token::Control(_) => {},
                // Word wraps long runs of controls.
                Token::Text(t) if t.is_empty() => {},
                _ => break,
            }
            from -= 1;
        }
        let old = self.saved_paragraph(from, start);
        if old.as_ref().is_some_and(Vec::is_empty) {
            if let Some(bytes) = self.token_bytes(&(start..self.pos)) {
                self.text_provenance
                    .tracking
                    .get_or_insert_with(Default::default)
                    .unchanged
                    .push(bytes);
            }
            return;
        }
        let Some(i) = self.new_change(Kind::FormatChange, false) else {
            return;
        };
        for j in from..start {
            if matches!(
                self.tokens.get(j),
                Some(Token::Control(
                    C::ParagraphRevisionAuthor(_) | C::ParagraphRevisionDate(_)
                ))
            ) {
                self.change_part(Some(i), j..j + 1, Role::Mark);
            }
        }
        self.change_part(Some(i), start..self.pos, Role::Previous);
        if let Some(t) = &mut self.text_provenance.tracking
            && let Some(change) = t.changes.get_mut(i)
        {
            change.embedded = true;
            change.author = author;
            change.date = date;
            change.detail = old.map(|b| Box::new(Detail::Previous(b)));
        }
    }

    // Word applies only explicit properties from oldpprops. Even a leading
    // pard leaves an omitted indent, alignment or table membership intact.
    fn saved_paragraph(&self, from: usize, start: usize) -> Option<Vec<u8>> {
        let mut prior = State {
            paragraph: self.states.last()?.paragraph,
            ..State::default()
        };
        // Drawing and field text have local formatting outside the body state.
        for token in self.tokens.get(from..start)? {
            if let Token::Control(c) = token
                && Self::default_paragraph_property_key(c).is_some()
            {
                Self::apply_style_property(&mut prior, c).ok()?;
            }
        }
        let current = prior.paragraph;
        let mut bytes = Vec::new();
        let mut unknown = false;
        for i in start + 3..self.pos.saturating_sub(1) {
            match self.tokens.get(i)? {
                Token::Control(
                    C::Pard | C::ParagraphRsid(_) | C::InTable | C::TableNestingLevel(_),
                ) => {},
                Token::Text(t) if t.is_empty() => {},
                Token::Control(c)
                    if matches!(c, C::OutlineLevel(_))
                        || Self::default_paragraph_property_key(c).is_some() =>
                {
                    Self::apply_style_property(&mut prior, c).ok()?;
                    bytes.extend_from_slice(
                        self.source?
                            .as_bytes()
                            .get(self.token_bytes(&(i..i + 1))?)?,
                    );
                },
                Token::Control(C::Unknown(..)) => unknown = true,
                _ => return None,
            }
        }
        if unknown && !bytes.is_empty() {
            return None;
        }
        if prior.paragraph == current {
            bytes.clear();
        }
        Some(bytes)
    }
}
