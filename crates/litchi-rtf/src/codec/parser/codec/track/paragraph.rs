//! A saved paragraph definition belongs to the current paragraph, not
//! to the next run. Its author and time occur outside the saved group.
use super::{C, Detail, Kind, Parser, Role, Token};

impl Parser<'_> {
    pub(super) fn paragraph_change(&mut self, start: usize) {
        if start + 3 >= self.pos.saturating_sub(1) {
            return;
        }
        let Some(i) = self.new_change(Kind::FormatChange, false) else {
            return;
        };
        let mut author = None;
        let mut date = None;
        let mut from = start;
        while let Some(Token::Control(c)) = from.checked_sub(1).and_then(|j| self.tokens.get(j)) {
            match c {
                C::ParagraphRevisionAuthor(n) => author = Some(*n),
                C::ParagraphRevisionDate(n) => date = Some(*n),
                C::Pard | C::Par | C::TableCell | C::TableRow => break,
                _ => {},
            }
            from -= 1;
        }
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
        let saved = start + 3..self.pos.saturating_sub(1);
        let old = self
            .tokens
            .get(saved.clone())
            .filter(|tokens| {
                matches!(tokens.first(), Some(Token::Control(C::Pard)))
                    && tokens.iter().all(|token| match token {
                        Token::Control(
                            C::Pard
                            | C::ParagraphRsid(_)
                            | C::OutlineLevel(_)
                            | C::InTable
                            | C::TableNestingLevel(_),
                        ) => true,
                        Token::Control(c) => Self::default_paragraph_property_key(c).is_some(),
                        Token::Text(t) => t.is_empty(),
                        _ => false,
                    })
            })
            .and_then(|_| self.token_bytes(&saved))
            .and_then(|r| self.source?.as_bytes().get(r));
        if let Some(t) = &mut self.text_provenance.tracking
            && let Some(change) = t.changes.get_mut(i)
        {
            change.author = author;
            change.date = date;
            change.detail = old.map(|b| Box::new(Detail::Previous(b.to_vec())));
        }
    }
}
