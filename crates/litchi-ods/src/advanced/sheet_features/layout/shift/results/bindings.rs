//! Resolve the old name before changing its catalog entry, so a local
//! name on another sheet continues to shadow the workbook definition.
use super::{Grid, Result, Results, Splice, pieces, sf};
use crate::names::{Definition, Scope};

pub(super) struct Binding<'a> {
    before: Option<&'a Definition>,
    after: Option<&'a Definition>,
    catalog: &'a mut [Definition],
}

pub(crate) fn definitions(
    package: &sf::Archive,
    old: &[Definition],
    new: &mut [Definition],
) -> Result<Option<Vec<u8>>> {
    let at = old
        .iter()
        .zip(new.iter())
        .position(|(a, b)| a != b)
        .unwrap_or(old.len().min(new.len()));
    // A catalog replacement can reorder many definitions without
    // renaming them. Only follow an individual change of identity.
    let (before, after) = match old.len().cmp(&new.len()) {
        std::cmp::Ordering::Equal if old.get(at + 1..) == new.get(at + 1..) => {
            (old.get(at), new.get(at).cloned())
        },
        std::cmp::Ordering::Greater if old.get(at + 1..) == new.get(at..) => (old.get(at), None),
        std::cmp::Ordering::Less if old.get(at..) == new.get(at + 1..) => {
            (None, new.get(at).cloned())
        },
        _ => return Ok(None),
    };
    let binding = Binding {
        before,
        after: after.as_ref(),
        catalog: new,
    };
    super::changes::refresh_with(package, &[], None, usize::MAX, Some(binding))
}

impl Results<'_> {
    pub(super) fn rebind(
        &mut self,
        grid: &Grid<'_>,
        change: Binding<'_>,
        edits: &mut Vec<Splice>,
    ) -> Result<()> {
        let sheet = |def: &Definition| match def.scope() {
            Scope::Global => 0,
            Scope::Sheet(s) => self
                .sheets
                .get(&s.to_lowercase())
                .copied()
                .unwrap_or(usize::MAX),
        };
        let was = change
            .before
            .and_then(|d| self.names.get(&(sheet(d), d.name().to_lowercase())))
            .copied();
        let new = change.after;
        let rename = change
            .before
            .zip(new)
            .filter(|(a, b)| a.name() != b.name() || a.scope() != b.scope());
        let mut changed_expressions = false;
        for i in 0..self.formulas.len() {
            let f = &self.formulas[i];
            if Some(i) == was {
                continue;
            }
            let mut at = 0;
            let mut out = String::new();
            let mut start = 0;
            let mut quoted = None;
            for piece in pieces(&f.text) {
                let end = at + piece.text.len();
                // A quoted tab and the name following its dot are separate
                // lexical pieces, but identify a single local definition.
                let mut token = piece.text;
                if let Some(begin) = quoted.take()
                    && token.starts_with('.')
                {
                    at = begin;
                    token = &f.text[at..end];
                } else if token.starts_with('\'') {
                    quoted = Some(at - usize::from(f.text[..at].ends_with('$')));
                }
                if !piece.in_array
                    && !f.text[end..].trim_start().starts_with('(')
                    && token
                        .starts_with(|c: char| c.is_alphabetic() || matches!(c, '$' | '_' | '\''))
                {
                    let existing = self.name(f.at.sheet, token);
                    let uses = was.is_some() && existing == was;
                    let captured = new.is_some_and(|d| {
                        (sheet(d) == 0 || sheet(d) == f.at.sheet)
                            && token.trim_start_matches('$').eq_ignore_ascii_case(d.name())
                    });
                    if uses || captured {
                        self.dirty.push(i);
                    }
                    if uses && let Some((from, to)) = rename {
                        let prefix = token
                            .get(..token.len().saturating_sub(from.name().len()))
                            .ok_or_else(|| sf::invalid_error("ambiguous ODS name in formula"))?;
                        if self.name(f.at.sheet, to.name()).is_some_and(|j| {
                            j != i
                                && Some(j) != was
                                && self.formulas[j].at.sheet == f.at.sheet
                                && sheet(to) == 0
                        }) {
                            return Err(litchi_core::Error::Unsupported(
                                "a local name would shadow the renamed workbook name. Choose another name".into(),
                            ));
                        }
                        out.push_str(&f.text[start..at]);
                        if from.scope() != to.scope() {
                            if let Scope::Sheet(target) = to.scope() {
                                out.push('$');
                                out.push_str(&sf::quoted_sheet(target));
                                out.push('.');
                            } else {
                                out.push_str("$$");
                            }
                        } else {
                            out.push_str(prefix);
                        }
                        out.push_str(to.name());
                        start = end;
                    }
                }
                at = end;
            }
            if start == 0 {
                continue;
            }
            out.push_str(&f.text[start..]);
            if f.named {
                self.formulas[i].text = out.into();
                changed_expressions = true;
            } else {
                let s = &grid.spans[f.span];
                let key = crate::advanced::attribute_field(
                    grid.xml,
                    grid.spans,
                    f.span,
                    super::TABLE,
                    "formula",
                    true,
                )?
                .ok_or_else(|| sf::invalid_error("missing ODS formula"))?;
                let tag =
                    super::super::database::replace(&grid.xml[s.start..s.tag_end], &key, &out)?;
                self.formulas[i].edit = edits.len();
                super::put(edits, s.start..s.tag_end, tag);
            }
        }
        if changed_expressions {
            for def in change.catalog {
                let Some(&index) = self.names.get(&(sheet(def), def.name().to_lowercase())) else {
                    continue;
                };
                if Some(index) != was
                    && let Definition::Expression(expr) = def
                {
                    expr.expression = self.formulas[index].text.to_string();
                }
            }
        }
        self.moved = true;
        Ok(())
    }
}
