//! Resolve the old name before changing its catalog entry, so a local
//! name on another sheet continues to shadow the workbook definition.
use super::{Grid, Result, Results, Splice, pieces, sf};
use crate::names::{Definition, Scope};

pub(super) struct Binding<'a> {
    before: Option<&'a Definition>,
    after: Option<usize>,
    catalog: &'a mut [Definition],
}

impl Binding<'_> {
    pub(super) fn rename(&self) -> Option<(&Definition, &Definition)> {
        self.before
            .zip(self.after.and_then(|i| self.catalog.get(i)))
            .filter(|(a, b)| a.name() != b.name() || a.scope() != b.scope())
    }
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
            (old.get(at), Some(at))
        },
        std::cmp::Ordering::Greater if old.get(at + 1..) == new.get(at..) => (old.get(at), None),
        std::cmp::Ordering::Less if old.get(at..) == new.get(at + 1..) => (None, Some(at)),
        _ => return Ok(None),
    };
    let binding = Binding {
        before,
        after,
        catalog: new,
    };
    super::changes::refresh_with(package, &[], None, usize::MAX, Some(binding))
}

struct Plan<'a> {
    was: Option<usize>,
    new: Option<&'a Definition>,
    rename: Option<(&'a Definition, &'a Definition)>,
    target: usize,
}

impl Results<'_> {
    #[inline(never)]
    pub(super) fn rebind(
        &mut self,
        grid: &Grid<'_>,
        change: Binding<'_>,
        edits: &mut Vec<Splice>,
        styles: &mut Vec<Splice>,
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
        let new = change.after.and_then(|i| change.catalog.get(i));
        let rename = change.rename();
        let plan = Plan {
            was,
            new,
            rename,
            target: new.map_or(0, sheet),
        };
        if rename.is_some() {
            if grid.xml.contains("condition") {
                self.rules(grid.xml, grid.spans, &plan, edits)?;
            }
            if let Some(xml) = grid.package.styles_xml()
                && xml.contains(":condition")
            {
                self.rules(xml, &sf::scan(xml)?, &plan, styles)?;
            }
        }
        let mut changed_expressions = false;
        for i in 0..self.formulas.len() {
            let f = &self.formulas[i];
            if Some(i) == was {
                continue;
            }
            let (out, dirty) = self.rewrite(&f.text, Some(f.at.sheet), &plan, false)?;
            if dirty {
                self.dirty.push(i);
            }
            let Some(out) = out else { continue };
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

    // Only the caller's original scope determines which name a token uses.
    // Cell formulas, named formulas and conditions share this decision.
    #[inline(never)]
    fn rewrite(
        &self,
        text: &str,
        owner: Option<usize>,
        plan: &Plan<'_>,
        condition: bool,
    ) -> Result<(Option<String>, bool)> {
        let mut at = 0;
        let mut start = 0;
        let mut quoted = None;
        let mut out = String::new();
        let mut dirty = false;
        let mut skip = if text.starts_with("of:") { 3 } else { 0 };
        let sheet = owner.unwrap_or(0);
        for piece in pieces(text) {
            let mut token = piece.text;
            let end = at + token.len();
            if let Some(begin) = quoted.take()
                && token.starts_with('.')
            {
                at = begin;
                token = &text[at..end];
            } else if token.starts_with('\'') {
                quoted = Some(at - usize::from(text[..at].ends_with('$')));
            }
            let begin = at;
            at = end;
            if begin < skip
                || piece.in_array
                || text[end..].trim_start().starts_with('(')
                || !token.starts_with(|c: char| c.is_alphabetic() || matches!(c, '$' | '_' | '\''))
            {
                continue;
            }
            // The ODF predicate is split at hyphens by the formula lexer.
            if condition
                && [
                    "cell-content",
                    "is-true-formula",
                    "formula-is",
                    "not-between",
                ]
                .iter()
                .any(|p| text[begin..].starts_with(p))
            {
                let predicate =
                    text[begin..].trim_start_matches(|c: char| c.is_ascii_alphabetic() || c == '-');
                if predicate.trim_start().starts_with('(') {
                    skip = text.len() - predicate.len();
                    continue;
                }
            }
            let existing = self.name(sheet, token);
            let uses = plan.was.is_some() && existing == plan.was;
            let bare = token.trim_start_matches('$');
            let captured = plan.new.is_some_and(|d| {
                (plan.target == 0 || plan.target == sheet) && bare.eq_ignore_ascii_case(d.name())
            });
            dirty |= uses || captured;
            let Some((from, to)) = plan.rename else {
                continue;
            };
            if owner.is_none()
                && bare.eq_ignore_ascii_case(from.name())
                && (from.scope().sheet_name().is_some()
                    || self.names.keys().any(|(s, n)| {
                        *s != 0
                            && (n.eq_ignore_ascii_case(bare)
                                || plan.target == 0 && n.eq_ignore_ascii_case(to.name()))
                    }))
            {
                return sf::invalid("unknown sheet for a local ODS name");
            }
            if !uses {
                continue;
            }
            if plan.target == 0
                && self
                    .name(sheet, to.name())
                    .is_some_and(|j| Some(j) != plan.was && self.formulas[j].at.sheet == sheet)
            {
                return Err(litchi_core::Error::Unsupported(
                    "a local name would shadow the renamed workbook name. Choose another name"
                        .into(),
                ));
            }
            out.push_str(&text[start..begin]);
            if from.scope() != to.scope() {
                if let Scope::Sheet(target) = to.scope() {
                    out.push('$');
                    out.push_str(&sf::quoted_sheet(target));
                    out.push('.');
                } else {
                    out.push_str("$$");
                }
            } else {
                let prefix = token
                    .get(..token.len().saturating_sub(from.name().len()))
                    .ok_or_else(|| sf::invalid_error("ambiguous ODS name in formula"))?;
                out.push_str(prefix);
            }
            out.push_str(to.name());
            start = end;
        }
        if start == 0 {
            return Ok((None, dirty));
        }
        out.push_str(&text[start..]);
        Ok((Some(out), dirty))
    }

    fn rules(
        &self,
        xml: &str,
        spans: &[sf::Span],
        plan: &Plan<'_>,
        edits: &mut Vec<Splice>,
    ) -> Result<()> {
        use crate::advanced::{CALCEXT, STYLE, TABLE, attribute_field, resolved_attribute};
        for (i, s) in spans.iter().enumerate() {
            let (ns, attr) = match (s.namespace.as_deref(), s.local.as_str()) {
                (Some(TABLE), "content-validation") => (TABLE, "condition"),
                (Some(STYLE), "map") => (STYLE, "condition"),
                (Some(CALCEXT), "condition") => (CALCEXT, "value"),
                _ => continue,
            };
            let get = |index, key| resolved_attribute(xml, spans, index, ns, key);
            let Some(value) = get(i, attr)? else { continue };
            let mut base = get(i, "base-cell-address")?;
            if base.is_none()
                && ns == CALCEXT
                && let Some(p) = s.parent
            {
                base = get(p, "target-range-address")?;
            }
            let sheet = base
                .as_deref()
                .and_then(sf::parse_address)
                .and_then(|(name, _)| self.sheets.get(&name?.to_lowercase()).copied());
            let refusal = || {
                let label = match ns {
                    TABLE => get(i, "name"),
                    STYLE => get(s.parent.unwrap_or(i), "name"),
                    _ => get(i, "apply-style-name"),
                };
                let name = label
                    .ok()
                    .flatten()
                    .or_else(|| base.clone())
                    .unwrap_or_default();
                litchi_core::Error::Unsupported(format!(
                    "cannot update ODS {} '{name}'. Check its condition and base sheet before renaming the name",
                    s.local
                ))
            };
            if let (Some(out), _) = self
                .rewrite(&value, sheet, plan, true)
                .map_err(|_| refusal())?
            {
                if !crate::codec::formula::pieces::complete(&out) {
                    return Err(refusal());
                }
                let key = attribute_field(xml, spans, i, ns, attr, true)?.ok_or_else(refusal)?;
                let tag = super::super::database::replace(&xml[s.start..s.tag_end], &key, &out)
                    .map_err(|_| refusal())?;
                super::put(edits, s.start..s.tag_end, tag);
            }
        }
        Ok(())
    }
}
