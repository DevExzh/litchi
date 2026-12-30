//! Edit only the selected level controls. Word may retain extension groups,
//! template IDs and script fonts that are absent from the list model.

use super::{Bump, Commit, Error, Group, Package, Source, Splice, Token, assemble, control_name};
use crate::{edit, lexer::ControlWord as C, list::ListLevel, write::Writer};

fn invalid() -> Error {
    Error::unsupported_source("choose an unambiguous RTF list definition or instance")
}

impl Source<'_> {
    fn list_entry(&self, id: i32, instance: bool) -> Result<&Group, Error> {
        let (table, word): (&[u8], &[u8]) = if instance {
            (b"listoverridetable", b"listoverride")
        } else {
            (b"listtable", b"list")
        };
        let parent = self.root_table(table).ok_or_else(invalid)?;
        let mut groups = self.groups_named(word).filter(|g| {
            g.depth == parent.depth + 1
                && parent.range.contains(&g.range.start)
                && self
                    .direct_tokens(g.open + 1..g.close)
                    .any(|(t, _)| match t {
                        Token::Control(C::ListId(n)) => !instance && *n == id,
                        Token::Control(C::ListOverrideIndex(n)) => instance && *n == id,
                        _ => false,
                    })
        });
        let group = groups.next().ok_or_else(invalid)?;
        if groups.next().is_some() {
            return Err(invalid());
        }
        Ok(group)
    }

    fn controls(&self, group: &Group, keys: &[&[u8]], value: i32, changes: &mut Vec<Splice>) {
        let mut found = false;
        for (t, span) in self.direct_tokens(group.open + 1..group.close) {
            if !matches!(t, Token::Control(_)) {
                continue;
            }
            let name = control_name(self.bytes().get(span.clone()).unwrap_or_default());
            if keys.contains(&name) {
                found = true;
                changes.push(Splice {
                    range: span.clone(),
                    bytes: format!(r"\{}{value} ", String::from_utf8_lossy(name)),
                });
            }
        }
        if !found && let Some(name) = keys.first() {
            let at = group.word_span.end;
            changes.push(Splice {
                range: at..at,
                bytes: format!(r"\{}{value} ", String::from_utf8_lossy(name)),
            });
        }
    }

    fn level_changes(
        &self,
        group: &Group,
        before: &ListLevel<'_>,
        after: &ListLevel<'_>,
        changes: &mut Vec<Splice>,
    ) -> Result<(), Error> {
        let level = self
            .groups_named(b"listlevel")
            .filter(|g| g.depth == group.depth + 1 && group.range.contains(&g.range.start))
            .nth(usize::from(before.level))
            .ok_or_else(invalid)?;
        if before.level_type != after.level_type {
            self.controls(
                level,
                &[b"levelnfc", b"levelnfcn"],
                Writer::<dyn std::io::Write>::list_level_type_value(after.level_type),
                changes,
            );
        }
        if before.start_at != after.start_at {
            self.controls(level, &[b"levelstartat"], after.start_at, changes);
        }
        if before.left_indent != after.left_indent
            && let Some(n) = after.left_indent
        {
            self.controls(level, &[b"li", b"lin"], n, changes);
            if before.tabs.len() == 1 && before.tabs.first() == before.left_indent.as_ref() {
                self.controls(level, &[b"tx"], n, changes);
            }
        }
        if before.number_text != after.number_text {
            let mut data = Vec::new();
            let mut writer = Writer::new(&mut data);
            Writer::<dyn std::io::Write + '_>::write_list_level_text(
                &mut writer,
                &after.number_text,
                "",
            )
            .map_err(|_| invalid())?;
            let mut text = String::from_utf8(data).map_err(|_| invalid())?;
            let numbers = text.split_off(text.find(r"{\levelnumbers").ok_or_else(invalid)?);
            for (name, replacement) in [(b"leveltext".as_slice(), text), (b"levelnumbers", numbers)]
            {
                let Some(old) = self.child_named(level, name) else {
                    let end = level.range.end - 1;
                    changes.push(Splice {
                        range: end..end,
                        bytes: replacement,
                    });
                    continue;
                };
                // Word puts \leveltemplateid inside \leveltext. Replace
                // only the text tokens, keeping controls and opaque groups.
                let mut payload = Some(
                    replacement
                        .get(name.len() + 2..replacement.len() - 1)
                        .ok_or_else(invalid)?,
                );
                for (token, span) in self.direct_tokens(old.open + 1..old.close) {
                    let text = match token {
                        Token::Text(_) | Token::Control(C::Unicode(_) | C::UnicodeSkip(_)) => true,
                        Token::Control(c) => crate::codec::parser::control_symbol_text(c).is_some(),
                        _ => false,
                    };
                    if text {
                        changes.push(Splice {
                            range: span.clone(),
                            bytes: payload.take().unwrap_or_default().to_owned(),
                        });
                    }
                }
                for run in self.scoped_text(old) {
                    changes.push(Splice {
                        range: run.range.clone(),
                        bytes: payload.take().unwrap_or_default().to_owned(),
                    });
                }
                if let Some(data) = payload {
                    let end = old.range.end - 1;
                    changes.push(Splice {
                        range: end..end,
                        bytes: data.to_owned(),
                    });
                }
            }
        }
        Ok(())
    }
}

impl Package {
    /// Change the format, label, start and left indent of an existing level.
    ///
    /// # Errors
    /// Refuses an ambiguous level, invalid template or failed readback.
    pub fn set_list_level(&self, id: i32, level: &ListLevel<'_>) -> Result<Commit, Error> {
        self.change_list(id, false, Some(level), None)
    }

    /// Set a level-zero start override on a numbered instance.
    ///
    /// # Errors
    /// Refuses a missing or ambiguous override or a failed readback.
    pub fn restart_list(&self, id: i32, start: i32) -> Result<Commit, Error> {
        self.change_list(id, true, None, Some(start))
    }

    /// Remove a definition or instance that no other RTF controls use.
    ///
    /// # Errors
    /// Refuses a missing, ambiguous or referenced entry.
    pub fn remove_list(&self, id: i32, instance: bool) -> Result<Commit, Error> {
        self.change_list(id, instance, None, None)
    }

    fn change_list(
        &self,
        id: i32,
        instance: bool,
        level: Option<&ListLevel<'_>>,
        start: Option<i32>,
    ) -> Result<Commit, Error> {
        let bytes = self.source_bytes().ok_or_else(invalid)?;
        let view = edit::run_transport(bytes)?;
        let input = view
            .as_deref()
            .or_else(|| std::str::from_utf8(bytes).ok())
            .ok_or_else(invalid)?;
        let arena = Bump::new();
        let src = Source::new(self, input, &arena)?;
        let entry = src.list_entry(id, instance)?;
        let mut changes = Vec::new();
        if let Some(level) = level {
            let old = self
                .model()
                .list_table()
                .get(id)
                .and_then(|d| d.get_level(level.level))
                .ok_or_else(invalid)?;
            src.level_changes(entry, old, level, &mut changes)?;
        } else if let Some(start) = start {
            let current = self
                .model()
                .list_override_table()
                .get(id)
                .ok_or_else(invalid)?;
            if current.levels.first().and_then(|o| o.start_at) != Some(start) {
                if let Some(first) = src.child_named(entry, b"lfolevel") {
                    if current.levels.first().is_some_and(|l| l.start_at.is_none()) {
                        let at = first.range.end - 1;
                        changes.push(Splice {
                            range: at..at,
                            bytes: format!(r"\listoverridestartat\levelstartat{start}"),
                        });
                    } else {
                        src.controls(first, &[b"levelstartat"], start, &mut changes);
                    }
                } else {
                    src.controls(entry, &[b"listoverridecount"], 1, &mut changes);
                    let at = src
                        .direct_tokens(entry.open + 1..entry.close)
                        .find(|(t, _)| matches!(t, Token::Control(C::ListOverrideIndex(_))))
                        .ok_or_else(invalid)?
                        .1
                        .start;
                    changes.push(Splice {
                        range: at..at,
                        bytes: format!(r"{{\lfolevel\listoverridestartat\levelstartat{start}}}"),
                    });
                }
            }
        } else {
            // Without the override table an \ls matching the definition
            // is ambiguous. Keep the definition until the binding is removed.
            let unresolved = self.model().list_override_table().get(id).is_none();
            for (i, (token, span)) in src.active_tokens() {
                if entry.range.contains(&span.start) {
                    continue;
                }
                let used = match token {
                    Token::Control(C::ListId(n)) => !instance && *n == id,
                    Token::Control(C::ListOverrideIndex(n))
                        if *n == id && (instance || unresolved) =>
                    {
                        // Detaching a paragraph leaves its prefix before the reset.
                        let next = src
                            .tokens
                            .iter()
                            .skip(i + 1)
                            .find(|t| !matches!(t, Token::Control(C::ListLevelIndex(_))));
                        !matches!(next, Some(Token::Control(C::Pard)))
                    },
                    _ => false,
                };
                if used {
                    return Err(Error::unsupported_source(
                        "detach the paragraphs or list instances using this RTF list first",
                    ));
                }
            }
            changes.push(Splice {
                range: entry.range.clone(),
                bytes: String::new(),
            });
        }
        if changes.is_empty() {
            return Ok(Commit::new(self.clone(), self.clone(), 1, Vec::new()));
        }
        if (level.is_some() || start.is_some()) && input.contains(r"\listtext") {
            let affected: std::collections::HashSet<_> = self
                .list_overrides()
                .iter()
                .filter(|o| {
                    if instance {
                        o.index == id
                    } else {
                        o.list_id == id
                    }
                })
                .map(|o| o.index)
                .collect();
            for span in edit::producer_paragraphs::labels::obsolete(
                self,
                input,
                &src.tokens,
                &src.spans,
                &affected,
            )? {
                changes.push(Splice {
                    range: span,
                    bytes: String::new(),
                });
            }
        }
        edit::ensure_changed_publication_allowed(self)?;
        let next =
            Package::from_bytes_with_options(&assemble(input, bytes, changes)?, self.options())?;
        let matched = if let Some(l) = level {
            next.model()
                .list_table()
                .get(id)
                .and_then(|d| d.get_level(l.level))
                .is_some_and(|v| {
                    v.level_type == l.level_type
                        && v.number_text == l.number_text
                        && v.start_at == l.start_at
                        && v.left_indent == l.left_indent
                })
        } else if let Some(n) = start {
            next.model()
                .list_override_table()
                .get(id)
                .and_then(|o| o.levels.first())
                .and_then(|l| l.start_at)
                == Some(n)
        } else if instance {
            next.list_overrides().len() + 1 == self.list_overrides().len()
        } else {
            next.lists().len() + 1 == self.lists().len()
        };
        if !matched || self.text() != next.text() {
            return Err(invalid());
        }
        Ok(Commit::new(self.clone(), next, 1, Vec::new()))
    }
}
