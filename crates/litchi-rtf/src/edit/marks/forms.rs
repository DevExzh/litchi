//! Edit only the destinations and text tokens that supplied a legacy form field.
use super::{
    Bump, Commit, Error, Group, Package, Source, Splice, Token, assemble, bookmark_groups, escape,
    inline, rename,
};
use crate::edit::{Edit, ensure_changed_publication_allowed};
use crate::lexer::ControlWord;
use crate::model::provenance::FormSource;
use crate::raw::{FormField, FormFieldType, ProtectionType};
use std::fmt::Write;

/// Changes to one existing form field. Unspecified settings keep their source bytes.
#[derive(Debug, Clone, Copy, Default)]
pub struct FormUpdate<'a> {
    /// Bookmark name.
    pub name: Option<&'a str>,
    /// Whether filling in the field is allowed.
    pub enabled: Option<bool>,
    /// Display text of a text input.
    pub text: Option<&'a str>,
    /// Check state (zero or one) or zero-based list selection.
    pub result: Option<u8>,
    /// Replacement drop-down choices.
    pub items: Option<&'a [String]>,
}

const UNSAFE: Error =
    Error::unsupported_source("cannot isolate this RTF form field. Edit the field in Word");

impl FormField<'_> {
    /// Whether the field settings permit input.
    #[must_use]
    pub fn enabled(&self) -> bool {
        !self.protected
    }

    /// The effective check state or list index. Word omits zero and writes
    /// an explicit 25 for the default.
    #[must_use]
    pub fn effective_result(&self) -> Option<u8> {
        if self.field_type == FormFieldType::Text {
            return None;
        }
        let n = match self.result {
            Some(25) => self.default_result.unwrap_or(0),
            other => other.unwrap_or(0),
        };
        u8::try_from(n).ok().filter(|&i| i < 25)
    }
}

impl Package {
    /// Whether this control accepts a plain value, accounting for any change
    /// to the enabled setting in the same operation.
    #[must_use]
    pub fn form_fillable(&self, index: usize, enabled: Option<bool>) -> bool {
        let Some(field) = self
            .raw()
            .text_provenance()
            .forms
            .get(index)
            .and_then(|p| p.field)
            .and_then(|i| self.fields().get(i))
        else {
            return false;
        };
        let protection = self.raw().protection();
        (!protection.is_protected()
            || protection.protection_type() == ProtectionType::Forms
                && protection.all != Some(true))
            && self.raw().form_fields().get(index).is_some_and(|f| {
                !f.protected || enabled == Some(true) && !protection.is_protected()
            })
            && !field.status.locked
            && field.result_events.is_empty()
    }

    /// Cached result of a legacy form field, including results inside table cells.
    #[must_use]
    pub fn form_result(&self, index: usize) -> Option<&str> {
        let i = self.raw().text_provenance().forms.get(index)?.field?;
        Some(&self.fields().get(i)?.result)
    }
}

impl Edit {
    /// Set or remove legacy form fields by zero-based source index in increasing
    /// order. A missing update removes the complete field.
    ///
    /// # Errors
    /// Refuses overlapping edits, unlocatable destinations and results that
    /// do not read back as requested.
    pub fn commit_forms(
        mut self,
        changes: &[(usize, Option<FormUpdate<'_>>)],
    ) -> Result<Commit, Error> {
        if self.framed() {
            return self.edit_frame(&mut |e| e.commit_forms(changes));
        }
        if !self.operations.is_empty() || !self.marks.is_empty() {
            return Err(Error::PatchConflict);
        }
        self.ensure_operation_room_for(changes.len())?;
        let package = self.source.clone();
        let (bytes, view) = inline::source_bytes_and_view(&package)?;
        let arena = Bump::new();
        let source = Source::new(&package, &view, &arena)?;
        let forms = package.raw().form_fields();
        let mut edits = Vec::new();
        let mut previous = None;
        let mut filling = true;
        for &(i, change) in changes {
            if previous.is_some_and(|last| last >= i) {
                return Err(Error::PatchConflict);
            }
            previous = Some(i);
            let pos = package.raw().text_provenance().forms.get(i).ok_or(UNSAFE)?;
            let field = source.field(pos.field.ok_or(UNSAFE)?).ok_or(UNSAFE)?;
            let start = edits.len();
            let form = forms.get(i).ok_or(UNSAFE)?;
            let marks = package.raw().bookmarks();
            // A bookmark may start just outside the field. Its paired
            // end must enclose the field in that case.
            let mut mark = None;
            if let Some(name) = form.name.as_deref()
                && change.is_none_or(|c| c.name.is_some())
            {
                let first = marks
                    .markers
                    .partition_point(|&(at, _)| (at as usize) < field.range.start);
                // Word closes the run of the preceding text between the
                // bookmark and its field.
                let mut edge = field.open;
                for j in (0..first).rev() {
                    let Ok(pair) = bookmark_groups(&source, &package, j) else {
                        break;
                    };
                    let between = source.tokens.get(pair.0.close + 1..edge);
                    if !between.is_some_and(|t| {
                        t.iter()
                            .all(|t| matches!(t, Token::OpenBrace | Token::CloseBrace))
                    }) {
                        break;
                    }
                    if marks.bookmarks().get(j).is_some_and(|m| m.name == name)
                        && marks
                            .markers
                            .get(j)
                            .is_some_and(|&(_, end)| end as usize >= field.range.end)
                    {
                        mark = Some(pair);
                        break;
                    }
                    edge = pair.0.open;
                }
                if mark.is_none() {
                    for (j, &(at, _)) in marks.markers.iter().enumerate().skip(first) {
                        if at as usize >= field.range.end {
                            break;
                        }
                        if marks.bookmarks().get(j).is_some_and(|m| m.name == name) {
                            mark = Some(bookmark_groups(&source, &package, j)?);
                            break;
                        }
                    }
                }
            }
            if let Some(mut update) = change {
                update.name = update
                    .name
                    .filter(|&name| form.name.as_deref() != Some(name));
                update.enabled = update.enabled.filter(|&on| on != form.enabled());
                update.items = update.items.filter(|items| *items != form.list_entries);
                let first = source.groups.partition_point(|g| g.open < pos.destination);
                let dest = source
                    .groups
                    .get(first)
                    .filter(|g| {
                        g.open == pos.destination
                            && g.close < field.close
                            && g.open > field.open
                            && g.word == b"formfield"
                    })
                    .ok_or(UNSAFE)?;
                update.settings(&source, dest, first, form, &mut edits)?;
                if let Some(name) = update.name {
                    super::check_name(name)?;
                    if marks.contains(name) || forms.iter().any(|f| f.name.as_deref() == Some(name))
                    {
                        return Err(Error::DuplicateBookmark);
                    }
                    if let Some((begin, end)) = mark {
                        rename(&source, begin, name, &mut edits)?;
                        if let Some(end) = end {
                            rename(&source, end, name, &mut edits)?;
                        }
                    }
                }
                filling &=
                    update.name.is_none() && update.enabled.is_none() && update.items.is_none();
                let old = package.form_result(i).ok_or(UNSAFE)?;
                let text = update.display(form, old)?;
                if (text != old
                    || update
                        .result
                        .is_some_and(|n| Some(n) != form.effective_result()))
                    && !package.form_fillable(i, update.enabled)
                {
                    return Err(Error::unsupported_source(
                        "enable the field or edit its locked or nested result in Word",
                    ));
                }
                if text != old {
                    replace_result(&source, field, pos, text, &mut edits)?;
                }
            } else {
                filling = false;
                let kept =
                    inline::field::crossing(&source, field, mark.map(|(start, _)| start.open));
                if let Some((begin, _)) = mark
                    && begin.open < field.open
                {
                    edits.push(Splice {
                        range: begin.range.clone(),
                        bytes: String::new(),
                    });
                }
                if let Some((_, Some(end))) = mark
                    && end.open > field.close
                {
                    edits.push(Splice {
                        range: end.range.clone(),
                        bytes: String::new(),
                    });
                }
                edits.push(Splice {
                    range: field.range.clone(),
                    bytes: String::from_utf8(kept).map_err(|_| UNSAFE)?,
                });
            }
            for edit in edits.iter().skip(start) {
                self.charge_replacement(edit.bytes.len())?;
            }
        }
        if edits.is_empty() {
            return Ok(Commit::new(self.source, package, changes.len(), Vec::new()));
        }
        // Form protection authorizes only filling enabled controls. Keep
        // every document and field protection setting intact.
        if !filling || package.raw().has_unmatched_move_bookmarks() {
            ensure_changed_publication_allowed(&package)?;
        }
        let output = assemble(&view, bytes, edits)?;
        let next = Package::from_owned_bytes_with_options(output, package.options())?;
        let mut removed = 0;
        for &(i, change) in changes {
            let Some(update) = change else {
                removed += 1;
                continue;
            };
            let j = i - removed;
            let form = next.raw().form_fields().get(j).ok_or(UNSAFE)?;
            if update.name.is_some_and(|n| form.name.as_deref() != Some(n))
                || update.enabled.is_some_and(|on| on != form.enabled())
                || update.items.is_some_and(|items| items != form.list_entries)
                || update
                    .result
                    .is_some_and(|n| form.effective_result() != Some(n))
                || next.form_result(j)
                    != Some(update.display(
                        forms.get(i).ok_or(UNSAFE)?,
                        package.form_result(i).ok_or(UNSAFE)?,
                    )?)
            {
                return Err(UNSAFE);
            }
        }
        if next.raw().form_fields().len() + removed != forms.len() {
            return Err(UNSAFE);
        }
        Ok(Commit::new(self.source, next, changes.len(), Vec::new()))
    }
}

impl FormUpdate<'_> {
    fn display<'a>(&'a self, form: &'a FormField<'_>, old: &'a str) -> Result<&'a str, Error> {
        // Word normally leaves the check box and drop-down cache empty.
        // Other producers also store a visible label in fldrslt.
        if let Some(index) = self.result {
            if form.field_type == FormFieldType::CheckBox && index <= 1 {
                return Ok("");
            }
            if form.field_type != FormFieldType::DropDown {
                return Err(UNSAFE);
            }
            let i = usize::from(index);
            let label = match self.items {
                Some(items) => items.get(i).map(String::as_str),
                None => form.list_entries.get(i).map(|s| s.as_ref()),
            }
            .ok_or(UNSAFE)?;
            return Ok(if old.is_empty() { "" } else { label });
        }
        if self.items.is_some() || self.text.is_some() && form.field_type != FormFieldType::Text {
            return Err(UNSAFE);
        }
        Ok(self.text.unwrap_or(old))
    }

    fn settings(
        &self,
        source: &Source<'_>,
        dest: &Group,
        first: usize,
        form: &FormField<'_>,
        edits: &mut Vec<Splice>,
    ) -> Result<(), Error> {
        let mut controls = String::new();
        let mut name = self.name;
        let items = self.items;
        let mut result = self.result.filter(|n| Some(*n) != form.effective_result());
        let mut protect = self.enabled;
        if name.is_none() && items.is_none() && result.is_none() && protect.is_none() {
            return Ok(());
        }
        for (token, span) in source
            .tokens
            .iter()
            .zip(&source.spans)
            .take(dest.close)
            .skip(dest.open + 1)
        {
            let Token::Control(word) = token else {
                continue;
            };
            let bytes = match word {
                ControlWord::FormFieldResult(_) if result.is_some() => {
                    format!(r"\ffres{}", result.take().ok_or(UNSAFE)?)
                },
                ControlWord::FormFieldProtected(_) if protect.is_some() => {
                    protect = None;
                    if form.protected {
                        String::new()
                    } else {
                        r"\ffprot".to_owned()
                    }
                },
                _ => continue,
            };
            edits.push(Splice {
                range: span.clone(),
                bytes,
            });
        }
        if let Some(n) = result {
            let _ = write!(controls, r"\ffres{n}");
        }
        if protect == Some(false) {
            controls.push_str(r"\ffprot");
        }
        let mut groups = source
            .groups
            .iter()
            .skip(first + 1)
            .take_while(|g| g.open < dest.close)
            .peekable();
        let mut replaced = 0;
        while let Some(g) = groups.next() {
            if g.open < replaced {
                continue;
            }
            // Replace a text and its Unicode copy together.
            let word = match groups.peek() {
                Some(inner) if g.word == b"upr" => &inner.word,
                _ => &g.word,
            };
            let bytes = match word.as_slice() {
                b"ffname" if name.is_some() => {
                    format!(r"{{\*\ffname\uc1 {}}}", escape(name.take().ok_or(UNSAFE)?))
                },
                b"ffl" if items.is_some() => String::new(),
                _ => continue,
            };
            replaced = g.close;
            edits.push(Splice {
                range: g.range.clone(),
                bytes,
            });
        }
        if let Some(s) = name {
            let _ = write!(controls, r"{{\*\ffname\uc1 {}}}", escape(s));
        }
        if let Some(values) = items {
            for s in values {
                let _ = write!(controls, r"{{\*\ffl\uc1 {}}}", escape(s));
            }
        }
        if !controls.is_empty() {
            let end = source
                .groups
                .get(first + 1)
                .filter(|g| g.close < dest.close && g.word == b"fftype")
                .unwrap_or(dest)
                .range
                .end
                - 1;
            edits.push(Splice {
                range: end..end,
                bytes: controls,
            });
        }
        Ok(())
    }
}

fn replace_result(
    source: &Source<'_>,
    field: &Group,
    pos: &FormSource,
    text: &str,
    edits: &mut Vec<Splice>,
) -> Result<(), Error> {
    let mut bytes = format!(r"{{\uc1 {}}}", escape(text));
    if pos.text.is_empty() {
        let first = source.groups.partition_point(|g| g.open <= field.open);
        let result = source
            .groups
            .iter()
            .skip(first)
            .take_while(|g| g.open < field.close)
            .find(|g| g.depth == field.depth + 1 && g.word == b"fldrslt");
        let (at, bytes) = match result {
            Some(g) => (g.range.end - 1, bytes),
            None => (field.range.end - 1, format!(r"{{\fldrslt {bytes}}}")),
        };
        edits.push(Splice {
            range: at..at,
            bytes,
        });
        return Ok(());
    }
    for r in &pos.text {
        if r.start <= field.open || r.end > field.close {
            return Err(UNSAFE);
        }
        edits.push(Splice {
            range: source.spans.get(r.start).ok_or(UNSAFE)?.start
                ..source.spans.get(r.end - 1).ok_or(UNSAFE)?.end,
            bytes: std::mem::take(&mut bytes),
        });
    }
    Ok(())
}
