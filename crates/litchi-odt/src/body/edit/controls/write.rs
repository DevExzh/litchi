//! Change only current values. A form's reset value is independent in Writer.

use super::super::{BodyEdits, Claim, Splice, apply_attribute, end_tag};
use super::{Body, Control, NodeId, Ns, Range, Result, invalid, xml};
use litchi_core::Error;

#[derive(Debug, Default)]
pub struct Update {
    pub name: Option<String>,
    pub value: Option<Value>,
}

#[derive(Debug)]
pub enum Value {
    Text(String),
    Checked(bool),
    Result(usize),
}

// XML parsers normalize literal attribute whitespace to spaces. Encode only
// the new string, leaving all other attributes and their quoting intact.
fn string_attribute(
    tag: &mut String,
    p: &xml::Prefixes,
    ns: Ns,
    key: &str,
    value: &str,
) -> Result<()> {
    xml::check_text(value, "control attribute")?;
    apply_attribute(tag, p, ns, key, Some(value));
    if value.contains(['\n', '\t', '\r']) {
        let (_, range) = xml::attribute_span(tag, &format!("{}:{key}", p.prefix(ns)))
            .ok_or_else(|| invalid("missing control attribute"))?;
        let escaped = xml::spell_breaks(&tag[range.clone()], '\n', "&#10;");
        let escaped = xml::spell_breaks(&escaped, '\t', "&#9;");
        let escaped = xml::spell_breaks(&escaped, '\r', "&#13;");
        tag.replace_range(range, &escaped);
    }
    Ok(())
}

#[inline(never)]
fn splice(out: &mut Vec<Splice>, range: Range<usize>, bytes: String) {
    out.push(Splice {
        range,
        bytes,
        start_tag: false,
    });
}

impl Control {
    fn not_listed(&self) -> Error {
        let more = if self.items.len() > 20 { ", …" } else { "" };
        let items = &self.items[..self.items.len().min(20)];
        invalid(format!(
            "choose one of the {} items, counted from 0: {}{more}",
            self.items.len(),
            items.join(", ")
        ))
    }

    fn replacement(&self, body: Body<'_>, update: &Update) -> Result<Vec<Splice>> {
        let source = self.source;
        let inline = source.parent != NodeId::BODY;
        let ns = if inline { Ns::Loext } else { Ns::Form };
        let p = body.prefixes();
        let xml = body.content();
        let mut tag = source.tag(xml).to_owned();
        let name = update
            .name
            .as_ref()
            .filter(|n| Some(*n) != self.name.as_ref());
        if let Some(name) = name {
            string_attribute(&mut tag, p, ns, if inline { "alias" } else { "name" }, name)?;
        }
        let mut display = None;
        let mut selection = None;
        let list = p.is(xml::tag_name(&tag).as_bytes(), Ns::Form, "listbox");
        let mut changed = false;
        match &update.value {
            Some(Value::Checked(checked)) if self.kind == "checkbox" => {
                if inline {
                    let state = if *checked {
                        "checked-state"
                    } else {
                        "unchecked-state"
                    };
                    let symbol = xml::attribute(&tag, p, ns, state).filter(|s| !s.is_empty());
                    if self.checked != Some(*checked)
                        || symbol.as_ref().is_some_and(|s| self.text != *s)
                    {
                        let symbol = symbol
                            .ok_or_else(|| {
                                Error::Unsupported(
                                    "set both checkbox symbols in Writer first".into(),
                                )
                            })?
                            .into_owned();
                        apply_attribute(
                            &mut tag,
                            p,
                            ns,
                            "checked",
                            Some(if *checked { "true" } else { "false" }),
                        );
                        display = Some(symbol);
                        changed = true;
                    }
                } else if self.checked != Some(*checked) {
                    apply_attribute(
                        &mut tag,
                        p,
                        ns,
                        "current-state",
                        Some(if *checked { "checked" } else { "unchecked" }),
                    );
                    changed = true;
                }
            },
            Some(Value::Checked(_)) => {
                return Err(Error::Unsupported("use checked on a check box".into()));
            },
            Some(_) if self.kind == "checkbox" => {
                return Err(Error::Unsupported(
                    "use checked to change a check box".into(),
                ));
            },
            // Writer also stores the date itself, which the text must match.
            Some(_) if matches!(self.kind, "date" | "picture") => {
                return Err(Error::Unsupported(
                    "set a date or picture control in Writer".into(),
                ));
            },
            Some(Value::Result(_)) if self.kind != "dropdown" => {
                return Err(Error::Unsupported(
                    "use result on an unbound drop-down field".into(),
                ));
            },
            Some(value) => {
                let (text, at) = match value {
                    Value::Result(i) => (
                        self.items.get(*i).ok_or_else(|| self.not_listed())?,
                        Some(*i),
                    ),
                    Value::Text(s) => (s, None),
                    Value::Checked(_) => return Err(invalid("expected a text or selection value")),
                };
                xml::check_text(text, "control text")?;
                if list && self.options.len() != self.items.len() {
                    return Err(Error::Unsupported(
                        "choose a single list of options in Writer first".into(),
                    ));
                }
                changed = &self.text != text || at.is_some() && at != self.result;
                if changed {
                    if list || inline && self.kind == "dropdown" {
                        let mut matches = self.items.iter().enumerate().filter(|(_, s)| *s == text);
                        let selected = at
                            .or_else(|| matches.next().map(|(i, _)| i))
                            .ok_or_else(|| self.not_listed())?;
                        if at.is_none() && matches.next().is_some() {
                            return Err(invalid("duplicate drop-down labels are ambiguous"));
                        }
                        if list {
                            selection = Some(selected);
                        }
                    }
                    if inline {
                        display = Some(text.clone());
                    } else if !list {
                        string_attribute(&mut tag, p, ns, "current-value", text)?;
                    }
                }
            },
            None => {},
        }
        // An explicit value can have the same spelling as the prompt.
        let fill = self.placeholder && update.value.is_some();
        if !changed && !fill && name.is_none() {
            return Ok(Vec::new());
        }
        if (changed || fill)
            && (!self.editable
                || matches!(
                    self.lock.as_deref(),
                    Some("contentLocked" | "sdtContentLocked")
                ))
        {
            return Err(Error::Unsupported(
                "this control is locked, read-only or bound, allows several choices or holds \
                 rich content; edit it in Writer"
                    .into(),
            ));
        }
        if body.has_rebound_prefixes() {
            return Err(Error::Unsupported(
                "save the control with consistent namespace prefixes in Writer".into(),
            ));
        }
        let mut splices = Vec::new();
        if fill {
            apply_attribute(&mut tag, p, ns, "showing-place-holder", Some("false"));
        }
        if let Some(text) = display {
            let mut bytes = String::new();
            for (i, part) in text.split('\r').enumerate() {
                if i > 0 {
                    bytes.push_str("&#13;");
                }
                xml::encode_text(&mut bytes, p, part);
            }
            let mut range = self.display.clone();
            if tag.ends_with("/>") {
                // Expand only the closing delimiter. This keeps the original
                // attribute spelling even when the same set changes the alias.
                let end = source.end as usize;
                splice(&mut splices, end - 2..end - 1, ">".into());
                range = end - 1..end;
                splice(&mut splices, end..end, end_tag(&tag));
            }
            // Keep the enclosing run when text precedes a whitespace element.
            if !bytes.starts_with('<')
                && let Some(at) = bytes.find('<')
            {
                if range.is_empty() {
                    let prefix = p.prefix(Ns::Text);
                    bytes = format!("<{prefix}:span>{bytes}</{prefix}:span>");
                } else {
                    let markup = bytes.split_off(at);
                    splice(&mut splices, range.start..range.start, bytes);
                    bytes = markup;
                }
            }
            splice(&mut splices, range, bytes);
        }
        if tag != source.tag(xml) {
            tag_edits(
                &mut splices,
                xml,
                source.start as usize..source.open_end as usize,
                &tag,
            );
        }
        if let Some(at) = selection {
            for (i, range) in self.options.iter().enumerate() {
                if i != at && Some(i) != self.result {
                    continue;
                }
                let mut option = xml[range.clone()].to_owned();
                apply_attribute(
                    &mut option,
                    p,
                    ns,
                    "current-selected",
                    Some(if i == at { "true" } else { "false" }),
                );
                tag_edits(&mut splices, xml, range.clone(), &option);
            }
        }
        Ok(splices)
    }
}

// apply_attribute replaces values in place and appends new attributes before
// the close. Retain the source spelling of every other byte, including spaces
// a compact authored start tag would have to normalize.
fn tag_edits(out: &mut Vec<Splice>, xml: &str, range: Range<usize>, tag: &str) {
    let original = &xml[range.clone()];
    let mut after = xml::attributes(tag);
    for (key, before) in xml::attributes(original) {
        if let Some((_, value)) = after.next()
            && before != value
            && let Some((_, slot)) = xml::attribute_span(original, key)
        {
            // Include the quotes so even an all-space string is unambiguous.
            let quote = &original[slot.start - 1..slot.start];
            splice(
                out,
                range.start + slot.start - 1..range.start + slot.end + 1,
                format!("{quote}{value}{quote}"),
            );
        }
    }
    if let Some((key, _)) = after.next()
        && let Some((pair, _)) = xml::attribute_span(tag, key)
    {
        let close = if tag.ends_with("/>") { 2 } else { 1 };
        let at = range.end - close;
        splice(
            out,
            at..at,
            tag[pair.start - 1..tag.len() - close].to_owned(),
        );
    }
}

impl BodyEdits {
    pub(crate) fn edit_control(
        &mut self,
        body: Body<'_>,
        index: usize,
        update: Option<&Update>,
    ) -> Result<()> {
        let c = body
            .controls()?
            .get(index)
            .ok_or_else(|| invalid("unknown Writer control"))?;
        let range = c.source.range();
        let edits = if let Some(update) = update {
            let edits = c.replacement(body, update)?;
            if edits.is_empty() {
                return Ok(());
            }
            edits
        } else {
            if c.source.parent != NodeId::BODY && !c.editable {
                return Err(Error::Unsupported(
                    "remove the nested content from the control in Writer first".into(),
                ));
            }
            if c.referenced
                || matches!(c.lock.as_deref(), Some("sdtLocked" | "sdtContentLocked"))
                || body.has_rebound_prefixes()
            {
                return Err(Error::Unsupported(
                    "unlock the control or remove its references in Writer first".into(),
                ));
            }
            // Writer keeps the drawing of a control in a tracked deletion in
            // the deleted text, which the body index skips.
            if c.source.parent == NodeId::BODY && c.anchor.is_none() && body.drawn_elsewhere(&range)
            {
                return Err(Error::Unsupported(
                    "accept or reject the tracked deletion that holds the control first".into(),
                ));
            }
            let mut deletions = Vec::new();
            if let Some(anchor) = &c.anchor {
                splice(&mut deletions, anchor.clone(), String::new());
            }
            splice(&mut deletions, range.clone(), String::new());
            deletions
        };
        // Synthetic claim IDs occupy a separate range from fields and ruby.
        let id = NodeId(u32::MAX / 4 - self.control_edits.len() as u32);
        if update.is_none()
            && let Some(anchor) = &c.anchor
        {
            self.check_claim(body, id, anchor, Claim::Whole)?;
        }
        self.claim(body, id, range.clone(), Claim::Whole)?;
        if update.is_none()
            && let Some(anchor) = &c.anchor
        {
            self.claims.push(id.0, anchor.clone(), Claim::Whole);
        }
        self.changed_at(body, range.start);
        self.control_edits.extend(edits);
        Ok(())
    }
}
