//! Legacy Word form fields (ECMA-376 Part 1 §17.16.17).

use super::{
    Edit, ElementPath, Error, Fields, Markup, Position, ReaderOrigin, Result, attribute,
    check_text, escape, instruction_run, is_wordprocessing_namespace, marker_run, on, qualifier,
    scan_fields, text_run, with_attribute,
};
use crate::LegacyFormKind as Kind;
use quick_xml::{NsReader, events::Event};
use std::ops::Range;

/// Why a legacy form field edit was refused.
#[derive(Debug, Clone, Copy, PartialEq, Eq, thiserror::Error)]
#[non_exhaustive]
pub enum FormRefusal {
    /// An incompatible property or an invalid value.
    #[error("{0}")]
    InvalidValue(&'static str),
    /// The text would exceed the field's character limit.
    #[error("text exceeds maxLength of {0} characters")]
    MaxLength(usize),
    /// Another form field or bookmark owns the requested name.
    #[error("the name is already used by a form field or bookmark")]
    DuplicateName,
    /// Editing the field would also change unrelated content.
    #[error("the field spans paragraphs, shares a marker run or contains complex content")]
    Complex,
}

impl FormRefusal {
    fn new_field(self) -> Error {
        Error::FormField {
            index: None,
            reason: self,
        }
    }
}

type FormResult<T> = std::result::Result<T, FormRefusal>;

/// A complex field with form properties on its begin marker.
#[derive(Clone, Debug)]
#[non_exhaustive]
pub struct FormField {
    /// The control in the form data.
    pub kind: Kind,
    /// Bookmark name, if supplied.
    pub name: Option<String>,
    /// Whether the control accepts input.
    pub enabled: bool,
    /// Default text, checkbox state or zero-based list index.
    pub default: Option<String>,
    /// Effective checkbox state.
    pub checked: Option<bool>,
    /// Dropdown entries in document order.
    pub items: Vec<String>,
    /// Effective zero-based dropdown selection.
    pub result: Option<usize>,
    /// Cached display text.
    pub text: String,
    max_length: Option<usize>,
    numeric: bool,
    pub(super) field: usize,
    pub(super) proof: Vec<Range<usize>>,
    name_tag: Range<usize>,
    pub(super) control: Range<usize>,
    state: Range<usize>,
}

/// Properties to set on a form field. Omitted properties retain their values.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct FormChange {
    /// New field type. Changing it resets the old control's properties.
    pub kind: Option<Kind>,
    /// Name shared with the wrapping bookmark.
    pub name: Option<String>,
    /// Text input value, or dropdown item name or index.
    pub text: Option<String>,
    /// Current checkbox state.
    pub checked: Option<bool>,
    /// Entries for a new dropdown.
    pub items: Option<Vec<String>>,
    /// Zero-based dropdown selection.
    pub result: Option<usize>,
}

impl super::super::Snapshot {
    /// Read legacy form fields in main-story order.
    ///
    /// # Errors
    /// Returns an error for malformed XML or managed storage.
    pub fn form_fields(&self) -> Result<Vec<FormField>> {
        let mut index = scan_fields(self.shared_xml()?, true)?;
        for form in &mut index.forms {
            form.text = std::mem::take(&mut index.fields[form.field].result);
        }
        Ok(index.forms)
    }
}

impl FormField {
    fn validate_text(&self, value: &str) -> FormResult<()> {
        // ECMA-376-1:2016 §17.16.26 limits characters before formatting.
        // Treat zero as unbounded. Word interprets dates using the user's locale.
        if let Some(max) = self.max_length
            && value.chars().count() > max
        {
            return Err(FormRefusal::MaxLength(max));
        }
        if self.numeric && !value.is_empty() && !is_form_number(value) {
            return Err(FormRefusal::InvalidValue("text must be a finite number"));
        }
        Ok(())
    }

    pub(super) fn matches(&self, fields: &[super::Field]) -> bool {
        let field = &fields[self.field];
        matches!(&field.markup, Markup::Complex {stage,..} if stage.end().is_some())
            && field
                .instruction
                .split_whitespace()
                .next()
                .is_some_and(|word| word.eq_ignore_ascii_case(code(self.kind)))
    }

    // A fork of the namespace-aware reader at a begin marker keeps
    // the exact offsets for edits without retaining markup for ordinary runs.
    pub(super) fn read(mut reader: NsReader<&[u8]>, field: usize, xml: &[u8]) -> Option<Self> {
        // ffData is a direct child of fldChar (ECMA-376 Part 1 §17.16.18).
        loop {
            let event = reader.read_event().ok()?;
            let (ns, event) = reader.resolver().resolve_event(event);
            match event {
                Event::Start(tag)
                    if is_wordprocessing_namespace(&ns)
                        && tag.local_name().as_ref() == b"ffData" =>
                {
                    break;
                },
                Event::Comment(_) | Event::Text(_) => {},
                _ => return None,
            }
        }
        let origin = ReaderOrigin::of(xml);
        let at = origin.offset(reader.buffer_position())?;
        let mut form = Self {
            field,
            proof: Vec::new(),
            kind: Kind::Text,
            name: None,
            enabled: true,
            default: None,
            checked: None,
            items: Vec::new(),
            result: None,
            text: String::new(),
            max_length: None,
            numeric: false,
            name_tag: at..at,
            control: 0..0,
            state: 0..0,
        };
        let mut depth = 0usize;
        let mut inside = false;
        loop {
            let start = origin.offset(reader.buffer_position())?;
            let event = reader.read_event().ok()?;
            let end = origin.offset(reader.buffer_position())?;
            let empty = matches!(event, Event::Empty(_));
            let (ns, event) = reader.resolver().resolve_event(event);
            match event {
                Event::Start(tag) | Event::Empty(tag) => {
                    depth += 1;
                    if depth > super::MAX_DOCUMENT_DEPTH {
                        return None;
                    }
                    if is_wordprocessing_namespace(&ns) && (depth == 1 || depth == 2 && inside) {
                        let val = attribute(&reader, &tag, b"val").ok()?;
                        let flag = val.is_none() || on(val.as_deref());
                        match (depth, tag.local_name().as_ref()) {
                            (1, b"name") => {
                                form.name = val;
                                form.name_tag = start..end;
                            },
                            (1, b"enabled") => form.enabled = flag,
                            (1, local @ (b"textInput" | b"checkBox" | b"ddList")) => {
                                if !form.control.is_empty() {
                                    return None;
                                }
                                form.kind = match local {
                                    b"checkBox" => Kind::CheckBox,
                                    b"ddList" => Kind::DropDown,
                                    _ => Kind::Text,
                                };
                                form.control = start..end;
                                form.state = end..end;
                                inside = !empty;
                            },
                            (2, b"maxLength") if form.kind == Kind::Text => {
                                form.max_length =
                                    val.and_then(|v| v.trim().parse().ok()).filter(|&n| n != 0);
                            },
                            (2, b"type") if form.kind == Kind::Text => {
                                form.numeric = val.as_deref() == Some("number")
                            },
                            (2, b"default") => {
                                form.default = if form.kind == Kind::CheckBox {
                                    Some(flag.to_string())
                                } else {
                                    val
                                }
                            },
                            (2, b"checked") if form.kind == Kind::CheckBox => {
                                form.checked = Some(flag);
                                form.state = start..end;
                            },
                            (2, b"listEntry") if form.kind == Kind::DropDown => {
                                form.items.push(val.unwrap_or_default())
                            },
                            (2, b"result") if form.kind == Kind::DropDown => {
                                form.result = val.and_then(|s| s.parse().ok());
                                form.state = start..end;
                            },
                            _ => {},
                        }
                    }
                    if empty {
                        depth -= 1;
                    }
                },
                Event::End(_) if depth == 0 => break,
                Event::End(tag) => {
                    if inside
                        && depth == 2
                        && !form.state.is_empty()
                        && matches!(tag.local_name().as_ref(), b"checked" | b"result")
                        && is_wordprocessing_namespace(&ns)
                    {
                        form.state.end = end;
                    }
                    if inside && depth == 1 {
                        form.control.end = end;
                        if form.kind == Kind::CheckBox && form.state.is_empty() {
                            form.state = start..start;
                        }
                        inside = false;
                    }
                    depth -= 1;
                },
                Event::Eof => return None,
                _ => {},
            }
        }
        // ECMA-376 Part 1 §§17.16.8 and 17.16.28. An absent current
        // value (or an invalid list index) falls back to the default.
        if form.kind == Kind::CheckBox {
            form.checked.get_or_insert(on(form.default.as_deref()));
        } else if form.kind == Kind::DropDown {
            let default = form.default.as_deref().and_then(|v| v.parse().ok());
            form.result = [form.result, default, Some(0)]
                .into_iter()
                .flatten()
                .find(|&i| i < form.items.len());
        }
        (!form.control.is_empty()).then_some(form)
    }
}

// Unicode 17.0 General_Category=Sc (DerivedGeneralCategory.txt).
fn currency_symbol(c: char) -> bool {
    matches!(u32::from(c),
        0x24 | 0xa2..=0xa5 | 0x58f | 0x60b | 0x7fe..=0x7ff | 0x9f2..=0x9f3 |
        0x9fb | 0xaf1 | 0xbf9 | 0xe3f | 0x17db | 0x20a0..=0x20c1 | 0xa838 |
        0xfdfc | 0xfe69 | 0xff04 | 0xffe0..=0xffe1 | 0xffe5..=0xffe6 |
        0x11fdd..=0x11fe0 | 0x1e2ff | 0x1ecb0
    )
}

// Validate a display value without changing the spelling written to the run.
// Either dot or comma can group digits. Keep the last as a possible decimal
// point, since the numeric magnitude is never used to format the result.
fn is_form_number(text: &str) -> bool {
    let text = text.trim();
    if let Ok(value) = text.parse::<f64>() {
        return value.is_finite();
    }
    let decimal = text.rfind(['.', ',']);
    let mut digits = String::with_capacity(text.len());
    for (index, c) in text.char_indices() {
        match c {
            '.' | ',' if Some(index) == decimal => digits.push('.'),
            '.' | ',' | '\'' | '’' | ' ' | '\u{a0}' | '\u{202f}' | '\u{2009}' => {},
            _ if currency_symbol(c) => {},
            _ => digits.push(c),
        }
    }
    let (number, percent) = digits
        .strip_suffix('%')
        .map_or((digits.as_str(), false), |n| (n, true));
    let mut number = number
        .strip_prefix('(')
        .and_then(|s| s.strip_suffix(')'))
        .unwrap_or(number);
    if !percent {
        number = number.strip_suffix('%').unwrap_or(number);
    }
    number.parse::<f64>().is_ok_and(f64::is_finite)
}

fn invalid() -> FormRefusal {
    FormRefusal::InvalidValue("the value is incompatible with this form field")
}

fn code(kind: Kind) -> &'static str {
    match kind {
        Kind::Text => "FORMTEXT",
        Kind::CheckBox => "FORMCHECKBOX",
        Kind::DropDown => "FORMDROPDOWN",
    }
}

fn value_tag(prefix: &str, tag: &str, value: &str) -> String {
    let mut out = format!("<{prefix}{tag} {prefix}val=\"");
    escape(&mut out, value);
    out.push_str("\"/>");
    out
}

impl FormChange {
    // Return the control markup (or just its changed state) and cached result.
    fn render(&self, p: &str, kind: Kind, old: Option<&FormField>) -> FormResult<(String, String)> {
        let text = self.text.as_deref();
        if self.checked.is_some() && kind != Kind::CheckBox
            || (self.items.is_some() || self.result.is_some()) && kind != Kind::DropDown
        {
            return Err(invalid());
        }
        match kind {
            Kind::Text => {
                let value = text.unwrap_or_default();
                if let Some(form) = old {
                    form.validate_text(value)?;
                }
                check_text(value).map_err(|_| invalid())?;
                Ok((format!("<{p}textInput/>"), value.to_owned()))
            },
            Kind::CheckBox => {
                if text.is_some() {
                    return Err(invalid());
                }
                let checked = self.checked.unwrap_or_default();
                let val = if checked { "1" } else { "0" };
                let mut tag = value_tag(p, "checked", val);
                if old.is_none() {
                    tag = format!(
                        "<{p}checkBox><{p}sizeAuto/>{}{tag}</{p}checkBox>",
                        value_tag(p, "default", val)
                    );
                }
                // Word draws the box from ffData (ECMA-376 Part 1 §17.16.7).
                // A cached glyph would render a second box.
                Ok((tag, String::new()))
            },
            Kind::DropDown => {
                let items = self
                    .items
                    .as_deref()
                    .or_else(|| old.map(|f| f.items.as_slice()))
                    .unwrap_or_default();
                // Word legacy dropdowns use at most 25 entries ([MS-DOC] 2.9.78).
                if old.is_none()
                    && (!(1..=25).contains(&items.len())
                        || items.iter().any(|s| s.trim().is_empty()))
                {
                    return Err(FormRefusal::InvalidValue(
                        "a dropdown needs 1 to 25 nonempty entries",
                    ));
                }
                let selection = match (text, self.result) {
                    (Some(_), Some(_)) => return Err(invalid()),
                    (Some(t), None) => items
                        .iter()
                        .position(|item| item.eq_ignore_ascii_case(t))
                        .or_else(|| t.parse().ok())
                        .ok_or_else(invalid)?,
                    (None, i) => i.unwrap_or(0),
                };
                let visible = items
                    .get(selection)
                    .ok_or(FormRefusal::InvalidValue(
                        "the selection is outside the dropdown entries",
                    ))?
                    .clone();
                let mut tag = value_tag(p, "result", &selection.to_string());
                if old.is_none() {
                    tag = format!("<{p}ddList>{tag}");
                    for item in items {
                        check_text(item).map_err(|_| invalid())?;
                        if item.contains(['\n', '\t']) {
                            return Err(invalid());
                        }
                        tag.push_str(&value_tag(p, "listEntry", item));
                    }
                    tag.push_str(&format!("</{p}ddList>"));
                }
                Ok((tag, visible))
            },
        }
    }
}

impl Edit {
    pub(crate) fn change_form_fields(
        &mut self,
        ordinals: &[usize],
        change: Option<&FormChange>,
    ) -> Result<()> {
        if ordinals.len() > 1 && change.is_some_and(|c| c.name.is_some()) {
            return Err(Error::FormField {
                index: ordinals.first().copied(),
                reason: FormRefusal::DuplicateName,
            });
        }
        let fields = scan_fields(self.projected.shared_xml()?, true)?;
        let mut splices = Vec::new();
        let mut updates = Vec::new();
        for &index in ordinals {
            if let Some((field, text)) =
                fields
                    .edit_form(index, change, &mut splices)
                    .map_err(|reason| Error::FormField {
                        index: Some(index),
                        reason,
                    })?
            {
                updates.push(super::Update::Text { field, text });
            }
        }
        if change.is_none() && !fields.form_links.is_empty() {
            fields.remove_empty_links(&mut splices);
        }
        self.apply_field_updates(&fields, &updates, splices)
            .map_err(|error| match error {
                Error::Refused { position, .. } => Error::FormField {
                    index: fields
                        .forms
                        .iter()
                        .position(|f| f.field == position)
                        .or_else(|| ordinals.first().copied()),
                    reason: FormRefusal::Complex,
                },
                other => other,
            })?;
        Ok(())
    }

    pub(crate) fn insert_form_field_at(
        &mut self,
        paragraph: &ElementPath,
        at: Option<Position>,
        change: &FormChange,
    ) -> Result<String> {
        let index = scan_fields(self.projected.shared_xml()?, true)?;
        let id = index
            .bookmarks
            .iter()
            .filter_map(super::Bookmark::id)
            .max()
            .unwrap_or(0)
            .checked_add(1)
            .ok_or_else(|| invalid().new_field())?;
        let name = if let Some(name) = &change.name {
            index.validate_name(name).map_err(FormRefusal::new_field)?;
            name.clone()
        } else {
            let taken: std::collections::HashSet<_> = index
                .bookmarks
                .iter()
                .map(super::Bookmark::name)
                .chain(index.forms.iter().filter_map(|f| f.name.as_deref()))
                .collect();
            (id..=i64::MAX)
                .map(|n| format!("ff_{n}"))
                .find(|s| !taken.contains(s.as_str()))
                .ok_or_else(|| invalid().new_field())?
        };
        let kind = change.kind.unwrap_or(Kind::Text);
        self.insert_run_markup_at(paragraph, at, |prefix| {
            let p = qualifier(prefix);
            let (control, visible) = change
                .render(&p, kind, None)
                .map_err(FormRefusal::new_field)?;
            let mut out = format!(r#"<{p}bookmarkStart {p}id="{id}" {p}name="{name}"/>"#);
            out.push_str(&format!(
                r#"<{p}r><{p}fldChar {p}fldCharType="begin"><{p}ffData>"#
            ));
            out.push_str(&value_tag(&p, "name", &name));
            out.push_str(&format!(
                "<{p}enabled/>{control}</{p}ffData></{p}fldChar></{p}r>"
            ));
            out.push_str(&instruction_run(&p, &format!(" {} ", code(kind))));
            out.push_str(&marker_run(&p, "separate", false));
            if !visible.is_empty() {
                out.push_str(&text_run(&p, &[], &visible));
            }
            out.push_str(&marker_run(&p, "end", false));
            out.push_str(&format!("<{p}bookmarkEnd {p}id=\"{id}\"/>"));
            Ok(out.into_bytes())
        })?;
        Ok(name)
    }
}

impl Fields {
    fn validate_name(&self, name: &str) -> FormResult<()> {
        if name.is_empty()
            || name.chars().count() > 40
            || name.starts_with('_')
            || !name
                .chars()
                .all(|c| c.is_alphanumeric() || matches!(c, '_' | '-' | '.'))
        {
            return Err(FormRefusal::InvalidValue(
                "the bookmark name must have 1 to 40 letters, digits, dots, hyphens or underscores and cannot start with an underscore",
            ));
        }
        if self.forms.iter().any(|f| f.name.as_deref() == Some(name))
            || self.bookmarks.iter().any(|b| b.name == name)
        {
            return Err(FormRefusal::DuplicateName);
        }
        Ok(())
    }

    fn edit_form(
        &self,
        index: usize,
        change: Option<&FormChange>,
        splices: &mut Vec<(usize, usize, Vec<u8>)>,
    ) -> FormResult<Option<(usize, String)>> {
        let unsupported = || FormRefusal::Complex;
        let form = self.forms.get(index).ok_or_else(unsupported)?;
        let field = &self.fields[form.field];
        let Markup::Complex { begin, stage } = &field.markup else {
            return Err(unsupported());
        };
        let end = stage.end().ok_or_else(unsupported)?;
        let next = stage.separate().unwrap_or(end);
        if begin.parent != end.parent
            || next.parent != end.parent
            || begin.run.end > next.run.start
            || stage.separate().is_some_and(|s| s.run.end > end.run.start)
            || self
                .fields
                .get(form.field + 1)
                .is_some_and(|f| f.parent == Some(form.field))
            || field.begin_paragraph != field.end_paragraph
            || field.nested_paragraph
        {
            return Err(unsupported());
        }
        let p = &self.paragraphs[field.begin_paragraph].prefix;
        // Word puts the bookmark after the begin run. Other producers
        // wrap the entire sequence. Never take a wider enclosing bookmark.
        let blank = |a, b| {
            self.xml
                .get(a..b)
                .is_some_and(|s| s.iter().all(u8::is_ascii_whitespace))
        };
        let bookmark = self.bookmarks.iter().find(|b| {
            b.empty
                && Some(&b.name) == form.name.as_ref()
                && (blank(b.tag.end, begin.run.start) || blank(begin.run.end, b.tag.start))
                && b.end.as_ref().is_some_and(|e| blank(end.run.end, e.start))
        });
        let start = bookmark.map_or(begin.run.end, |b| b.tag.end.max(begin.run.end));
        let mut put =
            |range: &Range<usize>, bytes: Vec<u8>| splices.push((range.start, range.end, bytes));
        let region = next.run.end..end.run.start;
        let Some(change) = change else {
            let kept = if self.text_region(form.field).is_ok() {
                Vec::new()
            } else {
                self.marked_result(form, region, None, p)?
            };
            // Only remove dedicated marker and instruction runs. A run
            // sharing text with a marker must survive untouched.
            for range in [begin.run.clone(), start..next.run.end, end.run.clone()] {
                if !only_codes(self.xml.get(range).ok_or_else(unsupported)?) {
                    return Err(unsupported());
                }
            }
            let first = bookmark.map_or(begin.run.start, |b| begin.run.start.min(b.tag.start));
            let last = bookmark
                .and_then(|b| b.end.as_ref())
                .map_or(end.run.end, |r| r.end);
            put(&(first..last), kept);
            return Ok(None);
        };
        if let Some(name) = &change.name
            && Some(name) != form.name.as_ref()
        {
            self.validate_name(name)?;
            if let Some(b) = bookmark {
                put(
                    &b.tag,
                    with_attribute(&self.xml[b.tag.clone()], b"name", name)
                        .ok_or_else(unsupported)?,
                );
            }
            let tag = &form.name_tag;
            put(
                tag,
                if tag.is_empty() {
                    value_tag(p, "name", name).into_bytes()
                } else {
                    with_attribute(&self.xml[tag.clone()], b"val", name).ok_or_else(unsupported)?
                },
            );
        }
        let kind = change.kind.unwrap_or(form.kind);
        let replace = kind != form.kind || change.items.is_some();
        // A stored result can include arbitrary formatting from w:format
        // (ECMA-376-1:2016 §17.16.20). Replaying it leaves the runs intact.
        if !replace
            && change.checked.is_none()
            && change.result.is_none()
            && change
                .text
                .as_deref()
                .is_none_or(|value| kind == Kind::Text && value == field.result())
        {
            return Ok(None);
        }
        if kind != form.kind {
            let instruction = start..next.run.start;
            if !only_codes(self.xml.get(instruction.clone()).ok_or_else(unsupported)?) {
                return Err(unsupported());
            }
            put(
                &instruction,
                instruction_run(p, &format!(" {} ", code(kind))).into_bytes(),
            );
        }
        let (markup, text) = change.render(p, kind, (!replace).then_some(form))?;
        if replace {
            put(&form.control, markup.into_bytes());
        } else if kind == Kind::CheckBox && self.xml[form.control.clone()].ends_with(b"/>") {
            put(
                &form.control,
                format!("<{p}checkBox><{p}sizeAuto/>{markup}</{p}checkBox>").into_bytes(),
            );
        } else if kind != Kind::Text {
            put(&form.state, markup.into_bytes());
        }
        // Some producers cache a box as plain text. Synchronize only that
        // existing glyph, leaving native empty results and other content alone.
        if kind == Kind::CheckBox && !replace {
            let glyph = match (field.result(), change.checked) {
                ("☐", Some(true)) => "☒",
                ("☒" | "☑", Some(false)) => "☐",
                _ => return Ok(None),
            };
            return Ok(self
                .accepts_text(form.field)
                .then(|| (form.field, glyph.to_owned())));
        }
        if stage.separate().is_some() && !self.accepts_text(form.field) {
            put(
                &region,
                self.marked_result(form, region.clone(), Some(&text), p)?,
            );
            return Ok(None);
        }
        Ok(Some((form.field, text)))
    }

    // Only proofing markers and complete Word cursor bookmarks may be
    // ignored by the plain-run check. Keep their exact bytes on both edits.
    fn marked_result(
        &self,
        form: &FormField,
        region: Range<usize>,
        text: Option<&str>,
        prefix: &str,
    ) -> FormResult<Vec<u8>> {
        let mut marks = form.proof.clone();
        for b in &self.bookmarks {
            if b.empty
                && b.name == "_GoBack"
                && region.contains(&b.tag.start)
                && let Some(end) = &b.end
                && end.end <= region.end
            {
                marks.extend([b.tag.clone(), end.clone()]);
            }
        }
        if marks.is_empty() {
            return Err(FormRefusal::Complex);
        }
        marks.sort_unstable_by_key(|m| m.start);
        let source = &self.xml[region.clone()];
        let mut plain = source.to_vec();
        // Blanking the markers keeps every text slot at its original offset.
        for m in &marks {
            if m.start < region.start || m.end > region.end {
                return Err(FormRefusal::Complex);
            }
            plain[m.start - region.start..m.end - region.start].fill(b' ');
        }
        if plain.iter().all(u8::is_ascii_whitespace) {
            let mut out = source.to_vec();
            if let Some(t) = text {
                out.extend_from_slice(text_run(prefix, &[], t).as_bytes());
            }
            return Ok(out);
        }
        let (mut wrapper, head, tail, owner) =
            super::scan_run_region(&plain).map_err(|_| FormRefusal::Complex)?;
        let Some(value) = text else {
            return Ok(marks
                .into_iter()
                .flat_map(|m| self.xml[m].iter().copied())
                .collect());
        };
        wrapper[head..head + source.len()].copy_from_slice(source);
        let rewritten = super::super::rewrite_text_owner(&wrapper, &owner, value)
            .map_err(|_| FormRefusal::Complex)?;
        Ok(rewritten[head..rewritten.len() - tail].to_vec())
    }

    // The selected fields can share a hyperlink. Drop the wrapper only
    // when the removals together cover every non-whitespace child.
    fn remove_empty_links(&self, splices: &mut [(usize, usize, Vec<u8>)]) {
        splices.sort_unstable_by_key(|s| s.0);
        for (link, close) in &self.form_links {
            let first = splices.partition_point(|s| s.0 < link.start);
            let last = splices.partition_point(|s| s.0 < *close);
            if first == last {
                continue;
            }
            let mut reader = quick_xml::Reader::from_reader(&self.xml[link.clone()]);
            if !matches!(reader.read_event(), Ok(Event::Start(_))) {
                continue;
            }
            let Some(offset) = ReaderOrigin::NONE.offset(reader.buffer_position()) else {
                continue;
            };
            let mut at = link.start + offset;
            let blank = |a, b| {
                self.xml
                    .get(a..b)
                    .is_some_and(|s| s.iter().all(u8::is_ascii_whitespace))
            };
            if splices[first..last].iter().all(|(start, end, _)| {
                let empty = blank(at, *start);
                at = *end;
                empty
            }) && blank(at, *close)
            {
                splices[first].0 = link.start;
                splices[last - 1].1 = link.end;
            }
        }
    }
}

fn only_codes(bytes: &[u8]) -> bool {
    let mut reader = quick_xml::Reader::from_reader(bytes);
    loop {
        match reader.read_event() {
            Ok(Event::Start(e) | Event::Empty(e))
                if !matches!(
                    e.local_name().as_ref(),
                    b"r" | b"rPr" | b"fldChar" | b"instrText" | b"ffData"
                ) =>
            {
                return false;
            },
            Ok(Event::Start(e)) if matches!(e.local_name().as_ref(), b"rPr" | b"ffData") => {
                if reader.read_to_end(e.name()).is_err() {
                    return false;
                }
            },
            Ok(Event::Eof) => return true,
            Err(_) => return false,
            _ => {},
        }
    }
}

#[cfg(test)]
mod tests;
