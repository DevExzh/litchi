//! Validate against each complete control before staging any destination edits.

use super::super::{scripts::named_refusal, update::unsupported};
use super::{
    Code, Commit, Error, Props, Result, Rtf, SemanticLimits, Target, invalid, native_edit,
    publish_format,
};
use crate::format::rtf::forms::PROPS;
use crate::value::Scalar;
use litchi_rtf::edit::FormUpdate;
use litchi_rtf::raw::{FormField, FormFieldType, FormTextType};

#[derive(Default)]
struct Settings<'a> {
    keys: [Option<&'a str>; 8],
    name: Option<&'a str>,
    enabled: Option<bool>,
    text: Option<&'a str>,
    checked: Option<bool>,
    items: Option<Vec<String>>,
    result: Option<u8>,
}

impl<'a> Settings<'a> {
    fn parse(props: &'a Props<'_>) -> Result<Self> {
        if props.is_empty() {
            return Err(Error::new(
                Code::MissingProperty,
                "supply at least one form field property",
            ));
        }
        let mut s = Self::default();
        for (key, value) in props.iter() {
            let key = key.as_str();
            let canonical = if key.eq_ignore_ascii_case("value") {
                "text"
            } else {
                key
            };
            let Some((i, p)) = PROPS
                .iter()
                .enumerate()
                .find(|(_, p)| p.access.set && canonical.eq_ignore_ascii_case(p.name))
            else {
                return Err(unsupported(
                    key,
                    "use name or enabled, text on a text field, checked on a check box, or items, result or text on a drop-down",
                ));
            };
            if s.keys[i].replace(key).is_some() {
                return Err(invalid(key, "repeated form field property"));
            }
            value
                .with_coerced(p.ty, |v| {
                    match (i, v) {
                        (1, Some(Scalar::Text(_))) => s.name = value.as_text(),
                        (2, Some(Scalar::Text(_))) => s.text = value.as_text(),
                        (3, Some(Scalar::Bool(b))) => s.checked = Some(b),
                        (4, Some(Scalar::List(list))) => s.items = Some(list.to_vec()),
                        (4, Some(Scalar::Text(list))) => {
                            s.items = Some(list.split(',').map(|s| s.trim().to_owned()).collect())
                        },
                        (5, Some(Scalar::Int(n @ 0..=24))) => s.result = Some(n as u8),
                        (7, Some(Scalar::Bool(b))) => s.enabled = Some(b),
                        _ => {
                            return Err(invalid(
                                key,
                                "invalid form field value or index outside 0 to 24",
                            ));
                        },
                    }
                    if matches!(i, 1 | 2) && value.as_text().is_none() {
                        return Err(invalid(key, "use a string for this form field property"));
                    }
                    Ok(())
                })
                .map_err(|e| e.with_property_wire(key))?;
        }
        if s.result.is_some() && s.text.is_some() {
            return Err(invalid(
                "result",
                "select a drop-down by text or by result, not both",
            ));
        }
        Ok(s)
    }

    fn plan(
        &self,
        f: &FormField<'_>,
        current: Option<&str>,
        multiple: bool,
    ) -> Result<FormUpdate<'_>> {
        let mut change = FormUpdate {
            name: self.name,
            enabled: self.enabled,
            ..Default::default()
        };
        if let (Some(key), Some(name)) = (self.keys[1], self.name) {
            if multiple {
                return Err(invalid(key, "rename one form field at a time"));
            }
            if f.name.as_deref() != Some(name) {
                if name.is_empty()
                    || name.starts_with('_')
                    || name.chars().count() > 40
                    || !name
                        .chars()
                        .all(|c| c.is_alphanumeric() || matches!(c, '_' | '-' | '.'))
                {
                    return Err(invalid(
                        key,
                        "use a bookmark name with letters, digits, dots, hyphens or underscores",
                    ));
                }
                if name.encode_utf16().count() > 20 {
                    return Err(unsupported(
                        key,
                        "Word truncates RTF form field names. Use up to 20 characters",
                    ));
                }
            }
        }
        for (i, kind) in [
            (3, FormFieldType::CheckBox),
            (4, FormFieldType::DropDown),
            (5, FormFieldType::DropDown),
        ] {
            if let Some(key) = self.keys[i]
                && f.field_type != kind
            {
                return Err(unsupported(
                    key,
                    "use checked on a check box and items or result on a drop-down",
                ));
            }
        }
        match f.field_type {
            FormFieldType::Text => {
                if let (Some(key), Some(text)) = (self.keys[2], self.text)
                    && Some(text) != current
                {
                    if text.chars().any(char::is_control)
                        || text.len() > 65536
                        || f.max_length
                            .is_some_and(|n| n > 0 && text.encode_utf16().count() > usize::from(n))
                    {
                        return Err(unsupported(
                            key,
                            "use one line of text within the field's length limit",
                        ));
                    }
                    if f.text_type.is_some_and(|t| t != FormTextType::Regular) {
                        return Err(unsupported(
                            key,
                            "change formatted or calculated form values in Word",
                        ));
                    }
                    change.text = Some(text);
                }
            },
            FormFieldType::CheckBox => {
                if let Some(key) = self.keys[2] {
                    return Err(unsupported(key, "use checked to change a check box"));
                }
                change.result = self.checked.map(u8::from);
            },
            FormFieldType::DropDown
                if self.items.is_some() || self.result.is_some() || self.text.is_some() =>
            {
                if let (Some(key), Some(items)) = (self.keys[4], self.items.as_deref())
                    && items != f.list_entries
                {
                    if !(1..=25).contains(&items.len())
                        || items
                            .iter()
                            .any(|s| s.is_empty() || s.chars().any(char::is_control))
                    {
                        return Err(invalid(key, "supply 1 to 25 nonempty single-line choices"));
                    }
                    if items.iter().any(|s| s.encode_utf16().count() > 255) {
                        return Err(unsupported(
                            key,
                            "Word truncates RTF drop-down labels. Use up to 255 characters per label",
                        ));
                    }
                    if f.default_result
                        .is_some_and(|n| n != 25 && n as usize >= items.len())
                    {
                        return Err(unsupported(
                            key,
                            "keep the default choice in range or change the default in Word",
                        ));
                    }
                    change.items = Some(items);
                }
                let count = change.items.map_or(f.list_entries.len(), <[String]>::len);
                let selected = if let Some(text) = self.text {
                    let matches = |&i: &usize| {
                        change
                            .items
                            .map_or_else(|| f.list_entries[i] == text, |items| items[i] == text)
                    };
                    if let Some(i) = f.effective_result()
                        && usize::from(i) < count
                        && matches(&usize::from(i))
                    {
                        Some(i)
                    } else {
                        (0..count).find(matches).map(|i| i as u8)
                    }
                } else {
                    self.result.or_else(|| f.effective_result())
                };
                let Some(selected) = selected.filter(|&i| usize::from(i) < count) else {
                    return Err(invalid(
                        self.keys[2].or(self.keys[5]).unwrap_or("items"),
                        "select an existing drop-down entry by text or zero-based result",
                    ));
                };
                change.result = Some(selected);
            },
            FormFieldType::DropDown => {},
        }
        Ok(change)
    }
}

pub(super) fn edit(
    file: &Rtf,
    targets: &[Target],
    props: Option<&Props<'_>>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let settings = props.map(Settings::parse).transpose()?;
    let mut changes = Vec::with_capacity(targets.len());
    for target in targets {
        let Target::FormField(i) = *target else {
            return Err(Error::new(Code::UnsupportedType, "select only form fields"));
        };
        let form = file
            .document()
            .form_fields()
            .get(i)
            .ok_or_else(|| Error::new(Code::PathNotFound, "missing RTF form field"))?;
        let patch = settings
            .as_ref()
            .map(|s| s.plan(form, file.package().form_result(i), targets.len() > 1))
            .transpose()?;
        if let (Some(s), Some(p)) = (&settings, patch) {
            if file.document().protection().is_protected() {
                for (key, changed) in [
                    (
                        s.keys[1],
                        p.name.is_some_and(|n| Some(n) != form.name.as_deref()),
                    ),
                    (
                        s.keys[4],
                        p.items.is_some_and(|items| items != form.list_entries),
                    ),
                    (s.keys[7], p.enabled.is_some_and(|on| on != form.enabled())),
                ] {
                    if let Some(key) = key
                        && changed
                    {
                        return Err(unsupported(
                            key,
                            "stop document protection in Word before changing form settings",
                        ));
                    }
                }
            }
            if !file.package().form_fillable(i, p.enabled)
                && (p
                    .text
                    .is_some_and(|t| Some(t) != file.package().form_result(i))
                    || p.result.is_some_and(|r| Some(r) != form.effective_result()))
                && let Some(key) = s.keys[2].or(s.keys[3]).or(s.keys[5])
            {
                return Err(unsupported(
                    key,
                    "enable the field or edit its locked or nested result in Word",
                ));
            }
        }
        changes.push((i, patch));
    }
    let key = settings
        .as_ref()
        .and_then(|s| s.keys.iter().copied().flatten().next());
    let native = native_edit(file, limits)?
        .commit_forms(&changes)
        .map_err(|e| named_refusal(key, e.into()))?;
    publish_format(file, native, limits)
}
