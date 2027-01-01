//! Legacy controls are addressed independently of ordinary field instructions.
use super::Rtf;
use crate::format::forms::Form;
use crate::node::{Value, spec::PropSpec};
use crate::registry::{Access, Constraint, Entry, PropAlias};
use crate::value::ValueType;
use litchi_rtf::raw::{FormField, FormFieldType};
use std::borrow::Cow;

const fn writable(name: &'static str, ty: ValueType) -> PropSpec {
    Entry {
        access: Access::Set(()),
        ..Entry::read(PropSpec::new(name, ty))
    }
    .readable()
}

pub(super) static PROPS: &[PropSpec] = &[
    PropSpec::new("type", ValueType::Text),
    writable("name", ValueType::Text),
    writable("text", ValueType::Text),
    writable("checked", ValueType::Bool),
    writable("items", ValueType::List),
    Entry {
        access: Access::Set(()),
        constraint: Constraint::Int { min: 0, max: 24 },
        ..Entry::read(PropSpec::new("result", ValueType::Int))
    }
    .readable(),
    PropSpec::new("default", ValueType::Text),
    writable("enabled", ValueType::Bool),
    PropSpec::new("hasFormFieldData", ValueType::Bool),
];
pub(crate) static ALIASES: &[PropAlias] = &[PropAlias {
    name: "text",
    alias: "value",
}];

fn kind(form: &FormField<'_>) -> &'static str {
    match form.field_type {
        FormFieldType::Text => "text",
        FormFieldType::CheckBox => "checkbox",
        FormFieldType::DropDown => "dropdown",
    }
}

fn checked(form: &FormField<'_>) -> Option<bool> {
    (form.field_type == FormFieldType::CheckBox).then_some(form.effective_result()? != 0)
}

pub(super) fn text(doc: &Rtf, i: usize) -> Option<&str> {
    let f = doc.document().form_fields().get(i)?;
    match f.field_type {
        FormFieldType::DropDown => Some(f.list_entries.get(usize::from(f.effective_result()?))?),
        FormFieldType::CheckBox => Some(""),
        FormFieldType::Text => doc.package().form_result(i),
    }
}

pub(super) fn value(doc: &Rtf, i: usize, index: usize) -> Option<Value<'_>> {
    let f = doc.document().form_fields().get(i)?;
    Some(match index {
        0 => Value::Text(Cow::Borrowed(kind(f))),
        1 => Value::Text(Cow::Borrowed(f.name.as_deref()?)),
        2 => Value::Text(Cow::Borrowed(text(doc, i)?)),
        3 => Value::Bool(checked(f)?),
        4 if f.field_type == FormFieldType::DropDown => Value::List(
            f.list_entries
                .iter()
                .map(|s| s.to_string())
                .collect::<Vec<_>>()
                .into(),
        ),
        5 if f.field_type == FormFieldType::DropDown => {
            Value::Int(i64::from(f.effective_result()?))
        },
        6 => Value::Text(match f.field_type {
            FormFieldType::Text => Cow::Borrowed(f.default_text.as_deref()?),
            FormFieldType::CheckBox => Cow::Borrowed(if f.default_checked()? {
                "true"
            } else {
                "false"
            }),
            FormFieldType::DropDown => Cow::Owned(f.default_result?.to_string()),
        }),
        7 => Value::Bool(!f.protected),
        8 => Value::Bool(true),
        _ => return None,
    })
}

pub(super) fn list(doc: &Rtf) -> Vec<Form> {
    doc.document()
        .form_fields()
        .iter()
        .enumerate()
        .map(|(i, f)| Form {
            path: format!("/formfield[{}]", i + 1),
            kind: kind(f).into(),
            name: f.name.as_deref().map(str::to_owned),
            checked: checked(f),
            value: text(doc, i).map(str::to_owned),
        })
        .collect()
}
