//! Legacy form-field properties, selected independently of ordinary fields.

use super::super::{NodeValue, text_value};
use super::{
    Code, Commit, Docx, DocxEditor, Kind, NewNode, Node, Operation, Path, Props, Result, Scalar,
    WorkEdit, element_path, error, mark_path, refusal,
};
use crate::node::spec::PropSpec;
use crate::registry::{Access, Alias, Constraint, Entry, Table};
use crate::value::{Tokens, ValueType};
use litchi_docx::LegacyFormKind as FormKind;
use litchi_docx::document::fields::{FormChange, FormField};

const TYPES: Tokens = Tokens::new(
    "form field type",
    &["text", "checkbox", "dropdown"],
    &[("check", 1)],
);

const fn prop(name: &'static str, ty: ValueType) -> Entry<&'static str> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::SetAndAdd(name),
        constraint: Constraint::None,
        clear: false,
    }
}
pub(in crate::format::docx) const TABLE: Table<&str, 9, 2> = Table::new(
    [
        prop("type", ValueType::Token(&TYPES)),
        prop("name", ValueType::Text),
        prop("text", ValueType::Text),
        prop("checked", ValueType::Bool),
        prop("items", ValueType::List),
        Entry {
            constraint: Constraint::Int {
                min: 0,
                max: 2_147_483_647,
            },
            ..prop("result", ValueType::Int)
        },
        Entry::read(PropSpec::new("default", ValueType::Text)),
        Entry::read(PropSpec::new("enabled", ValueType::Bool)),
        Entry::read(PropSpec::new("hasFormFieldData", ValueType::Bool)),
    ],
    [
        Alias {
            name: "formfieldtype",
            entry: 0,
        },
        Alias {
            name: "value",
            entry: 2,
        },
    ],
);
pub(in crate::format::docx) const PROPS: &[PropSpec] = &TABLE.readable();

pub(in crate::format::docx) fn type_name(kind: FormKind) -> &'static str {
    match kind {
        FormKind::Text => "text",
        FormKind::CheckBox => "checkbox",
        FormKind::DropDown => "dropdown",
    }
}

pub(in crate::format::docx) fn value<'a>(form: &FormField, index: usize) -> Option<NodeValue<'a>> {
    Some(match PROPS.get(index)?.name {
        "type" => NodeValue::Token(type_name(form.kind)),
        "name" => text_value(form.name.as_deref()?),
        "text" => text_value(&form.text),
        "checked" => NodeValue::Bool(form.checked?),
        "enabled" => NodeValue::Bool(form.enabled),
        "default" => text_value(form.default.as_deref()?),
        "hasFormFieldData" => NodeValue::Bool(true),
        "items" if form.kind == FormKind::DropDown => NodeValue::List(form.items.clone().into()),
        "result" => NodeValue::Int(i64::try_from(form.result?).ok()?),
        _ => return None,
    })
}

fn change(props: &Props<'_>, op: Operation) -> Result<FormChange> {
    let mut change = FormChange::default();
    for (key, value) in props.iter() {
        let (_, entry) = TABLE.resolve(key.as_str())?;
        entry.prepare(op, value, |setter, value| {
            match (setter, value) {
                ("type", Some(Scalar::Token(kind))) => {
                    change.kind = Some(match kind {
                        "checkbox" => FormKind::CheckBox,
                        "dropdown" => FormKind::DropDown,
                        _ => FormKind::Text,
                    })
                },
                ("checked", Some(Scalar::Bool(b))) => change.checked = Some(b),
                ("result", Some(Scalar::Int(i))) => change.result = usize::try_from(i).ok(),
                ("items", Some(Scalar::List(items))) => change.items = Some(items.to_vec()),
                ("items", Some(Scalar::Text(s))) => {
                    change.items = Some(s.split(',').map(str::to_owned).collect())
                },
                ("name", Some(Scalar::Text(s))) => change.name = Some(s.to_owned()),
                ("text", Some(Scalar::Text(s))) => change.text = Some(s.to_owned()),
                _ => return Err(error(Code::InvalidValue, "invalid form field property")),
            }
            Ok(())
        })?;
    }
    Ok(change)
}

impl Docx {
    pub(super) fn add_form(
        &self,
        editor: DocxEditor,
        parent: &Node<'_>,
        node: &NewNode<'_>,
    ) -> Result<(Commit, Path<'static>)> {
        let change = change(node.props(), Operation::Add)?;
        let mut edit = self.eager_work(editor)?;
        let (path, at) = match parent.element_kind() {
            Kind::Body => (
                self.new_mark_paragraph(
                    &mut edit,
                    node,
                    &litchi_docx::document::NewParagraph::new(),
                )?,
                None,
            ),
            Kind::Paragraph => (element_path(parent)?, self.mark_run_position(parent, node)?),
            _ => return Err(refusal("a form field needs a body or paragraph")),
        };
        let WorkEdit::Eager(eager) = &mut edit else {
            return Err(refusal("form fields need the owning editor"));
        };
        let name = eager.insert_form_field_at(&path, at, &change)?;
        let commit = edit.commit(self)?;
        let pos = super::super::forms(commit.file())?
            .iter()
            .position(|form| form.name.as_ref() == Some(&name))
            .ok_or_else(|| error(Code::InternalError, "inserted form field is missing"))?;
        Ok((commit, mark_path("formfield", pos)))
    }

    pub(super) fn edit_forms(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        props: Option<&Props<'_>>,
    ) -> Result<Commit> {
        let change = props.map(|p| change(p, Operation::Set)).transpose()?;
        if nodes.len() > 1 && change.as_ref().is_some_and(|c| c.name.is_some()) {
            return Err(error(
                Code::DuplicateName,
                "form field names must be unique",
            ));
        }
        let mut edit = self.eager_work(editor)?;
        let WorkEdit::Eager(eager) = &mut edit else {
            return Err(refusal("form fields need the owning editor"));
        };
        let ordinals = nodes
            .iter()
            .map(|node| Self::field_position(node, &[]))
            .collect::<Result<Vec<_>>>()?;
        eager.change_form_fields(&ordinals, change.as_ref())?;
        edit.commit(self)
    }
}
