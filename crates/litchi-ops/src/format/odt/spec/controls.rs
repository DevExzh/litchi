//! OfficeCLI form fields and inline structured document tags in Writer.
use super::{ElementSpec, Kind, PropSpec, ValueType, element, read, write};
use crate::node::Value;
use litchi_odt::body::controls::Control;

static FORM: &[PropSpec] = &[
    read("type", ValueType::Text),
    write("name", ValueType::Text),
    write("text", ValueType::Text),
    write("checked", ValueType::Bool),
    read("items", ValueType::List),
    write("result", ValueType::Int),
];

static INLINE: &[PropSpec] = &[
    read("type", ValueType::Text),
    write("alias", ValueType::Text),
    write("text", ValueType::Text),
    write("checked", ValueType::Bool),
    read("items", ValueType::Text),
    read("tag", ValueType::Text),
    read("lock", ValueType::Text),
    read("placeholder", ValueType::Bool),
    super::raw("sdtId", ValueType::Int),
];

pub(super) const FORM_FIELD: ElementSpec<Kind> = ElementSpec {
    identities: &["name"],
    ..element(
        Kind::FormField,
        "formfield",
        &["formfield"],
        &[Kind::Document],
        &[],
        &["/formfield[N]", "/formfield[@name=X]"],
        FORM,
    )
};

pub(super) const SDT: ElementSpec<Kind> = ElementSpec {
    identities: &["sdtId"],
    ..element(
        Kind::Sdt,
        "sdt",
        &["contentcontrol", "sdt"],
        &[Kind::Paragraph, Kind::Heading],
        &[],
        &["/body/p[N]/sdt[M]", "/body/h[N]/sdt[M]"],
        INLINE,
    )
};

pub(in crate::format::odt) fn value(c: &Control, kind: Kind, index: usize) -> Option<Value<'_>> {
    Some(match index {
        0 => Value::Text(c.kind.into()),
        1 => Value::Text(c.name.as_deref()?.into()),
        2 => Value::Text(c.text.as_str().into()),
        3 => Value::Bool(c.checked?),
        4 if !matches!(c.kind, "dropdown" | "combobox") => return None,
        4 if kind == Kind::FormField => Value::List(c.items.as_slice().into()),
        4 => {
            let mut pairs = String::new();
            for (i, (label, value)) in c.items.iter().zip(&c.values).enumerate() {
                if i != 0 {
                    pairs.push(',');
                }
                pairs.push_str(label);
                if label != value {
                    pairs.push('|');
                    pairs.push_str(value);
                }
            }
            Value::Text(pairs.into())
        },
        5 if kind == Kind::FormField => Value::Int(c.result? as i64),
        5 => Value::Text(c.tag.as_deref()?.into()),
        6 => Value::Text(c.lock.as_deref().unwrap_or("unlocked").into()),
        7 => Value::Bool(c.placeholder),
        8 => Value::Int(c.identity()?.parse().ok()?),
        _ => return None,
    })
}
