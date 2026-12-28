//! Spreadsheet rich text run properties and aliases.

use crate::node::spec::PropSpec;
use crate::registry::{Access, Alias, Constraint, Entry, Table};
use crate::value::{ColorContext, Length, LengthSpec, Tokens, ValueType};

/// XLSX cell underline values.  `none` remains distinct from a JSON null:
/// the former authors an explicit SpreadsheetML `<u val="none"/>`, while the
/// latter removes the local underline element.  The textual boolean and short token
/// spellings are the OfficeCLI cell aliases and are canonicalized here before
/// native font admission.
pub(crate) static XLSX_UNDERLINE: Tokens = Tokens::new(
    "underline",
    &[
        "single",
        "double",
        "singleAccounting",
        "doubleAccounting",
        "none",
    ],
    &[
        ("0", 4),
        ("1", 0),
        ("dbl", 1),
        ("doubleacct", 3),
        ("false", 4),
        ("no", 4),
        ("off", 4),
        ("on", 0),
        ("singleacct", 2),
        ("true", 0),
        ("yes", 0),
    ],
);

/// The run keys a write admits.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum RunSetter {
    Text,
    Bold,
    Italic,
    Strike,
    Underline,
    Superscript,
    Subscript,
    Size,
    Color,
    Font,
}

const fn both(name: &'static str, ty: ValueType, setter: RunSetter) -> Entry<RunSetter> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::SetAndAdd(setter),
        constraint: Constraint::None,
        clear: true,
    }
}

/// The run registry: read keys in OfficeCLI's `RunToNode` order, `text`
/// write-only.
pub(crate) static RUN_WRITE_TABLE: Table<RunSetter, 10, 9> = Table::new(
    [
        Entry {
            spec: {
                let mut spec = PropSpec::new("text", ValueType::Text);
                spec.access.get = false;
                spec
            },
            access: Access::SetAndAdd(RunSetter::Text),
            constraint: Constraint::None,
            clear: false,
        },
        both("bold", ValueType::Bool, RunSetter::Bold),
        both("italic", ValueType::Bool, RunSetter::Italic),
        both("strike", ValueType::Bool, RunSetter::Strike),
        both(
            "underline",
            ValueType::Token(&XLSX_UNDERLINE),
            RunSetter::Underline,
        ),
        both("superscript", ValueType::Bool, RunSetter::Superscript),
        both("subscript", ValueType::Bool, RunSetter::Subscript),
        Entry {
            spec: PropSpec::new("size", ValueType::Length(LengthSpec::FONT_SIZE)),
            access: Access::SetAndAdd(RunSetter::Size),
            constraint: Constraint::Length {
                min: Length::ZERO,
                max: Length::from_points(409),
            },
            clear: true,
        },
        both(
            "color",
            ValueType::Color(ColorContext::Spreadsheet),
            RunSetter::Color,
        ),
        Entry {
            spec: PropSpec::new("font", ValueType::Text),
            access: Access::SetAndAdd(RunSetter::Font),
            constraint: Constraint::NotEmpty,
            clear: true,
        },
    ],
    [
        Alias {
            name: "font.bold",
            entry: 1,
        },
        Alias {
            name: "font.italic",
            entry: 2,
        },
        Alias {
            name: "font.strike",
            entry: 3,
        },
        Alias {
            name: "font.underline",
            entry: 4,
        },
        Alias {
            name: "font.size",
            entry: 7,
        },
        Alias {
            name: "fontsize",
            entry: 7,
        },
        Alias {
            name: "font.color",
            entry: 8,
        },
        Alias {
            name: "font.name",
            entry: 9,
        },
        Alias {
            name: "fontname",
            entry: 9,
        },
    ],
);

/// The run element's properties (read and capability table).
#[cfg(any(feature = "xlsx", feature = "ods"))]
pub(crate) static RUN_PROPS: &[PropSpec] = &RUN_WRITE_TABLE.readable();

// Keep the caller's key order even when serde_json::Map sorts its keys.
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
struct Run(Vec<(String, serde_json::Value)>);

#[cfg(any(feature = "xlsx", feature = "xlsb"))]
impl<'de> serde::Deserialize<'de> for Run {
    fn deserialize<D: serde::Deserializer<'de>>(input: D) -> Result<Self, D::Error> {
        struct Object;
        impl<'de> serde::de::Visitor<'de> for Object {
            type Value = Run;
            fn expecting(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
                f.write_str("a run object")
            }
            fn visit_map<M: serde::de::MapAccess<'de>>(self, mut map: M) -> Result<Run, M::Error> {
                let mut fields = Vec::new();
                while let Some(pair) = map.next_entry()? {
                    fields.push(pair);
                }
                Ok(Run(fields))
            }
        }
        input.deserialize_map(Object)
    }
}

/// Parse a cell's `runs` value: a JSON array of run objects, each with
/// `text` and run keys (OfficeCLI's `ApplyRichTextToCell`). `add` admits one.
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) fn parse_json(
    value: &str,
    key: &str,
    format: litchi_core::FileFormat,
    add: &mut dyn FnMut(&crate::Props<'_>) -> crate::Result<()>,
) -> crate::Result<()> {
    use crate::PropValue;
    let refused = |message: String| {
        crate::Error::new(crate::Code::InvalidValue, message)
            .with_property_wire(key.to_owned())
            .with_format(format)
    };
    let items: Vec<&serde_json::value::RawValue> =
        serde_json::from_str(value).map_err(|error| {
            refused(if !error.is_data() {
                format!("`runs` is not JSON: {error}")
            } else {
                "`runs` must be a JSON array of run objects".to_owned()
            })
        })?;
    if items.is_empty() {
        return Err(refused("`runs` needs at least one run".to_owned()));
    }
    for item in items {
        let Run(object) = serde_json::from_str(item.get())
            .map_err(|_| refused("each run in `runs` must be a JSON object".to_owned()))?;
        let mut props = crate::Props::with_capacity(object.len());
        let mut non_scalar = None;
        for (name, value) in &object {
            let value = match value {
                serde_json::Value::Null => PropValue::Null,
                serde_json::Value::Bool(value) => PropValue::Bool(*value),
                serde_json::Value::Number(number) => match number.as_i64() {
                    Some(value) => PropValue::Int(value),
                    None => PropValue::Number(number.as_f64().unwrap_or(f64::NAN)),
                },
                serde_json::Value::String(text) => PropValue::from(text.as_str()),
                _ => {
                    non_scalar = Some(name);
                    break;
                },
            };
            props.push(crate::Key::wire(name.as_str()), value);
        }
        // Admit the scalar prefix first. A missing required field is only
        // meaningful after the whole object has been supplied.
        if let Err(error) = add(&props) {
            let inner = error.property_wire().unwrap_or_default();
            if non_scalar.is_none()
                || inner != "text"
                || props.get(crate::Key::wire("text")).is_some()
            {
                // Admission can name a canonical field even when the caller
                // supplied an alias such as font.bold.
                let inner = props
                    .iter()
                    .map(|(key, _)| key.as_str())
                    .find(|name| {
                        *name == inner
                            || RUN_WRITE_TABLE
                                .resolve(name)
                                .is_ok_and(|(_, entry)| entry.spec.name == inner)
                    })
                    .unwrap_or(inner);
                return Err(refused(format!(
                    "run key `{inner}` in `runs`: {}",
                    error.message()
                )));
            }
        }
        if let Some(name) = non_scalar {
            return Err(refused(format!(
                "run key `{name}` in `runs` must be a scalar"
            )));
        }
    }
    Ok(())
}
