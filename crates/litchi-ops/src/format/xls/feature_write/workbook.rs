//! Workbook settings and OLE document properties share the root path.
//! They publish through separate native transactions.

use super::{
    Arg, Code, Operation, Props, Result, SemanticLimits, Table, WriteCommit, Xls, admit, error,
    invalid, native,
};
use crate::format::workbook::spec::{WORKBOOK_PROPS as SHARED, WorkbookKey};
use crate::node::{Value, spec::PropSpec};
use crate::registry::{Access, Alias, Constraint, Entry};
use crate::value::{Tokens, ValueType};
use litchi_xls::{CalculationMode, ObjectDisplayMode, sheet_features::edit::WorkbookSettings};

static MODES: Tokens = Tokens::new(
    "calculation mode",
    &["auto", "manual", "autoExceptTables"],
    &[],
);
static OBJECTS: Tokens = Tokens::new("object visibility", &["all", "placeholders", "none"], &[]);

#[derive(Clone, Copy, PartialEq)]
pub(crate) enum Key {
    Metadata(WorkbookKey),
    Date,
    Tab,
    Mode,
    Iterate,
    Count,
    Delta,
    Precision,
    Objects,
    Structure,
    Windows,
}

const fn setting(key: Key, name: &'static str, ty: ValueType) -> Entry<Key> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::Set(key),
        constraint: match key {
            Key::Count => Constraint::Int { min: 1, max: 32767 },
            Key::Delta => Constraint::Number {
                min: 0.0,
                max: f64::MAX,
            },
            Key::Tab => Constraint::Int {
                min: 0,
                max: u16::MAX as i64,
            },
            _ => Constraint::None,
        },
        clear: matches!(key, Key::Metadata(_)),
    }
}

const fn metadata(key: WorkbookKey) -> Entry<Key> {
    let spec = SHARED[key as usize];
    setting(Key::Metadata(key), spec.name, spec.ty)
}

pub(crate) static TABLE: Table<Key, 22, 6> = Table::new(
    [
        metadata(WorkbookKey::Title),
        metadata(WorkbookKey::Author),
        metadata(WorkbookKey::Subject),
        metadata(WorkbookKey::Keywords),
        metadata(WorkbookKey::Description),
        metadata(WorkbookKey::Category),
        metadata(WorkbookKey::LastModifiedBy),
        metadata(WorkbookKey::RevisionNumber),
        Entry::read(SHARED[WorkbookKey::Created as usize]),
        Entry::read(SHARED[WorkbookKey::Modified as usize]),
        setting(Key::Date, "workbook.date1904", ValueType::Bool),
        setting(Key::Tab, "activeTab", ValueType::Int),
        metadata(WorkbookKey::ExtendedManager),
        metadata(WorkbookKey::ExtendedCompany),
        setting(Key::Mode, "calc.mode", ValueType::Token(&MODES)),
        setting(Key::Iterate, "calc.iterate", ValueType::Bool),
        setting(Key::Count, "calc.iterateCount", ValueType::Int),
        setting(Key::Delta, "calc.iterateDelta", ValueType::Number),
        setting(Key::Precision, "calc.fullPrecision", ValueType::Bool),
        setting(
            Key::Objects,
            "workbook.showObjects",
            ValueType::Token(&OBJECTS),
        ),
        setting(Key::Structure, "workbook.lockStructure", ValueType::Bool),
        setting(Key::Windows, "workbook.lockWindows", ValueType::Bool),
    ],
    [
        Alias {
            name: "date1904",
            entry: 10,
        },
        Alias {
            name: "calcmode",
            entry: 14,
        },
        Alias {
            name: "iterate",
            entry: 15,
        },
        Alias {
            name: "showobjects",
            entry: 19,
        },
        Alias {
            name: "lockstructure",
            entry: 20,
        },
        Alias {
            name: "lockwindows",
            entry: 21,
        },
    ],
);

pub(crate) static PROPS: &[PropSpec] = &TABLE.readable();

pub(crate) fn value(key: Key, settings: &WorkbookSettings) -> Option<Value<'static>> {
    Some(match key {
        Key::Tab => Value::Int(settings.active_tab?.into()),
        Key::Mode => Value::Token(match settings.mode? {
            CalculationMode::Automatic => "auto",
            CalculationMode::Manual => "manual",
            CalculationMode::AutomaticExceptTables => "autoExceptTables",
        }),
        Key::Iterate => Value::Bool(settings.iterate?),
        Key::Count => Value::Int(settings.count?.into()),
        Key::Delta => Value::Number(settings.delta?),
        Key::Precision => Value::Bool(settings.full_precision?),
        Key::Objects => Value::Token(match settings.show_objects? {
            ObjectDisplayMode::ShowAll => "all",
            ObjectDisplayMode::ShowPlaceholders => "placeholders",
            ObjectDisplayMode::HideAll => "none",
        }),
        Key::Structure => Value::Bool(settings.lock_structure?),
        Key::Windows => Value::Bool(settings.lock_windows?),
        _ => return None,
    })
}

impl Xls {
    pub(in crate::format::xls) fn set_workbook(
        &self,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        let admitted = admit(&TABLE, Operation::Set, props)?;
        if admitted
            .iter()
            .all(|(k, _, _)| matches!(k, Key::Metadata(_)))
        {
            return self.set_metadata(props, limits);
        }
        let mut date = None;
        let mut settings = WorkbookSettings::default();
        for (key, name, arg) in admitted {
            match (key, arg) {
                (Key::Date, Arg::Bool(v)) => date = Some(v),
                (Key::Tab, Arg::Int(v)) => settings.active_tab = Some(v as u16),
                (Key::Mode, Arg::Text(v)) => {
                    settings.mode = Some(match v.as_str() {
                        "auto" => CalculationMode::Automatic,
                        "manual" => CalculationMode::Manual,
                        _ => CalculationMode::AutomaticExceptTables,
                    })
                },
                (Key::Iterate, Arg::Bool(v)) => settings.iterate = Some(v),
                (Key::Count, Arg::Int(v)) => settings.count = Some(v as u16),
                (Key::Delta, Arg::Number(v)) => settings.delta = Some(v),
                (Key::Precision, Arg::Bool(v)) => settings.full_precision = Some(v),
                (Key::Objects, Arg::Text(v)) => {
                    settings.show_objects = Some(match v.as_str() {
                        "all" => ObjectDisplayMode::ShowAll,
                        "placeholders" => ObjectDisplayMode::ShowPlaceholders,
                        _ => ObjectDisplayMode::HideAll,
                    })
                },
                (Key::Structure, Arg::Bool(v)) => settings.lock_structure = Some(v),
                (Key::Windows, Arg::Bool(v)) => settings.lock_windows = Some(v),
                (Key::Metadata(_), _) => {
                    return Err(error(
                        Code::InvalidArgument,
                        "set workbook metadata separately from XLS settings",
                    ));
                },
                _ => return Err(invalid(name, "invalid XLS workbook setting")),
            }
        }
        let staged = if date.is_some() && props.len() == 1 {
            1
        } else {
            size_of::<WorkbookSettings>()
        };
        if limits.max_staged_bytes() < staged {
            return Err(error(
                Code::LimitExceeded,
                "workbook settings exceed the staging budget",
            ));
        }
        let (commit, ()) = publish!(self, limits, |edit| {
            if props.len() > usize::from(date.is_some()) {
                edit.set_workbook_settings(&settings).map_err(native)?;
            }
            if let Some(enabled) = date {
                edit.set_date_1904(enabled).map_err(native)?;
            }
        });
        Ok(commit)
    }
}

/// These settings are already present on all freshly created sheets.
pub(crate) fn default_setting(key: &str, value: &crate::PropValue<'_>) -> bool {
    use crate::PropValue;
    match (key, value) {
        ("calc.mode", PropValue::Text(s)) => s == "auto",
        ("workbook.showObjects", PropValue::Text(s)) => s == "all",
        (
            "calc.iterate" | "workbook.lockWindows" | "workbook.lockStructure",
            PropValue::Bool(false),
        )
        | ("calc.fullPrecision", PropValue::Bool(true))
        | ("calc.iterateCount", PropValue::Int(100))
        | ("calc.iterateDelta", PropValue::Number(0.001))
        | ("activeTab", PropValue::Int(0)) => true,
        _ => false,
    }
}
