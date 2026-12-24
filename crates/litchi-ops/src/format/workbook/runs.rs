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
