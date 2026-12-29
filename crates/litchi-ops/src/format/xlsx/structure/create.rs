//! Add-only worksheet options and the settings applied to the new tab.

use super::super::{sheet_write, spec};
use super::{Code, Error, FileFormat, NewNode, Operation, Placement, Position, Result};
use crate::Props;
use crate::format::workbook::settings;
use crate::registry::{Access, Constraint, Entry, Table};
use crate::value::{Scalar, Tokens, ValueType};

static IF_EXISTS: Tokens = Tokens::new("existing sheet policy", &["error", "skip"], &[]);
pub(in crate::format::xlsx) static OPTIONS: Table<(), 2, 0> = Table::new(
    [
        Entry {
            spec: spec::write_only("position", ValueType::Int),
            constraint: Constraint::Int {
                min: 0,
                max: i32::MAX as i64,
            },
            access: Access::Add(()),
            clear: false,
        },
        Entry {
            spec: spec::write_only("ifExists", ValueType::Token(&IF_EXISTS)),
            constraint: Constraint::None,
            access: Access::Add(()),
            clear: false,
        },
    ],
    [],
);

pub(super) struct Creation<'a> {
    pub tab: sheet_write::SheetAssignments,
    pub placement: Option<Placement<'a>>,
    pub skip: bool,
    pub settings: Props<'a>,
}

pub(super) fn parse<'a>(node: &'a NewNode<'a>, count: usize) -> Result<Creation<'a>> {
    let mut placement = node.placement().cloned();
    let mut skip = None;
    let mut tab = Props::new();
    let (other, mut settings) = settings::split_add(node.props());
    for (key, value) in other {
        if let Some((_, option)) = OPTIONS.lookup(key.as_str()) {
            option
                .prepare(Operation::Add, &value, |(), value| {
                    match value {
                        Some(Scalar::Int(n)) => {
                            if !matches!(placement, None | Some(Placement::End)) {
                                return Err(Error::new(
                                    Code::InvalidArgument,
                                    "use only one sheet placement",
                                ));
                            }
                            if n as usize > count {
                                return Err(Error::new(
                                    Code::InvalidValue,
                                    "position exceeds the number of sheets",
                                ));
                            }
                            placement = Some(Placement::Position(Position::new(n as usize)));
                        },
                        Some(Scalar::Token(policy)) => {
                            if skip.replace(policy == "skip").is_some() {
                                return Err(Error::new(
                                    Code::InvalidArgument,
                                    "ifExists was assigned twice",
                                ));
                            }
                        },
                        _ => {
                            return Err(Error::new(Code::InvalidValue, "invalid worksheet option"));
                        },
                    }
                    Ok(())
                })
                .map_err(|e| {
                    e.with_property_wire(key.as_str())
                        .with_format(FileFormat::Xlsx)
                })?;
        } else if spec::SHEET_WRITE_TABLE.lookup(key.as_str()).is_none()
            && (settings::TABLE.lookup(key.as_str()).is_some()
                || spec::SHEET_CAPABILITY_PROPS
                    .iter()
                    .any(|p| p.access.add && key.eq_ignore_ascii_case(p.name)))
        {
            settings.push(key, value);
        } else {
            tab.push(key, value);
        }
    }
    let tab =
        sheet_write::admit_sheet_properties(Operation::Add, &tab).map_err(|e| spelled(&tab, e))?;
    Ok(Creation {
        tab,
        placement,
        skip: skip.unwrap_or(false),
        settings,
    })
}

// A skipped add must still reject conflicting and malformed assignments.
pub(super) fn validate(settings: &Props<'_>) -> Result<()> {
    let (_, _, rest) = spec::print::take(settings, FileFormat::Xlsx)?;
    super::super::layout::take(rest).map(drop)
}

pub(super) fn spelled(props: &Props<'_>, error: Error) -> Error {
    if let Some(name) = error.property_wire()
        && let Some((key, _)) = props.iter().find(|(k, _)| {
            k.eq_ignore_ascii_case(name)
                || settings::TABLE
                    .lookup(k.as_str())
                    .is_some_and(|(_, e)| e.spec.name == name)
        })
    {
        return error.with_property_wire(key.as_str());
    }
    error
}
