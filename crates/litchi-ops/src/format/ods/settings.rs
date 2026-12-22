//! Workbook properties. Calculation settings belong to the spreadsheet in
//! content.xml (OpenDocument 1.3 Part 3 §9.4.1–9.4.3), independently of
//! the application view in settings.xml.

use std::borrow::Cow;
use std::num::NonZeroUsize;

use Key::{Case, Count, Date1904, Delta, Iterate, NullDate, Precision};
use ValueType::{Bool, Int, Number, Text};

use litchi_core::FileFormat;
use litchi_ods::settings::{IterationStatus, Settings};

use super::{Ods, OdsOwner, metadata, odf_error, write};
use crate::error::{Code, Error, Result};
use crate::node::Value;
use crate::node::spec::PropSpec;
use crate::props::Props;
use crate::registry::{Access, Constraint, Entry, Operation, Table};
use crate::transaction::SemanticLimits;
use crate::value::{Scalar, ValueType};

#[derive(Clone, Copy)]
enum Key {
    Date1904,
    NullDate,
    Iterate,
    Count,
    Delta,
    Precision,
    Case,
}

const fn setting(name: &'static str, ty: ValueType, key: Key) -> Entry<Key> {
    let constraint = match key {
        Count => Constraint::Int { min: 1, max: 32767 },
        Delta => Constraint::Number {
            min: 0.0,
            max: f64::MAX,
        },
        NullDate => Constraint::NotEmpty,
        _ => Constraint::None,
    };
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::Set(key),
        constraint,
        clear: false,
    }
}

static TABLE: Table<Key, 7, 0> = Table::new(
    [
        setting("workbook.date1904", Bool, Date1904),
        setting("calc.nullDate", Text, NullDate),
        setting("calc.iterate", Bool, Iterate),
        setting("calc.iterateCount", Int, Count),
        setting("calc.iterateDelta", Number, Delta),
        setting("calc.fullPrecision", Bool, Precision),
        setting("calc.caseSensitive", Bool, Case),
    ],
    [],
);

pub(super) static PROPS: [PropSpec; 7] = TABLE.readable();

const MAC_EPOCH: &str = "1904-01-01";

impl Ods {
    pub(super) fn calculation(&self) -> Result<Option<&Settings>> {
        match self.owner() {
            OdsOwner::Eager { workbook, .. } => Ok(workbook.settings()),
            #[cfg(any(unix, windows))]
            OdsOwner::Source { spreadsheet, .. } => spreadsheet.settings().map_err(odf_error),
            OdsOwner::Flat(flat) => {
                let settings = self.cache().flat_settings.get_or_init(|| {
                    let xml = std::str::from_utf8(flat.as_bytes()).ok()?;
                    litchi_odf_common::calculation::parse(
                        xml,
                        self.odf_options().xml_limits_value(),
                    )
                    .ok()
                    .flatten()
                    .map(Box::new)
                });
                Ok(settings.as_deref())
            },
        }
    }
}

pub(super) fn value(settings: &Settings, index: usize) -> Option<Value<'_>> {
    let date = settings
        .null_date
        .as_ref()
        .and_then(|d| d.date_value.as_deref());
    let iteration = settings.iteration.as_ref();
    Some(match index {
        0 => Value::Bool(date? == MAC_EPOCH),
        1 => Value::Text(Cow::Borrowed(date?)),
        2 => Value::Bool(iteration?.status? == IterationStatus::Enable),
        3 => Value::Int(iteration?.steps?.get().try_into().ok()?),
        4 => return Value::number(iteration?.maximum_difference.as_deref()?.parse().ok()?),
        5 => Value::Bool(!settings.precision_as_shown?),
        6 => Value::Bool(settings.case_sensitive?),
        _ => return None,
    })
}

pub(super) fn set(file: &Ods, props: &Props<'_>, limits: &SemanticLimits) -> Result<write::Commit> {
    let is_metadata = |k: &crate::props::Key<'_>| {
        super::spec::WORKBOOK_PROPS[..10]
            .iter()
            .any(|p| p.access.set && k.eq_ignore_ascii_case(p.name))
    };
    if props.iter().all(|(k, _)| is_metadata(k)) {
        return metadata::set(file, props, limits);
    }
    if props.iter().any(|(k, _)| is_metadata(k)) {
        return Err(Error::new(
            Code::InvalidArgument,
            "set ODS metadata and calculation settings in separate operations",
        )
        .with_format(FileFormat::Ods));
    }
    let mut settings = file.calculation()?.cloned().unwrap_or_default();
    let mut date_set = false;
    for (key, value) in props.iter() {
        let name = key.as_str();
        let (_, entry) = TABLE.resolve(name).map_err(|e| {
            e.with_format(FileFormat::Ods)
                .with_property_wire(name.to_owned())
        })?;
        entry
            .prepare(Operation::Set, value, |key, value| {
                match (key, value) {
                    (Date1904 | NullDate, Some(value)) => {
                        if date_set {
                            return Err(Error::new(
                                Code::InvalidArgument,
                                "set either calc.nullDate or workbook.date1904",
                            ));
                        }
                        date_set = true;
                        let date = settings.null_date.get_or_insert_default();
                        let requested = match value {
                            Scalar::Text(text) => text,
                            Scalar::Bool(true) => MAC_EPOCH,
                            Scalar::Bool(false) => "1899-12-30",
                            _ => return Err(Error::new(Code::InvalidValue, "invalid null date")),
                        };
                        date.date_value = Some(requested.to_owned());
                        settings
                            .validate()
                            .map_err(|e| write::leaf(e, Code::InvalidValue))?;
                    },
                    (Iterate, Some(Scalar::Bool(on))) => {
                        settings.iteration.get_or_insert_default().status = Some(if on {
                            IterationStatus::Enable
                        } else {
                            IterationStatus::Disable
                        })
                    },
                    (Count, Some(Scalar::Int(n))) => {
                        settings.iteration.get_or_insert_default().steps =
                            NonZeroUsize::new(n as usize)
                    },
                    (Delta, Some(Scalar::Number(n))) => {
                        settings
                            .iteration
                            .get_or_insert_default()
                            .maximum_difference = Some(n.to_string())
                    },
                    (Precision, Some(Scalar::Bool(on))) => settings.precision_as_shown = Some(!on),
                    (Case, Some(Scalar::Bool(on))) => settings.case_sensitive = Some(on),
                    _ => {
                        return Err(Error::new(
                            Code::InvalidValue,
                            "invalid ODS calculation setting",
                        ));
                    },
                }
                Ok(())
            })
            .map_err(|e| e.with_format(FileFormat::Ods))?;
    }
    let publication = |error: Error| {
        if file.flat_bytes().is_some()
            && matches!(error.code(), Code::CorruptFile | Code::InvalidValue)
        {
            error.caused_by_argument(Code::UnsupportedCapability)
                .with_suggestion("save the spreadsheet as a packaged ODS file before editing calculation settings")
        } else {
            error
        }
    };
    let mut edit = file.leaf_edit().map_err(publication)?;
    edit.set_settings(Some(&settings))
        .map_err(|e| publication(write::odf_leaf(e, Code::InvalidValue)))?;
    write::finish(file, edit, props.len(), limits).map_err(publication)
}

// A missing or unrecognized optional view leaves ordinary sheet and
// workbook properties available.
impl Ods {
    pub(super) fn calc_view(&self) -> Option<&litchi_ods::settings::View> {
        self.cache()
            .calc_view
            .get_or_init(|| {
                let view = match self.owner() {
                    OdsOwner::Eager { package, .. } => package.view_settings().ok()??,
                    #[cfg(any(unix, windows))]
                    OdsOwner::Source { spreadsheet, .. } => {
                        let bytes = spreadsheet.member_data("settings.xml").ok()??;
                        litchi_ods::settings::View::parse(
                            std::str::from_utf8(&bytes).ok()?,
                            self.odf_options().xml_limits_value(),
                        )
                        .ok()?
                    },
                    OdsOwner::Flat(_) => litchi_ods::settings::View::parse(
                        self.format_xml().ok()?,
                        self.odf_options().xml_limits_value(),
                    )
                    .ok()?,
                };
                Some(Box::new(view))
            })
            .as_deref()
    }
}

pub(super) fn sheet_value(
    view: &litchi_ods::settings::View,
    name: &str,
    index: usize,
) -> Option<Value<'static>> {
    let sheet = view.sheet(name);
    match index {
        1 => view
            .zoom(name)
            .filter(|&zoom| zoom != 100)
            .map(|zoom| Value::Int(zoom.into())),
        2 => sheet
            .and_then(|s| s.grid)
            .or(view.defaults.grid)
            .filter(|&on| !on)
            .map(Value::Bool),
        3 => view.headings.filter(|&on| !on).map(Value::Bool),
        4 => {
            let (x, y) = sheet?.frozen();
            if (x, y) == (0, 0) || x >= 16384 || y >= 1048576 {
                return None;
            }
            Some(Value::Text(Cow::Owned(
                crate::format::workbook::Label::cell(x, y)
                    .as_str()
                    .to_owned(),
            )))
        },
        _ => None,
    }
}
