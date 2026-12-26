//! Readable worksheet objects shared by the binary and XML adapters.

use crate::node::{Value, spec::PropSpec};
use crate::value::ValueType;
use std::borrow::Cow;

#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod pivot;
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) mod sparkline;

pub(crate) fn sparkline_type(kind: litchi_sheet::sparkline::SparklineType) -> &'static str {
    use litchi_sheet::sparkline::SparklineType;
    match kind {
        SparklineType::Line => "line",
        SparklineType::Column => "column",
        SparklineType::WinLoss => "winloss",
    }
}

pub(crate) const MERGE: &[PropSpec] = &[PropSpec::new("ref", ValueType::Text)];
#[cfg(feature = "xlsb")]
pub(crate) static PIVOT: &[PropSpec] = &{
    // XLSB creation uses the XLSX property table. Existing reports remain read-only.
    let mut props = [pivot::PROPS[0]; pivot::PROPS.len()];
    let mut i = 0;
    while i < props.len() {
        let p = &pivot::PROPS[i];
        props[i] = *p;
        props[i].access.set = false;
        i += 1;
    }
    props
};
pub(crate) const SLICER: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("cache", ValueType::Text),
    PropSpec::new("caption", ValueType::Text),
    PropSpec::new("columnCount", ValueType::Int),
];
pub(crate) static SPARK: &[PropSpec] = &[
    PropSpec::new("location", ValueType::Text),
    PropSpec::new("type", ValueType::Text),
    PropSpec::new("dataRange", ValueType::Text),
];

#[derive(Clone)]
pub(crate) enum Object {
    Merge(String),
    #[cfg(feature = "xlsb")]
    Pivot(std::sync::Arc<litchi_sheet::pivot::Report>),
    Slicer {
        name: String,
        cache: String,
        caption: Option<String>,
        columns: u32,
    },
}

impl Object {
    pub(crate) fn label(&self) -> &str {
        match self {
            Self::Merge(reference) => reference,
            #[cfg(feature = "xlsb")]
            Self::Pivot(report) => &report.table.name,
            Self::Slicer { name, .. } => name,
        }
    }

    pub(crate) fn value(&self, index: usize) -> Option<Value<'_>> {
        if index == 0 {
            return Some(Value::Text(Cow::Borrowed(self.label())));
        }
        Some(match (self, index) {
            #[cfg(feature = "xlsb")]
            (Self::Pivot(report), _) => {
                if matches!(index, 15 | 16) && report.table.location_ref.is_empty() {
                    return None;
                }
                // Keep the view binding when only the optional details were damaged.
                if !(14..=16).contains(&index) && report.settings.layout.is_none() {
                    return None;
                }
                return pivot::value(report, index);
            },
            (Self::Slicer { cache, .. }, 1) => Value::Text(Cow::Borrowed(cache)),
            (Self::Slicer { caption, .. }, 2) => Value::Text(Cow::Borrowed(caption.as_deref()?)),
            (Self::Slicer { columns, .. }, 3) => Value::Int((*columns).into()),
            _ => return None,
        })
    }
}
