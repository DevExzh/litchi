//! Readable worksheet objects shared by the binary and XML adapters.

use crate::node::{Value, spec::PropSpec};
use crate::value::ValueType;
use std::borrow::Cow;

pub(crate) const MERGE: &[PropSpec] = &[PropSpec::new("ref", ValueType::Text)];
pub(crate) const PIVOT: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("cacheId", ValueType::Int),
];
#[cfg(feature = "xlsx")]
pub(crate) const PIVOT_XML: &[PropSpec] =
    &[PIVOT[0], PIVOT[1], PropSpec::new("ref", ValueType::Text)];
pub(crate) const SLICER: &[PropSpec] = &[
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("cache", ValueType::Text),
    PropSpec::new("caption", ValueType::Text),
    PropSpec::new("columnCount", ValueType::Int),
];
pub(crate) const SPARK: &[PropSpec] = &[
    PropSpec::new("location", ValueType::Text),
    PropSpec::new("type", ValueType::Text),
];
#[cfg(feature = "xlsx")]
pub(crate) const SPARK_XML: &[PropSpec] = &[
    SPARK[0],
    SPARK[1],
    PropSpec::new("dataRange", ValueType::Text),
];

#[derive(Clone)]
pub(crate) enum Object {
    Merge(String),
    Pivot {
        name: String,
        cache: u32,
        range: Option<String>,
    },
    Slicer {
        name: String,
        cache: String,
        caption: Option<String>,
        columns: u32,
    },
    Sparkline {
        location: String,
        kind: litchi_sheet::sparkline::SparklineType,
        data: Option<String>,
    },
}

impl Object {
    pub(crate) fn label(&self) -> &str {
        match self {
            Self::Merge(reference) => reference,
            Self::Pivot { name, .. } | Self::Slicer { name, .. } => name,
            Self::Sparkline { location, .. } => location,
        }
    }

    pub(crate) fn value(&self, index: usize) -> Option<Value<'_>> {
        use litchi_sheet::sparkline::SparklineType;
        if index == 0 {
            return Some(Value::Text(Cow::Borrowed(self.label())));
        }
        Some(match (self, index) {
            (Self::Pivot { cache, .. }, 1) => Value::Int((*cache).into()),
            (Self::Pivot { range, .. }, 2) => Value::Text(Cow::Borrowed(range.as_deref()?)),
            (Self::Slicer { cache, .. }, 1) => Value::Text(Cow::Borrowed(cache)),
            (Self::Slicer { caption, .. }, 2) => Value::Text(Cow::Borrowed(caption.as_deref()?)),
            (Self::Slicer { columns, .. }, 3) => Value::Int((*columns).into()),
            (Self::Sparkline { kind, .. }, 1) => Value::Text(Cow::Borrowed(match kind {
                SparklineType::Line => "line",
                SparklineType::Column => "column",
                SparklineType::WinLoss => "winloss",
            })),
            (Self::Sparkline { data, .. }, 2) => Value::Text(Cow::Borrowed(data.as_deref()?)),
            _ => return None,
        })
    }
}
