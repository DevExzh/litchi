//! Sheet print properties of the two Excel package adapters.

use crate::error::{Code, Error, Result};
use crate::format::workbook::settings;
use crate::node::{Value, spec::PropSpec};
use crate::props::Props;
use crate::registry::{Access, Constraint, Entry, Operation, Table};
use crate::value::{Scalar, Tokens, ValueType};
use litchi_core::FileFormat;
use litchi_sheet::print::Settings as Print;
use std::borrow::Cow;

static ORIENTATION: Tokens = Tokens::new("print orientation", &["portrait", "landscape"], &[]);

#[derive(Clone, Copy)]
enum Setter {
    Header,
    Footer,
    Orientation,
}

const fn entry(name: &'static str, ty: ValueType, setter: Setter) -> Entry<Setter> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::Set(setter),
        constraint: Constraint::None,
        clear: !matches!(setter, Setter::Orientation),
    }
}

const TABLE: Table<Setter, 3, 0> = Table::new(
    [
        entry("header", ValueType::Text, Setter::Header),
        entry("footer", ValueType::Text, Setter::Footer),
        entry(
            "orientation",
            ValueType::Token(&ORIENTATION),
            Setter::Orientation,
        ),
    ],
    [],
);

pub(crate) const SHEET: &[PropSpec] = &{
    let extra = TABLE.readable();
    let mut props = [PropSpec::new("", ValueType::Text); settings::SHEET.len() + 3];
    let mut i = 0;
    while i < settings::SHEET.len() {
        props[i] = settings::SHEET[i];
        i += 1;
    }
    let mut j = 0;
    while j < extra.len() {
        props[i + j] = extra[j];
        j += 1;
    }
    props
};

/// Excel page and protection details, in the order used by both adapters.
pub(crate) static DETAILS: [PropSpec; 9] = [
    PropSpec::new("paperSize", ValueType::Int),
    PropSpec::new("fitToPage", ValueType::Text),
    PropSpec::new("rowBreaks", ValueType::Text),
    PropSpec::new("colBreaks", ValueType::Text),
    PropSpec::new("passwordHash", ValueType::Text),
    PropSpec::new("protection.algorithm", ValueType::Text),
    PropSpec::new("protection.hash", ValueType::Text),
    PropSpec::new("protection.salt", ValueType::Text),
    PropSpec::new("protection.spinCount", ValueType::Int),
];

pub(crate) static LAYOUT: [Entry<usize>; 8] = {
    let names = [
        "gridlines",
        "headings",
        "margin.left",
        "margin.right",
        "margin.top",
        "margin.bottom",
        "margin.header",
        "margin.footer",
    ];
    let mut entries = [Entry::read(PropSpec::new("", ValueType::Bool)); 8];
    let mut i = 0;
    while i < entries.len() {
        let mut entry = Entry::read(PropSpec::new(names[i], ValueType::Bool));
        entry.access = Access::Set(i);
        if i >= 2 {
            entry.spec.ty = ValueType::Number;
            entry.constraint = Constraint::Number {
                min: 0.0,
                max: 49.0_f64.next_down(),
            };
        }
        entries[i] = entry;
        i += 1;
    }
    entries
};

pub(crate) struct Settings {
    sheet: settings::Settings,
    print: Print,
}

impl Settings {
    pub(crate) fn load(
        sheet: settings::Settings,
        request: Option<&str>,
        read: impl FnOnce() -> Result<Print>,
    ) -> Result<Self> {
        let print = if request.is_none_or(|key| TABLE.lookup(key).is_some()) {
            // A malformed optional print block must not break an existing
            // sheet listing. An explicit property read retains its error.
            match read() {
                Err(error)
                    if request.is_none()
                        && matches!(
                            error.code(),
                            Code::CorruptFile | Code::UnsupportedCapability
                        ) =>
                {
                    Print::default()
                },
                other => other?,
            }
        } else {
            Print::default()
        };
        Ok(Self { sheet, print })
    }

    pub(crate) fn value(&self, index: usize) -> Option<Value<'static>> {
        match SHEET.get(index)?.name {
            "header" => self
                .print
                .header
                .clone()
                .map(|s| Value::Text(Cow::Owned(s))),
            "footer" => self
                .print
                .footer
                .clone()
                .map(|s| Value::Text(Cow::Owned(s))),
            "orientation" => self
                .print
                .landscape
                .map(|wide| Value::Token(if wide { "landscape" } else { "portrait" })),
            _ => self.sheet.value(index),
        }
    }
}

pub(crate) fn fit(text: &str) -> Option<(u32, u32)> {
    let (w, h) = text.split_once(['x', 'X'])?;
    let count = |n: &str| n.parse::<u32>().ok().filter(|&n| n <= 32767);
    Some((count(w)?, count(h)?))
}

pub(crate) fn take<'a>(
    props: &Props<'a>,
    format: FileFormat,
) -> Result<(Option<settings::Change>, Print, Props<'a>)> {
    let (change, rest) = settings::take(props, format)?;
    let mut print = Print::default();
    let mut seen = [false; 3];
    for (key, value) in rest.iter() {
        let Some((i, entry)) = TABLE.lookup(key.as_str()) else {
            continue;
        };
        if std::mem::replace(&mut seen[i], true) {
            return Err(
                Error::new(Code::InvalidArgument, "duplicate worksheet print property")
                    .with_property_wire(entry.spec.name)
                    .with_format(format),
            );
        }
        entry
            .prepare(Operation::Set, value, |setter, scalar| {
                let invalid = || Error::new(Code::InvalidValue, "invalid worksheet print value");
                match setter {
                    Setter::Orientation => {
                        let Some(Scalar::Token(token)) = scalar else {
                            return Err(invalid());
                        };
                        if value.as_text().is_some_and(|s| s != token) {
                            return Err(invalid());
                        }
                        print.landscape = Some(token == "landscape");
                    },
                    Setter::Header | Setter::Footer => {
                        let text = match scalar {
                            Some(Scalar::Text(text)) if Print::valid_text(text) => text.to_owned(),
                            None => String::new(),
                            _ => return Err(invalid()),
                        };
                        if matches!(setter, Setter::Header) {
                            print.header = Some(text);
                        } else {
                            print.footer = Some(text);
                        }
                    },
                }
                Ok(())
            })
            .map_err(|e| e.with_property_wire(entry.spec.name).with_format(format))?;
    }
    if print.is_empty() {
        return Ok((change, print, rest));
    }
    #[cfg(feature = "xlsx")]
    if format == FileFormat::Xlsx {
        let mut remaining = rest;
        remaining.retain(&mut |key, _| TABLE.lookup(key).is_none());
        return Ok((Some(change.unwrap_or_default()), print, remaining));
    }
    #[cfg(feature = "xlsb")]
    if format == FileFormat::Xlsb
        && change.is_none()
        && rest.iter().any(|(key, _)| {
            crate::format::xlsb::LAYOUT_TABLE
                .lookup(key.as_str())
                .is_some()
        })
    {
        // Apply the other page fields before orientation so the second
        // edit sees the same newly inserted page setup record.
        let mut layout = Props::new();
        for (key, value) in rest.iter() {
            if TABLE.lookup(key.as_str()).is_none() {
                layout.push(key.clone(), value.clone());
            }
        }
        return Ok((Some(settings::Change::default()), print, layout));
    }
    if change.is_some() || seen.into_iter().filter(|&assigned| assigned).count() != rest.len() {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "set worksheet print settings separately from other sheet properties",
        )
        .with_format(format));
    }
    Ok((Some(settings::Change::default()), print, Props::new()))
}

pub(crate) fn check_limits(
    print: &Print,
    count: usize,
    limits: &crate::transaction::SemanticLimits,
    format: FileFormat,
) -> Result<()> {
    if print.is_empty() {
        return Ok(());
    }
    let orientation = match print.landscape {
        Some(true) => "landscape",
        Some(false) => "portrait",
        None => "",
    };
    let bytes = size_of::<Print>()
        .saturating_add(orientation.len())
        .saturating_add(print.header.as_ref().map_or(0, String::len))
        .saturating_add(print.footer.as_ref().map_or(0, String::len));
    let observed = count.saturating_mul(bytes);
    if observed > limits.max_staged_bytes() {
        return Err(Error::from(crate::transaction::Error::Limit {
            kind: crate::transaction::LimitKind::StagedBytes,
            observed,
            maximum: limits.max_staged_bytes(),
        })
        .with_format(format));
    }
    Ok(())
}
