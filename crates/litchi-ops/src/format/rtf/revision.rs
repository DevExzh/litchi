//! Tracked changes share a document-wide ordinal across RTF stories.
use super::spec::prop;
use crate::node::{
    Value,
    spec::{Access, PropSpec},
};
use crate::value::{Tokens, ValueType};
use litchi_rtf::{
    Package,
    review::{RevisionKind, TrackedChange},
};

static ACTION: Tokens = Tokens::new("revision action", &["accept", "reject"], &[]);
pub(super) static PROPS: &[PropSpec] = &[
    prop("type", ValueType::Text, Access::READ),
    prop("author", ValueType::Text, Access::READ),
    prop("date", ValueType::Text, Access::READ),
    prop("text", ValueType::Text, Access::READ),
    prop(
        "action",
        ValueType::Token(&ACTION),
        Access {
            get: false,
            set: true,
            add: false,
        },
    ),
];

fn kind(change: &TrackedChange) -> &'static str {
    match change.kind {
        RevisionKind::Insertion => "ins",
        RevisionKind::Deletion => "del",
        RevisionKind::MovedFrom => "moveFrom",
        RevisionKind::MovedTo => "moveTo",
        RevisionKind::FormatChange => "format",
    }
}

pub(super) fn author<'a>(file: &'a Package, change: &TrackedChange) -> Option<&'a str> {
    let i = usize::try_from(change.author?).ok()?;
    Some(&file.raw().revision_authors().get(i)?.name)
}

pub(super) fn matches(file: &Package, change: &TrackedChange, key: &str, value: &str) -> bool {
    if key.eq_ignore_ascii_case("type") {
        kind(change).eq_ignore_ascii_case(value)
    } else if key.eq_ignore_ascii_case("id") {
        change.move_tag() == Some(value)
    } else {
        key.eq_ignore_ascii_case("author") && author(file, change) == Some(value)
    }
}

pub(super) fn get<'a>(file: &'a Package, change: &'a TrackedChange, i: usize) -> Option<Value<'a>> {
    match i {
        0 => Some(Value::from(kind(change))),
        1 => author(file, change).map(Value::from),
        2 => {
            let n = change.date?;
            let time = litchi_core::metadata::WallTime {
                year: 1900 + ((n >> 20) & 511),
                month: ((n >> 16) & 15) as i8,
                day: ((n >> 11) & 31) as i8,
                hour: ((n >> 6) & 31) as i8,
                minute: (n & 63) as i8,
                second: 0,
                nanosecond: 0,
            }
            .unzoned()?;
            Some(Value::from(format!("{time:.0}")))
        },
        3 => Some(Value::from(change.text())),
        _ => None,
    }
}
