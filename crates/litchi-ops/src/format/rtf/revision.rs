//! Tracked changes share a document-wide ordinal across RTF stories.
use super::spec::prop;
use crate::node::{
    Value,
    spec::{Access, PropSpec},
};
use crate::value::{Tokens, ValueType};
use litchi_rtf::{
    Package,
    review::{ChangePlace, RevisionKind, TrackedChange, UnlistedChange},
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

pub(super) const fn kind(kind: RevisionKind) -> &'static str {
    match kind {
        RevisionKind::Insertion => "ins",
        RevisionKind::Deletion => "del",
        RevisionKind::MovedFrom => "moveFrom",
        RevisionKind::MovedTo => "moveTo",
        RevisionKind::FormatChange => "format",
    }
}

pub(super) fn author(file: &Package, index: Option<i32>) -> Option<&str> {
    let i = usize::try_from(index?).ok()?;
    Some(&file.raw().revision_authors().get(i)?.name)
}

pub(super) fn matches(file: &Package, change: &TrackedChange, key: &str, value: &str) -> bool {
    if key.eq_ignore_ascii_case("type") {
        kind(change.kind).eq_ignore_ascii_case(value)
    } else if key.eq_ignore_ascii_case("id") {
        change.move_tag() == Some(value)
    } else {
        key.eq_ignore_ascii_case("author") && author(file, change.author) == Some(value)
    }
}

pub(super) fn get<'a>(file: &'a Package, change: &'a TrackedChange, i: usize) -> Option<Value<'a>> {
    match i {
        0 => Some(Value::from(kind(change.kind))),
        1 => author(file, change.author).map(Value::from),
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

/// Name the changes that a review of all or filtered changes leaves behind.
pub(super) fn remaining(changes: &[UnlistedChange]) -> Option<crate::Error> {
    let first = changes.first()?;
    let count = changes.len();
    let mut places: Vec<_> = changes.iter().map(|change| change.place).collect();
    places.sort_unstable();
    let places: Vec<_> = places
        .chunk_by(|a, b| a == b)
        .map(|group| {
            let name = match group.first().unwrap_or(&first.place) {
                ChangePlace::Link => "links",
                ChangePlace::Field => "fields",
                ChangePlace::Equation => "equations",
                ChangePlace::TextBox => "text boxes",
                ChangePlace::Object => "embedded objects",
                ChangePlace::Comment => "comments",
                ChangePlace::ParagraphFormat => "paragraph formatting",
                ChangePlace::TableFormat => "table formatting",
                _ => "other text",
            };
            format!("{} in {name}", group.len())
        })
        .collect();
    let subject = if count == 1 {
        "tracked change stays"
    } else {
        "tracked changes stay"
    };
    Some(
        crate::Error::new(
            crate::Code::UnsupportedCapability,
            format!(
                "{count} {subject} in the document: {}. Review the rest in Word.",
                places.join(", ")
            ),
        )
        .with_format(litchi_core::FileFormat::Rtf),
    )
}
