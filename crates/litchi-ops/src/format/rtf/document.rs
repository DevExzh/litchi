//! The document root reads the same information-group members it edits.

use litchi_rtf::edit::{InfoNumber, InfoText, InfoTime};
use litchi_rtf::metadata::Info;

use crate::node::{Value, spec::PropSpec};
use crate::value::ValueType;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Member {
    Text(InfoText),
    Keywords,
    Time(InfoTime),
    Number(InfoNumber),
}

pub(super) static KEYS: [(&str, Member); 12] = [
    ("title", Member::Text(InfoText::Title)),
    ("author", Member::Text(InfoText::Author)),
    ("subject", Member::Text(InfoText::Subject)),
    ("keywords", Member::Keywords),
    ("description", Member::Text(InfoText::DocumentComment)),
    ("category", Member::Text(InfoText::Category)),
    ("lastModifiedBy", Member::Text(InfoText::Operator)),
    ("revisionNumber", Member::Number(InfoNumber::Version)),
    ("created", Member::Time(InfoTime::Creation)),
    ("modified", Member::Time(InfoTime::Revision)),
    ("extended.manager", Member::Text(InfoText::Manager)),
    ("extended.company", Member::Text(InfoText::Company)),
];

pub(super) static PROPS: [PropSpec; KEYS.len()] = {
    let mut props = [PropSpec::new("", ValueType::Text); KEYS.len()];
    let mut i = 0;
    while i < KEYS.len() {
        props[i].name = KEYS[i].0;
        props[i].access.set = true;
        props[i].admission.clear = true;
        if matches!(KEYS[i].1, Member::Keywords) {
            props[i].ty = ValueType::List;
        }
        i += 1;
    }
    props
};

pub(super) fn text<'a>(info: &'a Info<'_>, member: InfoText) -> Option<&'a str> {
    let value = match member {
        InfoText::Title => &info.title,
        InfoText::Author => &info.author,
        InfoText::Subject => &info.subject,
        InfoText::DocumentComment => &info.document_comment,
        InfoText::Category => &info.category,
        InfoText::Operator => &info.operator,
        InfoText::Manager => &info.manager,
        InfoText::Company => &info.company,
        _ => return None,
    };
    value.as_deref()
}

pub(super) fn get<'a>(info: &'a Info<'_>, index: usize) -> Option<Value<'a>> {
    match KEYS.get(index)?.1 {
        Member::Text(member) => text(info, member).map(Value::from),
        Member::Keywords => {
            let items = litchi_core::metadata::keywords::split(info.keywords.as_deref()?);
            (!items.is_empty()).then_some(Value::from(items))
        },
        Member::Number(InfoNumber::Version) => Some(Value::from(info.version?.to_string())),
        Member::Time(time) => {
            let raw = match time {
                InfoTime::Creation => info.creation_timestamp,
                InfoTime::Revision => info.revision_timestamp,
                _ => return None,
            };
            let clock = super::timestamp_to_naive(raw)?.assume_utc();
            Some(Value::from(format!("{clock:.0}")))
        },
        _ => None,
    }
}
