//! Playback and source inputs shared by the three media paths.
use super::{
    Kind, LengthSpec, PropSpec, ShapeSetter, ValueType, length, raw, same_name, set_only,
    shape_write_entries,
};
use crate::registry::{Access, Alias, Constraint, Table};

/// A media frame: a picture frame playing a movie (`video`) or
/// a sound (`audio`); `media` names both.
pub(super) const MEDIA_PROPS: &[PropSpec] = &[
    raw("id", ValueType::Int),
    PropSpec::new("name", ValueType::Text),
    length("x", LengthSpec::POSITION),
    length("y", LengthSpec::POSITION),
    length("width", LengthSpec::EXTENT),
    length("height", LengthSpec::EXTENT),
    PropSpec::new("alt", ValueType::Text),
    PropSpec::new("zorder", ValueType::Int),
    PropSpec::new("mediaType", ValueType::Text),
    PropSpec::new("linked", ValueType::Bool),
    PropSpec::new("target", ValueType::Text),
    PropSpec::new("autoPlay", ValueType::Bool),
    PropSpec::new("volume", ValueType::Number),
    PropSpec::new("loop", ValueType::Bool),
    PropSpec::new("rewind", ValueType::Bool),
    PropSpec::new("hide", ValueType::Bool),
    PropSpec::new("playAcrossSlides", ValueType::Bool),
    PropSpec::new("stopAfterSlides", ValueType::Int),
];

const COUNT: usize = MEDIA_PROPS.len() + 2;
pub(in crate::format::ppt) static MEDIA_FRAME: Table<ShapeSetter, COUNT, 2> = {
    let mut entries = shape_write_entries::<COUNT>(MEDIA_PROPS, Kind::Media);
    let mut i = 0;
    while i < COUNT {
        if i >= MEDIA_PROPS.len() {
            let name = if i == MEDIA_PROPS.len() {
                "src"
            } else {
                "poster"
            };
            entries[i] = set_only(PropSpec::new(name, ValueType::Text), ShapeSetter::Source);
            entries[i].constraint = Constraint::NotEmpty;
        } else if i >= 11 {
            entries[i].access = Access::Set(ShapeSetter::Source);
            if same_name(entries[i].spec.name, "volume") {
                entries[i].constraint = Constraint::Number { min: 0., max: 100. };
            }
            if same_name(entries[i].spec.name, "stopAfterSlides") {
                entries[i].constraint = Constraint::Int { min: 0, max: 999 };
            }
        }
        if let Access::Set(setter) = entries[i].access
            && !matches!(setter, ShapeSetter::Order)
        {
            entries[i].access = Access::SetAndAdd(setter);
        }
        i += 1;
    }
    Table::new(
        entries,
        [
            Alias::of(&entries, "path", "src"),
            Alias::of(&entries, "autoStart", "autoPlay"),
        ],
    )
};
