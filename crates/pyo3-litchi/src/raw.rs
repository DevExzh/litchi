//! The raw layer's Python arguments.

use litchi::raw::{NewPart, PartType as RawPartType};

use crate::enums::PartType;
use crate::errors::Failure;
use litchi::Code;

/// `File.add_part`'s part: a typed part, or a custom one with its content
/// type, relationship, payload and name.
pub(crate) fn new_part(
    kind: Option<PartType>,
    content_type: Option<String>,
    relationship: Option<String>,
    data: Option<Vec<u8>>,
    name: Option<String>,
) -> Result<NewPart, Failure> {
    match kind {
        Some(kind) => {
            let part = kind
                .value()
                .parse::<RawPartType>()
                .map(NewPart::of_type)
                .map_err(|error| Failure::read(&error))?;
            Ok(match name {
                Some(name) => part.named(name),
                None => part,
            })
        },
        None => {
            let missing = |what: &'static str| Failure::new(Code::MissingArgument, what);
            let part = NewPart::new(
                content_type.ok_or_else(|| missing("a custom part needs content_type"))?,
                relationship.ok_or_else(|| missing("a custom part needs relationship"))?,
                data.ok_or_else(|| missing("a custom part needs data"))?,
            );
            Ok(part.named(name.ok_or_else(|| missing("a custom part needs name"))?))
        },
    }
}
