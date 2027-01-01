//! Properties supplied with a structural edit apply to one element.
use super::tracked::{Action, Insertion, revision};
use super::{Docx, Kind, PathArg, Props, Result, resolve_path};
use crate::format::docx::spec::{
    CELL_REGISTRY, HYPERLINK_REGISTRY, PARAGRAPH_REGISTRY, ROW_REGISTRY, RUN_REGISTRY,
    TABLE_REGISTRY,
};
use crate::{Code, Error};

impl Docx {
    pub(crate) fn check_move_props(&self, path: &PathArg<'_>, props: &Props<'_>) -> Result<()> {
        if props.len() >= 2 {
            check(resolve_path(self, path)?.kind, props)?;
        }
        if let Some((key, _)) = props.iter().find(|(k, _)| revision(k.as_str())) {
            // Validate malformed metadata before reporting a tracking limitation.
            Insertion::parse_for(props, Action::Set)?;
            return Err(Error::new(
                Code::UnsupportedProperty,
                "omit revision properties on move. To track a paragraph or table transfer between stories, turn on Track Changes first",
            )
            .with_property_wire(key.as_str()));
        }
        Ok(())
    }
}

pub(super) fn check(kind: Kind, props: &Props<'_>) -> Result<()> {
    let mut seen = std::collections::HashSet::new();
    for (key, _) in props.iter() {
        let wire = key.as_str();
        let name = match kind {
            Kind::Paragraph => PARAGRAPH_REGISTRY.lookup(wire),
            Kind::Run => RUN_REGISTRY.lookup(wire),
            Kind::Table => TABLE_REGISTRY.lookup(wire),
            Kind::Row => ROW_REGISTRY.lookup(wire),
            Kind::Cell => CELL_REGISTRY.lookup(wire),
            Kind::Hyperlink => HYPERLINK_REGISTRY.lookup(wire),
            _ => None,
        }
        .map_or(wire, |(_, entry)| entry.spec.name);
        if !seen.insert(name.to_ascii_lowercase()) {
            return Err(
                Error::new(Code::InvalidValue, "specify each property only once")
                    .with_property_wire(wire),
            );
        }
    }
    Ok(())
}
