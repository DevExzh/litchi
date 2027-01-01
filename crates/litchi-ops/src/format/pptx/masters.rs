//! Slide master and slide layout writes.
//!
//! - `set /slidemaster[N] name=...` and `set /slidemaster[N]/slidelayout[M]
//!   name=...` (or `/slidelayout[M]`) rename the master or layout
//!   (`p:cSld/@name`); slides stay bound by relationship.
//! - `set` of `text` on a direct shape or placeholder of a master or layout
//!   (`/slidemaster[N]/placeholder[title]`, `/slidelayout[M]/shape[K]`)
//!   replaces its text, keeping the first run's formatting.
//!
//! The same shapes take the text and frame properties used on slides.
//! Source owners are promoted to an eager package, as for theme writes.

use litchi_core::Position;

use super::node::{Item, TreeContainer};
use super::spec::{LAYOUT_WRITE_TABLE, MASTER_WRITE_TABLE};
use super::structure::{bound, error};
use super::write::Commit;
use super::{Nav, Pptx};
use crate::registry::Operation;
use crate::target::TargetArg;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::Scalar;
use crate::{Code, Props, Result};

/// What a master or layout `set` changes.
enum Change {
    MasterName {
        master: usize,
        properties: Catalog,
    },
    LayoutName {
        master: usize,
        layout: usize,
        properties: Catalog,
    },
    Text {
        owner: TreeContainer,
        shape: Position,
        values: Box<super::write::ShapeValues>,
    },
}

fn owned_text(value: Option<Scalar<'_>>, limits: &SemanticLimits) -> Result<String> {
    let text = match value {
        Some(Scalar::Text(text) | Scalar::Token(text)) => text,
        _ => "",
    };
    bound(
        LimitKind::StagedBytes,
        text.len(),
        limits.max_staged_bytes(),
    )?;
    super::write::validate_text(text)?;
    Ok(text.to_owned())
}

#[derive(Default)]
struct Catalog {
    name: Option<String>,
    background: Option<litchi_pptx::opened::BackgroundEdit>,
}

impl Pptx {
    /// A `set` on a master, a layout, or a shape of either; `None` for
    /// other targets.
    pub(super) fn try_set_master(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        let Some(first) = path.path().steps().first() else {
            return Ok(None);
        };
        if !["slidemaster", "slidelayout"]
            .iter()
            .any(|name| first.name().eq_ignore_ascii_case(name))
        {
            return Ok(None);
        }
        let node = crate::path::resolve::get(&Nav::new(self), path)?;
        let change = match node.item() {
            Item::Master(master) => Change::MasterName {
                master: master.position as usize,
                properties: self.admit_catalog(&MASTER_WRITE_TABLE, props, limits)?,
            },
            Item::Layout(layout) => Change::LayoutName {
                master: layout.master as usize,
                layout: layout.position as usize,
                properties: self.admit_catalog(&LAYOUT_WRITE_TABLE, props, limits)?,
            },
            Item::Tree(tree) if tree.handle.parent().is_none() => {
                for (key, _) in props.iter() {
                    if key.as_str().eq_ignore_ascii_case("name")
                        || key.as_str().eq_ignore_ascii_case("alt")
                        || !super::write::request::body_key(key.as_str())
                    {
                        return Err(error(
                            Code::UnsupportedProperty,
                            "set text or frame formatting on this master or layout shape",
                        )
                        .with_property_wire(key.as_str()));
                    }
                }
                let values = super::write::admit_shape_props(props, limits)?;
                bound(
                    LimitKind::StagedBytes,
                    values.charge(),
                    limits.max_staged_bytes(),
                )?;
                Change::Text {
                    owner: tree.container,
                    shape: tree.handle.position(),
                    values: Box::new(values),
                }
            },
            Item::Tree(_) => {
                return Err(error(
                    Code::UnsupportedCapability,
                    "master and layout text writes require a direct shape",
                ));
            },
            _ => return Ok(None),
        };
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        drop(node);
        let source = self.editable_owner_for_write()?;
        let mut native = self.native_edit(&source, limits)?;
        match &change {
            Change::MasterName { master, properties } => {
                if let Some(name) = &properties.name {
                    native.set_master_name(Position::new(*master), name)?;
                }
                if let Some(bg) = &properties.background {
                    native
                        .set_master_background(Position::new(*master), None, bg)
                        .map_err(|e| super::background::edit_error(bg, e))?;
                }
            },
            Change::LayoutName {
                master,
                layout,
                properties,
            } => {
                if let Some(name) = &properties.name {
                    native.set_layout_name(Position::new(*master), Position::new(*layout), name)?;
                }
                if let Some(bg) = &properties.background {
                    native
                        .set_master_background(
                            Position::new(*master),
                            Some(Position::new(*layout)),
                            bg,
                        )
                        .map_err(|e| super::background::edit_error(bg, e))?;
                }
            },
            Change::Text {
                owner,
                shape,
                values,
            } => {
                let part = owner.select(&mut native)?;
                if let Some(text) = &values.text {
                    native.set_shape_text(part, shape.get(), text)?;
                }
                if !values.format.is_empty() {
                    use litchi_pptx::opened::{TextAssignment, TextTarget};
                    let edit = TextAssignment::new(
                        TextTarget::Shape { shape: *shape },
                        values.format.properties().with_empty_paragraph_mark(),
                    );
                    if let Err(cause) = native.set_text_properties(part, &[edit]) {
                        let error = super::write::shape_error(cause);
                        // An ambiguous list style can block a character assignment
                        // while the same placeholder still accepts frame changes.
                        if error.code() == Code::UnsupportedProperty
                            && error.property_wire().is_none()
                        {
                            let replacement = values.text.as_deref();
                            for (key, value) in props.iter() {
                                let mut one = Props::new();
                                one.push(key.reborrow(), value.reborrow());
                                let Ok(values) = super::write::admit_shape_props(&one, limits)
                                else {
                                    continue;
                                };
                                if values.format.is_empty() {
                                    continue;
                                }
                                let single = TextAssignment::new(
                                    edit.target(),
                                    values.format.properties().with_empty_paragraph_mark(),
                                );
                                let mut probe = self.native_edit(&source, limits)?;
                                let parent = owner.select(&mut probe)?;
                                if let Some(text) = replacement {
                                    probe.set_shape_text(parent, shape.get(), text)?;
                                }
                                if probe.set_text_properties(parent, &[single]).is_err() {
                                    return Err(error.with_property_wire(key.as_str()));
                                }
                            }
                        }
                        return Err(error);
                    }
                }
            },
        }
        Ok(Some(self.commit_native(source, native)?))
    }

    fn admit_catalog<const N: usize>(
        &self,
        table: &super::properties::Properties<(), N, 0>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Catalog> {
        let mut catalog = Catalog::default();
        for (key, value) in props.iter() {
            let (_, entry) = table
                .resolve(key.as_str())
                .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
            entry.prepare(Operation::Set, value, |(), value| {
                if entry.spec.name != "name" {
                    super::background::assign(
                        &mut catalog.background,
                        entry.spec.name,
                        value,
                        limits,
                    )?;
                } else if catalog.name.is_some() {
                    return Err(error(
                        Code::InvalidArgument,
                        "a property was assigned more than once",
                    )
                    .with_property_wire("name"));
                } else {
                    catalog.name = Some(owned_text(value, limits)?);
                }
                Ok(())
            })?;
        }
        if catalog.name.is_none() && catalog.background.is_none() {
            return Err(error(Code::MissingProperty, "nothing to set"));
        }
        Ok(catalog)
    }
}
