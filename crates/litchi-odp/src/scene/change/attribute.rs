//! Edit attributes of existing drawing objects.
use super::{Attribute, Object, ObjectKind, ObjectRef, Planner, Result, StartTag, unsupported};

fn zero_coordinate(raw: &str) -> bool {
    let raw = raw.trim();
    raw == "0" || litchi_odf_common::value::parse_length(raw).is_ok_and(|v| v.value() == 0.0)
}

impl<'a> Planner<'a> {
    pub(super) fn set_attribute(
        &mut self,
        reference: &ObjectRef,
        attribute: Attribute,
        value: Option<&str>,
    ) -> Result<()> {
        let object = self.object(reference)?;
        let (prefix, local, current) = match attribute {
            Attribute::Placeholder => {
                let p = self.prefix(self.scene.prefixes.presentation.as_ref(), "presentation")?;
                if object.kind() != ObjectKind::Frame || object.story().is_none() {
                    return Err(unsupported("only a text frame accepts a placeholder role"));
                }
                if object.class() != value
                    && object.style_name().is_none()
                    && let Some(role) = value
                {
                    let name = self.role_style(reference.page, role)?;
                    self.tag(&object.start_tag, format!("{p}:style-name"), Some(name));
                }
                if object.class() != value && object.placeholder().is_none() {
                    self.tag(
                        &object.start_tag,
                        format!("{p}:placeholder"),
                        Some("false".into()),
                    );
                }
                (p, "class", object.class())
            },
            Attribute::ZIndex => (
                self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?,
                "z-index",
                object.z_index(),
            ),
            Attribute::Name => (
                self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?,
                "name",
                object.name.as_deref(),
            ),
            Attribute::Transform => {
                if value.is_some() {
                    for (local, old) in [("x", object.x()), ("y", object.y())] {
                        if old.is_some() {
                            let svg = self.svg_prefix(object)?;
                            self.tag(&object.start_tag, format!("{svg}:{local}"), None);
                        }
                    }
                }
                let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
                (draw, "transform", object.transform())
            },
            Attribute::MirrorHorizontal | Attribute::MirrorVertical => {
                let tag = super::super::parts::shape_geometry(self.xml, object)
                    .ok_or_else(|| unsupported("only a custom shape can be mirrored"))?;
                let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
                let vertical = attribute == Attribute::MirrorVertical;
                let local = ["mirror-horizontal", "mirror-vertical"][usize::from(vertical)];
                self.tag(&tag, format!("{draw}:{local}"), value.map(str::to_owned));
                return Ok(());
            },
            geometry => {
                if matches!(object.kind, ObjectKind::Line | ObjectKind::Connector) {
                    return Err(unsupported(
                        "ODP lines and connectors are placed by their end points",
                    ));
                }
                let Some(position) = value else {
                    return Err(unsupported("ODP object geometry cannot be removed"));
                };
                let staged = self
                    .tags
                    .get(&object.start_tag.start)
                    .and_then(|(_, changes)| {
                        changes
                            .iter()
                            .find(|(name, _)| name.ends_with(":transform"))
                    })
                    .map(|(_, value)| value.as_deref());
                if matches!(geometry, Attribute::X | Attribute::Y)
                    && let Some(transform) = object.transform()
                    && (transform.contains("translate") || transform.contains("rotate"))
                    // A second axis in this splice must see the first staged
                    // axis or the removal of the transform.
                    && let Some(current) = staged.unwrap_or(Some(transform))
                {
                    let axis = usize::from(geometry == Attribute::Y);
                    let value = position;
                    let updated =
                        if let Some((before, mut xy, after)) = super::super::translation(current) {
                            if xy[axis] == value {
                                return Ok(());
                            }
                            xy[axis] = value;
                            format!("{before}{} {}{after}", xy[0], xy[1])
                        } else if current.contains("rotate")
                            && !current.contains("translate")
                            && object.x().is_none_or(zero_coordinate)
                            && object.y().is_none_or(zero_coordinate)
                        {
                            // Only nonzero SVG coordinates contribute a rotated offset.
                            let mut xy = [object.x().unwrap_or("0cm"), object.y().unwrap_or("0cm")];
                            xy[axis] = value;
                            format!("{current} translate ({} {})", xy[0], xy[1])
                        } else {
                            return Err(unsupported(
                                "the ODP transform has no unambiguous translation to edit",
                            ));
                        };
                    let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
                    self.tag(
                        &object.start_tag,
                        format!("{draw}:transform"),
                        Some(updated),
                    );
                    return Ok(());
                }
                let (local, current) = match geometry {
                    Attribute::X => ("x", object.x.as_deref()),
                    Attribute::Y => ("y", object.y.as_deref()),
                    Attribute::Width => ("width", object.width.as_deref()),
                    _ => ("height", object.height.as_deref()),
                };
                (self.svg_prefix(object)?, local, current)
            },
        };
        let key = format!("{prefix}:{local}");
        // The value of the source replaces another one staged before.
        let staged = self
            .tags
            .get(&object.start_tag.start)
            .is_some_and(|(_, changes)| changes.iter().any(|(name, _)| *name == key));
        let value = if attribute == Attribute::ZIndex
            && let (Some(old), Some(new)) = (current, value)
            && let Ok(index) = old.trim().parse::<i64>()
            && new.trim().parse() == Ok(index)
        {
            current
        } else {
            value
        };
        if current != value || staged {
            self.tag(&object.start_tag, key, value.map(str::to_owned));
        }
        Ok(())
    }

    pub(super) fn svg_prefix(&self, object: &Object) -> Result<&'a str> {
        match self.scene.prefixes.svg.as_deref() {
            Some(svg) => Ok(svg),
            None => StartTag::parse(&self.xml[object.start_tag.clone()])?
                .prefix_of(litchi_odf_common::namespace::SVGNS)
                .ok_or_else(|| unsupported("the frame has no SVG namespace binding")),
        }
    }
}
