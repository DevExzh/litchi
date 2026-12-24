//! Direct properties of a DOC paragraph or character style.

use super::super::{Doc, Nav, WriteCommit, marks_write, node::Item, parts, spec};
use super::{Assignment, Format, conflict, invalid, limit, run};
use crate::error::{Code, Error, Result};
use crate::props::{Key, Props};
use crate::transaction::{LimitKind, SemanticLimits};
use crate::{NewNode, TargetArg};
use litchi_core::selector::{Path, Step};
use litchi_doc::body_text::{CharacterEffect, CharacterValue, StyleUpdate};
use litchi_doc::parts::styles::StyleKind;

fn unsupported(props: &Props<'_>, key: &str) -> Error {
    run::refused(
        props,
        key,
        "this DOC style cannot store the requested property",
    )
}

impl Doc {
    pub(super) fn style_target(&self, target: &TargetArg<'_>) -> Result<Option<u16>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        if !matches!(path.path().steps(),[root,_] if root.name().eq_ignore_ascii_case("styles")) {
            return Ok(None);
        }
        let node = crate::path::resolve::get(&Nav::new(self), path)?;
        Ok(match node.item() {
            Item::Style(i, _) => Some(*i),
            _ => None,
        })
    }

    pub(super) fn add_style(
        &self,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(WriteCommit, Path<'static>)> {
        if !matches!(node.placement(), None | Some(crate::Placement::End)) {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "DOC styles are appended to the stylesheet",
            ));
        }
        let sheet = self
            .reader()?
            .stylesheet()
            .ok_or_else(|| unsupported(node.props(), "name"))?;
        let index = sheet.header().style_count;
        let commit = self.write_style(index, node.props(), limits)?;
        let id = commit
            .after
            .style_id(index)
            .ok_or_else(|| unsupported(node.props(), "id"))?
            .to_owned();
        Ok((
            commit,
            Path::from_steps([Step::new("styles"), Step::new(id)]),
        ))
    }

    pub(super) fn write_style(
        &self,
        index: u16,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        limit(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        limit(LimitKind::Operations, props.len(), limits.max_operations())?;
        let sheet = self
            .reader()?
            .stylesheet()
            .ok_or_else(|| unsupported(props, "name"))?;
        let original = sheet.get(index);
        let adding = original.is_none();
        let mut update = StyleUpdate::default();
        let kind = if let Some(s) = original {
            s.kind
        } else {
            let kind = if let Some(value) = props.get(Key::wire("type")) {
                match marks_write::token(
                    value,
                    crate::value::ValueType::Token(&spec::STYLE_TYPE),
                    "type",
                )? {
                    "paragraph" => StyleKind::Paragraph,
                    "character" => StyleKind::Character,
                    _ => return Err(unsupported(props, "type")),
                }
            } else {
                StyleKind::Paragraph
            };
            update.create = Some(kind);
            kind
        };
        if props.is_empty() {
            return Err(Error::new(
                Code::InvalidArgument,
                "a DOC style requires properties",
            ));
        }
        let id = props.get(Key::wire("id")).and_then(|v| v.as_text());
        let mut formatting = Props::new();
        let mut seen = 0u128;
        for (key, value) in props.iter() {
            let name = key.as_str();
            let Some((i, spec)) = spec::STYLE_PROPS
                .iter()
                .enumerate()
                .find(|(_, s)| s.name.eq_ignore_ascii_case(name))
            else {
                return Err(unsupported(props, name));
            };
            if !(if adding {
                spec.access.add
            } else {
                spec.access.set
            }) || !matches!(kind, StyleKind::Paragraph | StyleKind::Character)
            {
                return Err(unsupported(props, name));
            }
            if seen & (1u128 << i) != 0 {
                return Err(conflict(name, name));
            }
            seen |= 1u128 << i;
            let text = || {
                value
                    .as_text()
                    .filter(|s| !s.trim().is_empty())
                    .ok_or_else(|| invalid("DOC styles require a non-empty name", spec.name))
            };
            match spec.name {
                "type" => {},
                "name" | "id" => {
                    let new = text()?;
                    if spec.name == "id" && !new.chars().all(|c| c.is_alphanumeric() || c == '_') {
                        return Err(unsupported(props, name));
                    }
                    if new.contains([',', '\0'])
                        || new.encode_utf16().count() > 253
                        || parts::find_style(self, new).is_some_and(|v| v != index)
                    {
                        return Err(unsupported(props, name));
                    }
                    if spec.name == "name" {
                        update.name = Some(new);
                    }
                },
                "basedOn" | "next" | "linked" => {
                    let target = text()?;
                    let Some(other) = parts::find_style(self, target) else {
                        if spec.name == "next"
                            && kind == StyleKind::Paragraph
                            && (id == Some(target)
                                || props.get(Key::wire("name")).and_then(|v| v.as_text())
                                    == Some(target))
                        {
                            update.next = Some(index);
                            continue;
                        }
                        return Err(unsupported(props, name));
                    };
                    match spec.name {
                        "basedOn" => update.based_on = Some(other),
                        "next" => update.next = Some(other),
                        _ => update.linked = Some(other),
                    }
                },
                _ => {
                    if kind == StyleKind::Character && i >= spec::STYLE_PARAGRAPH {
                        return Err(unsupported(props, name));
                    }
                    let wire = if spec.name == "leftIndent" {
                        "indent"
                    } else {
                        spec.name
                    };
                    formatting.push(Key::wire(wire), value.reborrow());
                },
            }
        }
        if adding {
            let name = update
                .name
                .or(id)
                .ok_or_else(|| invalid("a new DOC style needs a name or id", "name"))?;
            update.name = Some(name);
            // DOC has no separate id field. Keep a supplied identifier as
            // a Word alias when it differs from the derived identifier.
            update.alias =
                id.filter(|&s| !name.chars().filter(|c| c.is_alphanumeric()).eq(s.chars()));
        }
        update
            .validate_references(sheet, index)
            .map_err(|key| unsupported(props, key))?;
        let assignment = Assignment::parse(&formatting, false).map_err(|e| {
            let Some(key) = e.property() else { return e };
            if matches!(
                e.code(),
                Code::UnsupportedCapability | Code::UnsupportedProperty
            ) {
                run::refused(props, key.as_str(), e.message())
            } else {
                e
            }
        })?;
        let mut edit = self.native_edit(limits)?;
        let mut values = Vec::new();
        for format in &assignment.formats {
            let value = format.style_value()?;
            if let CharacterValue::Font(face) | CharacterValue::ScriptFont(_, face) = value {
                edit.register_fonts(&[face])
                    .map_err(|_| unsupported(props, value.property().wire_name()))?;
            }
            if let CharacterValue::Effect(effect, true) = value {
                use CharacterEffect as E;
                let opposite = match effect {
                    E::Strike => Some(E::DoubleStrike),
                    E::DoubleStrike => Some(E::Strike),
                    E::Caps => Some(E::SmallCaps),
                    E::SmallCaps => Some(E::Caps),
                    _ => None,
                };
                if let Some(other) = opposite
                    && values.contains(&CharacterValue::Effect(other, true))
                {
                    return Err(unsupported(props, effect.wire_name()));
                }
            }
            values.push(value);
        }
        update.character = &values;
        update.paragraph = &assignment.layout;
        edit.write_style(index, &update).map_err(|e| {
            if let Some((key, _)) = props.iter().next() {
                run::unsupported(key.as_str(), &e.to_string())
            } else {
                Error::from(e)
            }
        })?;
        self.publish(edit, props.len(), limits)
    }
}

impl Format {
    fn style_value(&self) -> Result<CharacterValue<'_>> {
        use CharacterValue as V;
        Ok(match self {
            Self::Bold(v) => V::Bold(*v),
            Self::Italic(v) => V::Italic(*v),
            Self::ComplexBold(v) => V::ComplexBold(*v),
            Self::ComplexItalic(v) => V::ComplexItalic(*v),
            Self::ComplexSize(v) => V::ComplexSize(*v),
            Self::ScriptFont(slot, name) => V::ScriptFont(*slot, name),
            Self::Character(v) => *v,
            Self::Spacing(v) => V::Spacing(*v),
            Self::Underline(v) => V::Underline(*v),
            Self::Effect(e, v) => V::Effect(*e, *v),

            Self::Size(v) => V::Size(*v),
            Self::Color(v) => V::Color(*v),
            Self::Font(v) => V::Font(v),
            _ => {
                return Err(run::unsupported(
                    self.run_only_key().unwrap_or("style"),
                    "unsupported DOC style setting",
                ));
            },
        })
    }
}

impl<'a> super::Node<'a> {
    pub(crate) fn style_sheet(&self) -> Result<Option<&'a litchi_doc::parts::styles::StyleSheet>> {
        Ok(self.doc.reader()?.stylesheet())
    }
    pub(crate) fn style_name(&self, index: u16) -> Option<&str> {
        self.doc.style_id(index)
    }
    pub(crate) fn styles_node(&self) -> Self {
        Self::top(
            self.doc,
            spec::Kind::Styles,
            Item::Bare,
            litchi_core::Position::new(0),
        )
    }
}

impl Assignment {
    pub(super) fn run_style_alias(
        &mut self,
        doc: &Doc,
        props: &Props<'_>,
        adding: bool,
    ) -> Result<()> {
        if let Some(value) = self.styles.first() {
            if self.styles.len() != 1 || self.run_style.is_some() {
                return Err(unsupported(props, "style"));
            }
            if super::resolve_style(doc, value, StyleKind::Character).is_err() {
                if adding {
                    return Err(unsupported(props, "style"));
                }
                return Ok(());
            }
            self.run_style = self.styles.pop();
        }
        Ok(())
    }
}
