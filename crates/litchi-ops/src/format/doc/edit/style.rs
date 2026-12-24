//! Direct properties of a DOC paragraph or character style.

use super::super::{Doc, Nav, WriteCommit, marks_write, node::Item, parts, spec};
use super::{Assignment, Format, conflict, invalid, limit, run};
use crate::batch::{DocSkip as Skip, DocStyleChange as StyleChange};
use crate::error::{Code, Error, Result};
use crate::props::{Key, Props};
use crate::transaction::{DocReport as Report, LimitKind, SemanticLimits};
use crate::{NewNode, TargetArg};
use litchi_core::selector::{Path, Step};
use litchi_doc::body_text::{CharacterValue, StyleEdits, StyleUpdate};
use litchi_doc::parts::styles::StyleKind;
use std::collections::HashMap;

fn unsupported(props: &Props<'_>, key: &str) -> Error {
    run::refused(
        props,
        key,
        match key {
            "name" | "id" => {
                "use a unique DOC style name without commas, at most 253 UTF-16 units including aliases"
            },
            "basedOn" => {
                "the parent must be a style of the same kind and cannot create an inheritance cycle"
            },
            "linked" => "link an available paragraph and character style, or use none to unlink",
            "next" => "the next style must be a paragraph style",
            "caps" | "smallcaps" | "strike" | "dstrike" => {
                "disable the conflicting text effect first"
            },
            _ => "this DOC style cannot store the requested property",
        },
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
        let mut edit = self.native_edit(limits)?;
        let mut group = edit.styles()?;
        let names = Names::new(group.sheet());
        assign(&mut group, &names, index, props, limits)?;
        group.finish()?;
        self.publish(edit, props.len(), limits)
    }
}

fn assign(
    group: &mut StyleEdits<'_>,
    names: &Names,
    index: u16,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<bool> {
    limit(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    limit(LimitKind::Operations, props.len(), limits.max_operations())?;
    let sheet = group.sheet();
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
                if original.is_none_or(|s| s.name != new)
                    && names.lookup(new).is_some_and(|v| v != index)
                {
                    return Err(unsupported(props, spec.name));
                }
                if spec.name == "name" {
                    update.name = Some(new);
                }
            },
            "basedOn" | "next" | "linked" => {
                if spec.name == "linked"
                    && value
                        .as_text()
                        .is_some_and(|t| t.is_empty() || t.eq_ignore_ascii_case("none"))
                {
                    update.linked = Some(0);
                    continue;
                }
                let target = text()?;
                let Some(other) = names.lookup(target) else {
                    if spec.name == "next"
                        && kind == StyleKind::Paragraph
                        && (id == Some(target)
                            || props.get(Key::wire("name")).and_then(|v| v.as_text())
                                == Some(target))
                    {
                        update.next = Some(index);
                        continue;
                    }
                    return Err(run::unsupported(
                        name,
                        "the referenced DOC style does not exist",
                    ));
                };
                if other == 0 && spec.name == "linked" {
                    return Err(unsupported(props, "linked"));
                }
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
                let wire = if spec.name == "font" {
                    "font.latin"
                } else if spec.name == "leftIndent" {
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
        update.alias = id.filter(|&s| !name.chars().filter(|c| c.is_alphanumeric()).eq(s.chars()));
    }
    fn wire<'a>(props: &Props<'_>, key: &'a str) -> &'a str {
        match key {
            "font.latin" if props.get(Key::wire("font")).is_some() => "font",
            "indent" => "leftIndent",
            _ => key,
        }
    }
    let assignment = Assignment::parse(&formatting, false).map_err(|e| {
        let Some(key) = e.property() else { return e };
        if matches!(
            e.code(),
            Code::UnsupportedCapability | Code::UnsupportedProperty
        ) {
            run::refused(props, wire(props, key.as_str()), e.message())
        } else {
            e.with_property_wire(wire(props, key.as_str()))
        }
    })?;
    let mut values = Vec::new();
    for format in &assignment.formats {
        let value = format.style_value()?;
        if let CharacterValue::Font(face)
        | CharacterValue::HighAnsiFont(face)
        | CharacterValue::ScriptFont(_, face) = value
        {
            group.register_font(face).map_err(|error| {
                let e = Error::from(error);
                if e.code() == Code::DocumentProtected {
                    e
                } else {
                    unsupported(props, wire(props, value.property().wire_name()))
                }
            })?;
        }
        values.push(value);
    }
    update.character = &values;
    update.paragraph = &assignment.layout;
    group.stage(index, &update).map_err(|error| {
        if let Some(key) = group.property() {
            unsupported(props, wire(props, key))
        } else {
            Error::from(error)
        }
    })
}

// The name lookup is separate from ids because a canonical id always
// wins over a display name or alias. Index each new style as it is added.
struct Names {
    ids: HashMap<String, u16>,
    // How many styles derive the same id before it is made unique.
    bases: HashMap<String, usize>,
    labels: HashMap<String, u16>,
}

impl Names {
    fn new(sheet: &litchi_doc::StyleSheet) -> Self {
        let mut names = Self {
            ids: HashMap::new(),
            bases: HashMap::new(),
            labels: HashMap::new(),
        };
        let ids = parts::style_ids(Some(sheet));
        for (style, id) in sheet.styles().iter().zip(ids) {
            let Some(style) = style else { continue };
            names.ids.insert(id.into(), style.index);
            *names.bases.entry(parts::base_id(style)).or_default() += 1;
            names.labels(style);
        }
        names
    }
    // Follow a rename or removal. Only a style whose id no other style
    // competes for can be replaced alone.
    fn replace(&mut self, old: &litchi_doc::StyleDefinition, sheet: &litchi_doc::StyleSheet) {
        let new = sheet.get(old.index);
        let before = parts::base_id(old);
        let after = new.map(parts::base_id);
        if self.ids.get(&before) != Some(&old.index)
            || self.bases.get(&before) != Some(&1)
            || self.ids.contains_key(&format!("{before}_"))
            || after
                .as_ref()
                .is_some_and(|id| id.is_empty() || self.ids.contains_key(id))
        {
            *self = Self::new(sheet);
            return;
        }
        self.ids.remove(&before);
        self.bases.remove(&before);
        for label in std::iter::once(&old.name).chain(&old.aliases) {
            if self.labels.get(label) == Some(&old.index) {
                self.labels.remove(label);
            }
        }
        if let (Some(style), Some(id)) = (new, after) {
            self.ids.insert(id.clone(), style.index);
            self.bases.insert(id, 1);
            self.labels(style);
        }
    }
    fn labels(&mut self, s: &litchi_doc::StyleDefinition) {
        for label in std::iter::once(&s.name).chain(&s.aliases) {
            self.labels.entry(label.clone()).or_insert(s.index);
        }
    }
    fn lookup(&self, name: &str) -> Option<u16> {
        self.ids
            .get(name)
            .or_else(|| self.labels.get(name))
            .copied()
    }
}

// Assign one item. In warning mode drop each property the style refuses and
// assign the others, as the dispatcher does for a command of its own.
fn assign_skipping(
    group: &mut StyleEdits<'_>,
    names: &Names,
    index: u16,
    props: &Props<'_>,
    limits: &SemanticLimits,
    skip: Option<Skip>,
) -> Result<(bool, Vec<Error>)> {
    let mut warnings = Vec::new();
    let mut rest = None;
    loop {
        let props = rest.as_ref().unwrap_or(props);
        if !warnings.is_empty() && props.is_empty() && group.sheet().get(index).is_some() {
            return Ok((false, warnings));
        }
        let error = match assign(group, names, index, props, limits) {
            Ok(changed) => return Ok((changed, warnings)),
            Err(error) => error,
        };
        let Some(next) = skip.and_then(|skip| skip(props, &error)) else {
            return Err(error);
        };
        warnings.push(error);
        rest = Some(next);
    }
}

impl Doc {
    /// Stage the longest prefix of style commands and publish it at once.
    /// None asks for each item to be applied alone.
    pub(crate) fn style_group(
        &self,
        items: &[crate::BatchItem<'_>],
        limits: &SemanticLimits,
        skip: Option<Skip>,
        report: &mut Report<'_>,
    ) -> Option<(Option<WriteCommit>, usize)> {
        self.check_source_for_write().ok()?;
        let mut items = items;
        loop {
            let mut edit = self.native_edit(limits).ok()?;
            let mut group = edit.styles().ok()?;
            let mut names = Names::new(group.sheet());
            let mut done = Vec::new();
            let mut again = false;
            for item in items {
                let Some(change) = item.doc_style_change() else {
                    break;
                };
                let (index, props) = match change {
                    StyleChange::Add(props) => (group.sheet().header().style_count, props),
                    StyleChange::Set(id, props) => {
                        let Some(index) = names.lookup(id) else {
                            break;
                        };
                        (index, props)
                    },
                    StyleChange::Remove(id) => {
                        let Some(index) = names.lookup(id) else {
                            break;
                        };
                        let old = group.sheet().get(index).cloned()?;
                        if group.remove(index).is_err() {
                            break;
                        }
                        names.replace(&old, group.sheet());
                        done.push((true, None, Vec::new()));
                        continue;
                    },
                };
                let adding = matches!(change, StyleChange::Add(_));
                let old = props
                    .get(Key::wire("name"))
                    .and_then(|_| group.sheet().get(index).cloned());
                let Ok((changed, warnings)) =
                    assign_skipping(&mut group, &names, index, props, limits, skip)
                else {
                    // A font is registered before its style is staged. Repeat
                    // the items before the refused one without that font.
                    again = props.iter().any(|(k, _)| {
                        k.as_str()
                            .get(..4)
                            .is_some_and(|s| s.eq_ignore_ascii_case("font"))
                    });
                    break;
                };
                let path = if adding {
                    let style = group.sheet().get(index)?;
                    let mut id = parts::base_id(style);
                    *names.bases.entry(id.clone()).or_default() += 1;
                    if id.is_empty() || names.ids.contains_key(&id) {
                        id.push_str(&index.to_string());
                        while names.ids.contains_key(&id) {
                            id.push('_');
                        }
                    }
                    names.ids.insert(id.clone(), index);
                    names.labels(style);
                    Some(Path::from_steps([Step::new("styles"), Step::new(id)]))
                } else {
                    // A rename can change ids disambiguated by slot.
                    if let Some(old) = old.filter(|_| changed) {
                        names.replace(&old, group.sheet());
                    }
                    None
                };
                done.push((changed, path, warnings));
            }
            let count = done.len();
            if count == 0 {
                return Some((None, 0));
            }
            if again {
                items = &items[..count];
                continue;
            }
            group.finish().ok()?;
            let commit = self.publish(edit, count, limits).ok()?;
            self.check_source_for_write().ok()?;
            for (changed, path, warnings) in done {
                report(changed, path, warnings);
            }
            return Some((Some(commit), count));
        }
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
            Self::Font(v) | Self::Ascii(v) => V::Font(v),
            Self::HighAnsi(v) => V::HighAnsiFont(v),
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
