//! Direct properties of a DOC paragraph or character style.

use super::super::{Doc, Nav, WriteCommit, marks_write, node::Item, parts, spec};
use super::{Assignment, Format, conflict, invalid, limit, run, skipping};
use crate::batch::{DocSkip as Skip, DocStyleChange as StyleChange};
use crate::error::{Code, Error, Result};
use crate::props::{Key, Props};
use crate::transaction::{DocReport as Report, LimitKind, SemanticLimits};
use crate::{NewNode, TargetArg};
use litchi_core::selector::{Path, Step};
use litchi_doc::body_text::{
    CharacterValue, ParagraphValue, StyleEdits, StyleSetting, StyleUpdate,
};
use litchi_doc::parts::styles::{StyleKind, StyleSheet};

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
        Ok((commit, style_path(id)))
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
    let mut settings = Vec::new();
    let mut layout = Vec::new();
    let mut direction = None;
    let mut seen = 0u128;
    for (key, value) in props.iter() {
        let name = key.as_str();
        let Some((i, spec)) = spec::STYLE_PROPS
            .iter()
            .enumerate()
            .find(|(_, s)| s.name.eq_ignore_ascii_case(name))
        else {
            if [
                "font.asciiTheme",
                "font.hAnsiTheme",
                "font.eaTheme",
                "font.csTheme",
            ]
            .iter()
            .any(|k| name.eq_ignore_ascii_case(k))
            {
                return Err(run::unsupported(
                    name,
                    "DOC styles store font names without theme references",
                ));
            }
            if name.eq_ignore_ascii_case("rtl") {
                return Err(run::unsupported(
                    name,
                    "Word excludes run direction from DOC styles. Use bidi for paragraph direction",
                ));
            }
            return Err(unsupported(props, name));
        };
        if spec.name == "highlight" {
            return Err(run::unsupported(
                name,
                "Word excludes highlighting from DOC styles",
            ));
        }
        if !(if adding {
            spec.access.add
        } else {
            spec.access.set
        }) || !matches!(kind, StyleKind::Paragraph | StyleKind::Character)
        {
            return Err(unsupported(props, name));
        }
        if kind == StyleKind::Character && i >= spec::STYLE_PARAGRAPH {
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
            "direction" | "bidi" => {
                if let Some(previous) = direction.replace(name) {
                    return Err(conflict(previous, name));
                }
                if value.is_null() {
                    settings.push(StyleSetting::ClearDirection);
                } else {
                    let rtl = if spec.name == "bidi" {
                        super::boolean(value, spec.name).map_err(|e| e.with_property_wire(name))?
                    } else {
                        marks_write::token(value, spec.ty, spec.name)? == "rtl"
                    };
                    layout.push(ParagraphValue::Flag(
                        litchi_doc::parts::pap::ParagraphFlag::RightToLeft,
                        rtl,
                    ));
                }
            },
            "snapToGrid" if value.is_null() => settings.push(StyleSetting::ClearSnapToGrid),
            "snapToGrid" => layout.push(ParagraphValue::SnapToGrid(
                super::boolean(value, spec.name).map_err(|e| e.with_property_wire(name))?,
            )),
            "lineSpacing" if value.is_null() => {
                if props.get(Key::wire("lineRule")).is_some() {
                    return Err(run::refused(
                        props,
                        "lineRule",
                        "a cleared lineSpacing cannot have a lineRule",
                    ));
                }
                settings.push(StyleSetting::ClearLineSpacing);
            },
            "vertAlign" if value.is_null() => settings.push(StyleSetting::ClearVerticalPosition),
            "shading" if value.is_null() => settings.push(StyleSetting::ClearShading),
            "qFormat" | "semiHidden" | "unhideWhenUsed" | "locked" => {
                let on = !value.is_null()
                    && super::boolean(value, spec.name).map_err(|e| e.with_property_wire(name))?;
                settings.push(match spec.name {
                    "qFormat" => StyleSetting::QuickFormat(on),
                    "semiHidden" => StyleSetting::SemiHidden(on),
                    "unhideWhenUsed" => StyleSetting::UnhideWhenUsed(on),
                    _ => StyleSetting::Locked(on),
                });
            },
            "uiPriority" => {
                // Word assigns 99 to styles without a priority. The extended
                // prefix always contains a value once present on a sheet.
                let n = if value.is_null() {
                    if sheet.header().stdf_size == 10 {
                        continue;
                    }
                    99
                } else {
                    marks_write::int(value, name)?
                };
                let n = u16::try_from(n).ok().filter(|&n| n <= 99).ok_or_else(|| {
                    invalid("uiPriority must be between 0 and 99", spec.name)
                        .with_property_wire(name)
                })?;
                settings.push(StyleSetting::Priority(n));
            },
            "name" | "id" => {
                let new = text()?;
                if spec.name == "id" && !new.chars().all(|c| c.is_alphanumeric() || c == '_') {
                    return Err(unsupported(props, name));
                }
                if original.is_none_or(|s| s.name != new)
                    && names.lookup(sheet, new).is_some_and(|v| v != index)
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
                let Some(other) = names.lookup(sheet, target) else {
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
    #[cold]
    #[inline(never)]
    fn wire<'a>(props: &Props<'_>, key: &'a str) -> &'a str {
        match key {
            "font.latin" if props.get(Key::wire("font")).is_some() => "font",
            "indent" => "leftIndent",
            _ => key,
        }
    }
    let mut assignment = Assignment::parse(&formatting, false).map_err(|e| {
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
    assignment.layout.extend(layout);
    let mut values = Vec::new();
    for format in &assignment.formats {
        let mut value = format.style_value()?;
        if let CharacterValue::Shading(mut shade) = value {
            // A bare colour changes only the fill, as in DOCX. A pattern
            // string supplies all three channels.
            if let Some(style) = group.sheet().get(index)
                && !props
                    .get(Key::wire("shading"))
                    .and_then(|v| v.as_text())
                    .is_some_and(|t| t.contains(';'))
            {
                let current = if kind == StyleKind::Paragraph {
                    style.paragraph_sprms().and_then(|b| {
                        litchi_doc::parts::pap::ParagraphProperties::from_sprm(b)
                            .ok()?
                            .shading
                    })
                } else {
                    group
                        .sheet()
                        .character_settings(index)
                        .and_then(|(p, _, _)| p.shading?.shading())
                };
                if let Some(current) = current {
                    shade.pattern = current.pattern;
                    shade.foreground_color = current.foreground_color;
                }
            }
            if kind == StyleKind::Paragraph {
                assignment.layout.push(ParagraphValue::Shading(shade));
                continue;
            }
            value = CharacterValue::Shading(shade);
        }
        if let CharacterValue::Font(face)
        | CharacterValue::HighAnsiFont(face)
        | CharacterValue::ScriptFont(_, face) = value
        {
            // It refuses only a name or a table that cannot hold the font.
            if group.register_font(face).is_err() {
                return Err(unsupported(
                    props,
                    wire(props, value.property().wire_name()),
                ));
            }
        }
        values.push(value);
    }
    update.character = &values;
    update.paragraph = &assignment.layout;
    group
        .stage_with_settings(index, &update, &settings)
        .map_err(|error| {
            if let Some(key) = group.property() {
                unsupported(props, wire(props, key))
            } else {
                Error::from(error)
            }
        })
}

#[inline(never)]
fn style_path(id: String) -> Path<'static> {
    Path::from_steps([Step::new("styles"), Step::new(id)])
}

// Current ids by slot. An id wins over a display name or alias.
struct Names(Vec<Box<str>>);

impl Names {
    fn new(sheet: &StyleSheet) -> Self {
        Self(parts::style_ids(Some(sheet)).into_vec())
    }

    fn lookup(&self, sheet: &StyleSheet, name: &str) -> Option<u16> {
        parts::find_in(sheet, &self.0, name)
    }

    // Follow a new, renamed or removed style, whose id derived from
    // `before`. Only a style whose id no other one competes for can change
    // alone; an id made unique is the one it competed for and its slot.
    fn update(&mut self, sheet: &StyleSheet, index: usize, before: &str) {
        let after = sheet.styles()[index]
            .as_ref()
            .map_or_else(String::new, parts::base_id);
        if index == self.0.len() {
            self.0.push(Box::default());
        }
        let competes = |id: &str| {
            !id.is_empty()
                && self.0.iter().enumerate().any(|(i, other)| {
                    i != index
                        && other.strip_prefix(id).is_some_and(|rest| {
                            rest.is_empty() || rest.trim_end_matches('_').parse() == Ok(i)
                        })
                })
        };
        if (after.is_empty() && sheet.styles()[index].is_some())
            || competes(before)
            || competes(&after)
        {
            *self = Self::new(sheet);
        } else {
            self.0[index] = after.into();
        }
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
        let mut edit = self.native_edit(limits).ok()?;
        let mut group = edit.styles().ok()?;
        let mut names = Names::new(group.sheet());
        let mut done = Vec::new();
        for item in items {
            let Some(change) = item.doc_style_change() else {
                break;
            };
            let (index, props) = match change {
                StyleChange::Defaults(props) => {
                    if props.len() > limits.max_operations() {
                        break;
                    }
                    let Ok((changed, warnings)) = skipping(props, skip, false, &mut |props| {
                        super::super::metadata::defaults::stage(&mut group, props)
                    }) else {
                        break;
                    };
                    done.push((changed, None, warnings));
                    continue;
                },
                StyleChange::Add(props) => (group.sheet().header().style_count, props),
                StyleChange::Set(id, props) => {
                    let Some(index) = names.lookup(group.sheet(), id) else {
                        break;
                    };
                    (index, props)
                },
                StyleChange::Remove(id) => {
                    let Some(index) = names.lookup(group.sheet(), id) else {
                        break;
                    };
                    let before = group.sheet().get(index).map(parts::base_id)?;
                    if group.remove(index).is_err() {
                        break;
                    }
                    names.update(group.sheet(), usize::from(index), &before);
                    done.push((true, None, Vec::new()));
                    continue;
                },
            };
            let adding = matches!(change, StyleChange::Add(_));
            let before = (props.get(Key::wire("name")))
                .and_then(|_| group.sheet().get(index).map(parts::base_id));
            let Ok((changed, warnings)) = skipping(props, skip, adding, &mut |props| {
                assign(&mut group, &names, index, props, limits)
            }) else {
                break;
            };
            // A rename can change ids disambiguated by slot.
            if adding || changed && before.is_some() {
                let before = before.unwrap_or_default();
                names.update(group.sheet(), usize::from(index), &before);
            }
            let path = adding.then(|| {
                let id = names.0[usize::from(index)].to_string();
                style_path(id)
            });
            done.push((changed, path, warnings));
        }
        let count = done.len();
        if count == 0 {
            return Some((None, 0));
        }
        group.finish().ok()?;
        let commit = self.publish(edit, count, limits).ok()?;
        self.check_source_for_write().ok()?;
        for (changed, path, warnings) in done {
            report(changed, path, warnings);
        }
        Some((Some(commit), count))
    }
}

impl Format {
    pub(super) fn style_value(&self) -> Result<CharacterValue<'_>> {
        use CharacterValue as V;
        Ok(match self {
            Self::Script(..) => self.value(false),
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
    pub(crate) fn style_sheet(&self) -> Result<Option<&'a StyleSheet>> {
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
