//! Resolve effective properties of runs and whole text stories.
use super::{CHARACTER_KEYS, Kind, Node, Object, Odp, PropValues, Props, object_kind};
use crate::{Result, node::Value, value::Length};
use std::borrow::Cow;

pub(super) type Shared =
    [Option<Value<'static>>; CHARACTER_KEYS.len() + super::super::text::SHAPE.len()];

pub(super) fn paragraph_style(
    node: &Node<'_>,
    paragraph: &litchi_odp::scene::Paragraph,
) -> Result<litchi_odp::scene::TextProperties> {
    let styles = node.file.automatic_styles()?;
    let common = node.file.common_styles()?;
    let mut properties = styles.resolve_paragraph(common, paragraph);
    if let Some(object) = node.object().filter(|o| object_kind(o) == Kind::Shape)
        && let Some(parent) = shape_style(node.file, object)
    {
        properties.inherit(&parent);
    }
    Ok(properties)
}

fn shape_style(file: &Odp, object: &Object) -> Option<litchi_odp::scene::TextProperties> {
    Some(file.scene().ok()?.shape_text(
        file.content_xml().ok()?,
        object,
        file.automatic_styles().ok()?,
        file.common_styles().ok()?,
    ))
}

fn shared_keys() -> impl Iterator<Item = &'static str> {
    CHARACTER_KEYS.iter().copied().chain(
        super::super::text::SHAPE
            .iter()
            .map(|(_, spec)| spec.name)
            .filter(|key| !CHARACTER_KEYS.contains(key)),
    )
}

impl Props<'_> {
    /// Check each effective style, even when all Western values agree.
    pub(in crate::format::odp) fn scripts_agree(
        &self,
        edit: &litchi_odp::scene::TextPropertyUpdate,
    ) -> bool {
        use litchi_odp::scene::TextAttribute::{Asian, Complex};
        if edit.font.is_none()
            && edit.size.is_none()
            && edit.bold.is_none()
            && edit.italic.is_none()
            && edit.underline.is_none()
            && !edit
                .attributes
                .iter()
                .any(|(key, _)| matches!(key, Asian | Complex))
        {
            return true;
        }
        let (file, paragraphs, inherited) = match &self.values {
            PropValues::Run(_, resolved) => {
                // Admission already checked the displayed size. Compare the
                // script sizes to the exact Western length, in its own unit.
                if edit.size.is_some()
                    && let Some(litchi_odf_common::value::LengthOrPercent::Length(size)) =
                        resolved.size()
                {
                    let mut exact = edit.clone();
                    exact.size = Some(size);
                    return resolved.scripts_agree(&exact);
                }
                return resolved.scripts_agree(edit);
            },
            PropValues::Object(object, Some(story), file, _) => {
                (file, story.paragraphs(), shape_style(file, object))
            },
            PropValues::Paragraph(p, file, resolved) => {
                (file, std::slice::from_ref(*p), Some((**resolved).clone()))
            },
            _ => return false,
        };
        let (Ok(styles), Ok(common)) = (file.automatic_styles(), file.common_styles()) else {
            return false;
        };
        paragraphs.iter().all(|p| {
            let mut base = styles.resolve_paragraph(common, p);
            if let Some(parent) = &inherited {
                base.inherit(parent);
            }
            if p.runs().is_empty() {
                return base.scripts_agree(edit);
            }
            p.runs().iter().all(|r| {
                !styles.nested_override(common, r, edit)
                    && styles.resolve_run_in(common, r, &base).scripts_agree(edit)
            })
        })
    }

    /// The character property `key` every run of `story` shares.
    pub(in crate::format::odp) fn shared(
        &self,
        file: &Odp,
        paragraphs: &[litchi_odp::scene::Paragraph],
        key: &str,
    ) -> Option<Value<'static>> {
        let index = shared_keys().position(|candidate| candidate == key)?;
        self.shared.get_or_init(|| {
            let inherited = match &self.values {
                PropValues::Object(object, ..) => shape_style(file, object),
                PropValues::Paragraph(_, _, resolved) => Some((**resolved).clone()),
                _ => None,
            };
            Box::new(shared_characters(file, paragraphs, inherited.as_ref()))
        })[index]
            .clone()
    }
}

/// The character properties every run of `story` shares, in
/// `shared_keys` order: each run's style chain over its paragraph's; a
/// paragraph without runs counts by its own. A property is `None` when the
/// runs differ or none sets it.
fn shared_characters(
    file: &Odp,
    paragraphs: &[litchi_odp::scene::Paragraph],
    inherited: Option<&litchi_odp::scene::TextProperties>,
) -> Shared {
    let (Ok(styles), Ok(common)) = (file.automatic_styles(), file.common_styles()) else {
        return Default::default();
    };
    let mut shared: Shared = Default::default();
    let mut agreed = [true; CHARACTER_KEYS.len() + super::super::text::SHAPE.len()];
    let mut seen = false;
    let mut each = |properties: &litchi_odp::scene::TextProperties| {
        for (index, key) in shared_keys().enumerate() {
            if !agreed[index] {
                continue;
            }
            let value = character(properties, key).map(Value::into_owned);
            if seen && value != shared[index] {
                agreed[index] = false;
                shared[index] = None;
            } else {
                shared[index] = value;
            }
        }
        seen = true;
    };
    for paragraph in paragraphs {
        let mut base = styles.resolve_paragraph(common, paragraph);
        if let Some(inherited) = inherited {
            base.inherit(inherited);
        }
        if paragraph.runs().is_empty() {
            each(&base);
            continue;
        }
        for run in paragraph.runs() {
            each(&styles.resolve_run_in(common, run, &base));
        }
    }
    shared
}

/// A character property a node's style chain resolves to.
pub(super) fn character<'a>(
    properties: &'a litchi_odp::scene::TextProperties,
    key: &str,
) -> Option<Value<'a>> {
    match key {
        "align" => properties.align().map(|v| Value::Token(v.as_str())),
        "strike" => properties.strike().map(|v| Value::Token(v.as_str())),
        "bold" => properties.bold().map(Value::Bool),
        "italic" => properties.italic().map(Value::Bool),
        "underline" => properties.underline().map(Value::Bool),
        "size" => {
            let raw = properties.size()?.to_string();
            Length::parse_in(&raw, crate::value::LengthContext::FontSize)
                .or_else(|_| Length::parse(&raw))
                .ok()
                .map(Value::Length)
        },
        "color" => {
            let color = properties.color()?;
            Some(Value::Color(crate::value::Color::rgb(
                color.red(),
                color.green(),
                color.blue(),
            )))
        },
        "font" | "font.latin" => properties
            .font()
            .map(|font| Value::Text(Cow::Borrowed(font))),
        _ => super::super::text::read(properties, key),
    }
}
