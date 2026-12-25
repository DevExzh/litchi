//! OfficeCLI's singleton watermark, backed by one VML shape per header part.
use super::{
    Docx, DocxEditor, DocxOwner, parts, picture,
    write::{Commit, WorkEdit},
};
use crate::node::{Value, spec::PropSpec};
use crate::registry::{Access, Alias, Constraint, Entry, Operation, Table};
use crate::transaction::SemanticLimits;
use crate::value::{Base, Color, ColorContext, Length, LengthContext, Scalar, ValueType};
use crate::{Code, Error, Key, Props, Result};
use litchi_docx::{
    ImageWatermark,
    document::{WatermarkEdit, WatermarkShape},
    header_footer::Role,
};

const fn key(name: &'static str, index: u8) -> Entry<u8> {
    let mut spec = PropSpec::new(
        name,
        match index {
            1 => ValueType::Color(ColorContext::Word),
            3 => ValueType::Number,
            _ => ValueType::Text,
        },
    );
    spec.access.get = index != 8;
    Entry {
        spec,
        access: Access::SetAndAdd(index),
        constraint: Constraint::None,
        clear: false,
    }
}
pub(super) static TABLE: Table<u8, 9, 2> = Table::new(
    [
        key("text", 0),
        key("color", 1),
        key("font", 2),
        key("rotation", 3),
        key("opacity", 4),
        key("size", 5),
        key("width", 6),
        key("height", 7),
        key("image", 8),
    ],
    [
        Alias {
            name: "src",
            entry: 8,
        },
        Alias {
            name: "path",
            entry: 8,
        },
    ],
);
pub(super) static PROPS: &[PropSpec] = &TABLE.readable();

// VML permits a palette reference after the fallback colour.
fn resolve_color(value: &str) -> Option<String> {
    let token = value.split_once(" [").map_or(value, |v| v.0);
    if token.eq_ignore_ascii_case("window") {
        return Some("#FFFFFF".to_owned());
    }
    match Color::parse(token, ColorContext::Word).ok()?.base() {
        Base::Rgb(rgb) => Some(rgb.with_alpha(255).to_string()),
        _ => None,
    }
}

/// The watermark of the first header from story `start` on that has one, with
/// the index of its story and the name of its part.
fn find(docx: &Docx, start: usize) -> Result<Option<(WatermarkShape, usize, &str)>> {
    for (index, story) in parts::stories(docx)?.iter().enumerate() {
        if index < start || story.part().role() != Role::Header {
            continue;
        }
        let xml = parts::story_xml(docx, index)?;
        // The names of watermark shapes and of the gallery all contain
        // "termark" in some case. The search goes by its last letters, since
        // "water" is common in text. Ordinary pictures need no XML scan.
        if !memchr::memchr2_iter(b'k', b'K', &xml).any(|at| {
            at.checked_sub(6)
                .is_some_and(|start| xml[start..at].eq_ignore_ascii_case(b"termar"))
        }) {
            continue;
        }
        if let Some(mut mark) = WatermarkShape::first(&xml)? {
            mark.color = mark.color.as_deref().and_then(resolve_color);
            return Ok(Some((mark, index, story.part().name())));
        }
    }
    Ok(None)
}

pub(super) fn read(docx: &Docx) -> Result<Option<WatermarkShape>> {
    Ok(find(docx, 0)?.map(|(shape, ..)| shape))
}

pub(super) fn value<'a>(mark: &WatermarkShape, index: usize) -> Option<Value<'a>> {
    let text = match index {
        0 => &mark.text,
        1 => &mark.color,
        2 => &mark.font,
        3 => return Value::number(mark.rotation?),
        4 => &mark.opacity,
        5 => &mark.size,
        6 => &mark.width,
        7 => &mark.height,
        _ => return None,
    };
    Some(Value::from(text.clone()?))
}

fn unsupported() -> Error {
    Error::new(
        Code::UnsupportedProperty,
        "this watermark cannot use that property",
    )
}

fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid watermark property value")
}

/// The key of `props`, as typed, that sets `property`; the first key for "".
fn named<'a>(props: &'a Props<'_>, property: &str) -> Option<&'a str> {
    let mut keys = props.iter().map(|(key, _)| key.as_str());
    keys.find(|key| {
        property.is_empty()
            || TABLE
                .lookup(key)
                .is_some_and(|(_, entry)| entry.spec.name == property)
    })
}

fn prepare(
    props: &Props<'_>,
    op: Operation,
    picture: bool,
) -> Result<(WatermarkShape, Option<ImageWatermark>)> {
    let mut p = WatermarkShape::default();
    let mut image = None;
    let mut seen = 0u16;
    for (wire, raw) in props.iter() {
        let name = wire.as_str();
        let (slot, entry) = TABLE
            .resolve(name)
            .map_err(|e| e.with_property_wire(name))?;
        let normalized;
        let raw = match (slot, raw.as_text()) {
            (1, Some(v)) if v.ends_with(']') && v.contains(" [") => {
                normalized = crate::PropValue::from(v.split(" [").next().unwrap_or(v));
                &normalized
            },
            (3, Some(v)) if v.ends_with("fd") => {
                let degrees = v
                    .trim_end_matches("fd")
                    .parse::<f64>()
                    .map_err(|_| invalid().with_property_wire(name))?
                    / 65536.;
                normalized = crate::PropValue::from(degrees);
                &normalized
            },
            _ => raw,
        };
        entry
            .prepare(op, raw, |index, value| {
                if seen & (1 << index) != 0 {
                    return Err(invalid());
                }
                seen |= 1 << index;
                let text = match value {
                    Some(Scalar::Color(color)) => {
                        let Base::Rgb(rgb) = color.base() else {
                            return Err(unsupported());
                        };
                        if picture {
                            return Err(unsupported());
                        }
                        p.color = Some(rgb.with_alpha(255).to_string());
                        return Ok(());
                    },
                    Some(Scalar::Number(n)) => {
                        p.rotation = Some(n.rem_euclid(360.0));
                        return Ok(());
                    },
                    Some(Scalar::Text(t))
                        if !t.trim().is_empty() && !t.chars().any(char::is_control) =>
                    {
                        t
                    },
                    _ => return Err(invalid()),
                };
                match index {
                    0 => p.text = Some(text.to_owned()),
                    2 => {
                        if text.contains([';', '"']) {
                            return Err(unsupported());
                        }
                        p.font = Some(text.to_owned());
                    },
                    4 => {
                        p.opacity = Some(WatermarkShape::opacity(text).ok_or_else(invalid)?);
                    },
                    5..=7 => {
                        let context = if index == 5 {
                            LengthContext::FontSize
                        } else {
                            LengthContext::LineWidth
                        };
                        let length = Length::parse_in(text, context).map_err(|_| invalid())?;
                        if length.emu() <= 0 {
                            return Err(invalid());
                        }
                        let size = Some(
                            if !text.contains(char::is_whitespace)
                                && ["pt", "cm", "in"].iter().any(|s| text.ends_with(s))
                            {
                                text.to_owned()
                            } else {
                                format!("{}pt", length.points())
                            },
                        );
                        match index {
                            5 => p.size = size,
                            6 => p.width = size,
                            _ => p.height = size,
                        }
                    },
                    _ => {
                        if !picture {
                            return Err(unsupported());
                        }
                        let bytes = picture::read_source(
                            text,
                            SemanticLimits::default().max_staged_bytes(),
                        )
                        .map_err(|e| {
                            if e.code() == Code::UnsupportedCapability {
                                unsupported()
                            } else {
                                e
                            }
                        })?;
                        image = Some(ImageWatermark::new(bytes).map_err(|_| invalid())?);
                    },
                }
                if picture && matches!(index, 0..=2 | 4 | 5) {
                    return Err(unsupported());
                }
                Ok(())
            })
            .map_err(|e| e.with_property_wire(name))?;
    }
    if matches!(op, Operation::Add) && image.is_none() && p.text.is_none() {
        p.text = Some("DRAFT".to_owned());
    }
    Ok((p, image))
}

impl Docx {
    pub(super) fn watermark(
        &self,
        editor: DocxEditor,
        props: Option<&Props<'_>>,
        current: Option<&WatermarkShape>,
    ) -> Result<Commit> {
        let prepared;
        let operation = match (props, current) {
            (None, _) => WatermarkEdit::Remove,
            (Some(props), Some(shape)) => {
                prepared = prepare(props, Operation::Set, shape.image_id.is_some())?;
                WatermarkEdit::Set(&prepared.0, prepared.1.as_ref())
            },
            (Some(props), None) => {
                let picture = named(props, "image").is_some();
                prepared = prepare(props, Operation::Add, picture)?;
                WatermarkEdit::Add(&prepared.0, prepared.1.as_ref())
            },
        };
        let mut edit = WorkEdit::from(self.eager_editor(editor)?)?;
        let WorkEdit::Eager(eager) = &mut edit else {
            return Err(Error::new(
                Code::InternalError,
                "a watermark needs the owning package",
            ));
        };
        if let Err(error) = eager.edit_watermark(operation, resolve_color) {
            if let litchi_docx::document::Error::Watermark(property) = error
                && let Some(key) = props.and_then(|props| named(props, property))
            {
                return Err(unsupported().with_property_wire(key));
            }
            return Err(error.into());
        }
        edit.commit(self)
    }

    /// The first watermark, and whether another header has a different one.
    pub(crate) fn dump_watermark(&self) -> Result<Option<(Props<'static>, bool)>> {
        let mut first: Option<(WatermarkShape, _)> = None;
        let (mut next, mut others) = (0, false);
        while !others && let Some((mut mark, index, part)) = find(self, next)? {
            next = index + 1;
            // Each header names its own relationship to the picture.
            let picture = match (mark.image_id.take(), self.owner()) {
                (None, _) => None,
                (Some(id), owner) => {
                    // Every dump has the owning package by now.
                    let package = match owner {
                        DocxOwner::Eager(package) => package.clone(),
                        DocxOwner::Source(package) => self.promoted(package)?,
                    };
                    Some(package.related_part_payload(Some(part), &id)?)
                },
            };
            match &first {
                None => first = Some((mark, picture)),
                Some((held, held_picture)) => others = mark != *held || picture != *held_picture,
            }
        }
        let Some((mark, picture)) = first else {
            return Ok(None);
        };
        let is_picture = picture.is_some();
        let mut props = Props::new();
        for (i, spec) in PROPS.iter().enumerate() {
            if let Some(v) = value(&mark, i) {
                props.push(Key::wire(spec.name), v.to_string())
            }
        }
        if let Some(bytes) = picture {
            let bytes = bytes.ok_or_else(unsupported)?;
            use base64::Engine as _;
            if bytes.len() > 1024 * 1024 {
                return Err(unsupported());
            }
            let mut uri = "data:application/octet-stream;base64,".to_owned();
            base64::engine::general_purpose::STANDARD.encode_string(bytes.as_slice(), &mut uri);
            props.push(Key::wire("image"), uri);
        }
        prepare(&props, Operation::Add, is_picture)?;
        Ok(Some((props, others)))
    }
}
