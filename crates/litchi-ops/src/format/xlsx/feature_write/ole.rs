//! Worksheet attachments. Source and preview paths are inputs only.
use super::{
    Code, Commit, Data, Feature, FileFormat, Path, Props, Result, SemanticLimits, Xlsx, authored,
    classify, error, feature_path, part_edit_options,
};
use crate::format::{embedded, picture_source};
use crate::node::{Value, spec::PropSpec};
use crate::registry::{PropAlias, compare};
use crate::value::{
    Scalar, Tokens,
    ValueType::{self, Int, Text},
};
use litchi_sheet::Rect;
use litchi_xlsx::ole_objects::{
    OleObjectRelationshipKind,
    embedded::{Attachment, Change, bounds, valid_program},
};
use std::borrow::Cow;

static KINDS: Tokens = Tokens::new("embedded part kind", &["package", "object"], &[]);

const fn input(name: &'static str, ty: ValueType, get: bool, set: bool) -> PropSpec {
    let mut p = PropSpec::new(name, ty);
    p.access.get = get;
    p.access.set = set;
    p.access.add = true;
    p
}
pub(crate) static PROPS: &[PropSpec] = &[
    input("src", Text, false, true),
    input("progId", Text, true, true),
    input("preview", Text, false, false),
    input("oleKind", ValueType::Token(&KINDS), true, false),
    input("embedExt", Text, true, false),
    input("anchor", Text, true, true),
    input("x", Int, false, true),
    input("y", Int, false, true),
    input("width", Int, false, true),
    input("height", Int, false, true),
    PropSpec::new("shapeId", Int),
    PropSpec::new("objectType", Text),
    PropSpec::new("contentType", Text),
    PropSpec::new("fileSize", Int),
    PropSpec::new("relId", Text),
    PropSpec::new("partName", Text),
    PropSpec::new("previewPart", Text),
];
pub(crate) static ALIASES: &[PropAlias] = &[
    PropAlias {
        alias: "path",
        name: "src",
    },
    PropAlias {
        alias: "ref",
        name: "anchor",
    },
];

pub(in crate::format::xlsx) fn area(item: &Attachment) -> Option<Rect> {
    bounds(item.anchor.as_ref()?)
}

pub(in crate::format::xlsx) fn value(item: &Attachment, i: usize) -> Option<Value<'_>> {
    let obj = &item.object;
    let part = item.content.as_ref();
    let text = match i {
        1 => obj.program_id.as_deref()?,
        3 => {
            return part.map(|_| {
                Value::Token(
                    if obj.relationship_kind == OleObjectRelationshipKind::Package {
                        "package"
                    } else {
                        "object"
                    },
                )
            });
        },
        4 => part?.name.ext(),
        5 => return Some(Value::Text(Cow::Owned(area(item)?.a1()))),
        10 => return Some(Value::Int(obj.shape_id.into())),
        11 => "ole",
        12 => &part?.content_type,
        13 => return Some(Value::Int(i64::try_from(part?.size).ok()?)),
        14 => &obj.relationship_id,
        15 => part?.name.as_str(),
        16 => item.preview.as_ref()?.name.as_str(),
        _ => return None,
    };
    Some(Value::Text(Cow::Borrowed(text)))
}

pub(in crate::format::xlsx) fn preview(bytes: &[u8]) -> Option<(&'static str, &'static str)> {
    if bytes.get(40..44) == Some(b" EMF") {
        Some(("image/x-emf", "emf"))
    } else if bytes.starts_with(&[0xd7, 0xcd, 0xc6, 0x9a]) || bytes.starts_with(&[1, 0, 9, 0]) {
        Some(("image/x-wmf", "wmf"))
    } else {
        classify(bytes)
    }
}

fn index(key: &str) -> Option<usize> {
    let name = ALIASES
        .iter()
        .find(|a| compare(key, a.alias) == 0)
        .map_or(key, |a| a.name);
    PROPS.iter().position(|p| compare(name, p.name) == 0)
}

impl Xlsx {
    pub(super) fn write_ole(
        &self,
        sheet: usize,
        existing: Option<&Feature>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let mut keys = [None; PROPS.len()];
        let mut hints = embedded::Hints::default();
        let mut change = Change::default();
        let current = existing.and_then(|f| {
            if let Data::Ole(item) = &f.data {
                Some(item.as_ref())
            } else {
                None
            }
        });
        let original = current.and_then(area);
        let mut pos = original.map_or([0, 0, 4, 2], |r| {
            [
                r.start().column().get(),
                r.start().row().get(),
                r.columns(),
                r.rows(),
            ]
        });
        let mut left = limits.max_staged_bytes();
        let bad = || error(Code::InvalidValue, "invalid embedded object property");
        let unsupported = |key: &str, reason: &'static str| {
            error(Code::UnsupportedProperty, reason).with_property_wire(key)
        };
        for (k, v) in props.iter() {
            let key = k.as_str();
            let Some(i) = index(key).filter(|&i| {
                if existing.is_some() {
                    PROPS[i].access.set
                } else {
                    PROPS[i].access.add
                }
            }) else {
                return Err(unsupported(
                    key,
                    "this property is unknown or cannot be assigned in this operation",
                ));
            };
            if keys[i].replace(key).is_some() {
                return Err(
                    error(Code::InvalidArgument, "duplicate embedded object property")
                        .with_property_wire(key),
                );
            }
            v.with_coerced(PROPS[i].ty, |v| {
                match (i, v) {
                    (0 | 2, Some(Scalar::Text(src))) if !src.is_empty() => {
                        if src.starts_with(r"\\")
                            || src.starts_with("//")
                            || (!src.starts_with("data:") && src.contains("://"))
                            || src.strip_prefix("data:").is_some_and(|s| {
                                s.split_once(',')
                                    .is_some_and(|(h, _)| !h.ends_with(";base64"))
                            })
                        {
                            return Err(unsupported(key, "use a local file or a base64 data URI"));
                        }
                        if i == 0 {
                            hints.source = Some(src.to_owned());
                        } else {
                            let bytes = picture_source::read(src, left, FileFormat::Xlsx)?.0;
                            let (mime, ext) = preview(&bytes).ok_or_else(bad)?;
                            left -= bytes.len();
                            change.preview = Some((bytes, mime, ext));
                        }
                    },
                    (1, Some(Scalar::Text(p))) if litchi_ooxml_common::embedded::is_prog_id(p) => {
                        if !valid_program(p) {
                            return Err(unsupported(
                                key,
                                "a worksheet ProgID needs fewer than 39 letters, digits or periods",
                            ));
                        }
                        change.program = Some(p.to_owned());
                    },
                    (3, Some(Scalar::Token(kind))) => hints.package = Some(kind == "package"),
                    (4, Some(Scalar::Text(ext))) => {
                        hints.extension = Some(embedded::extension(ext)?)
                    },
                    (5, Some(Scalar::Text(range))) => {
                        change.anchor = Some(Rect::from_a1(range.trim()).map_err(|_| bad())?)
                    },
                    (6..=9, Some(Scalar::Int(n))) => {
                        pos[i - 6] = u32::try_from(n).map_err(|_| bad())?
                    },
                    _ => return Err(bad()),
                }
                Ok(())
            })
            .map_err(|e| e.with_property_wire(key))?;
        }
        let axis = keys[6..10].iter().flatten().next().copied();
        if let Some(key) = axis {
            if change.anchor.is_some() {
                return Err(unsupported(
                    key,
                    "use either an anchor range or cell coordinates",
                ));
            }
            if current.is_some() && original.is_none() {
                return Err(unsupported(
                    key,
                    "the object has no readable anchor for a partial position change",
                ));
            }
        }
        if change.anchor.is_none() && (current.is_none() || axis.is_some()) {
            let [x, y, w, h] = pos;
            change.anchor = Some(
                Rect::at(y, x, y.saturating_add(h), x.saturating_add(w))
                    .map_err(|_| bad().with_property_wire(axis.unwrap_or("anchor")))?,
            );
        }
        if current.is_none() && hints.source.is_none() {
            return Err(
                error(Code::MissingProperty, "an embedded object needs a file")
                    .with_property_wire("src"),
            );
        }
        let wire = |name: &str| {
            index(name)
                .and_then(|i| keys[i])
                .or_else(|| if name == "anchor" { axis } else { None })
                .or_else(|| props.iter().next().map(|(k, _)| k.as_str()))
                .unwrap_or("src")
        };
        if let Some(file) = embedded::read(&hints, left, FileFormat::Xlsx)
            .map_err(|e| e.with_property_wire(wire("src")))?
        {
            if file.content.bytes().len() > left {
                return Err(crate::transaction::Error::Limit {
                    kind: crate::transaction::LimitKind::StagedBytes,
                    observed: file.content.bytes().len(),
                    maximum: left,
                }
                .into());
            }
            change.content = Some((file.content, file.prog_id.to_owned()));
        }
        let max = limits.max_snapshot_bytes();
        let base = self.editor_for_write_with_snapshot_limit(max)?;
        let (commit, added) = base
            .edit_attachment(
                sheet,
                current.map(|o| o.object.shape_id),
                Some(change),
                part_edit_options(&base, max),
            )
            .map_err(|e| {
                if let litchi_xlsx::Error::Refused(r) = &e {
                    return error(
                        if r.kind() == litchi_core::edit::RefusalKind::InvalidValue {
                            Code::InvalidValue
                        } else {
                            Code::UnsupportedProperty
                        },
                        r.reason(),
                    )
                    .with_property_wire(wire(r.operation()));
                }
                authored(e)
            })?;
        let index = existing.map(|f| f.index as usize).or(added);
        let changed = commit.diagnostics().changed();
        let size = commit.patch().retained_bytes();
        let commit = self.publish_with_limit(base, commit.into_package(), changed, size, max)?;
        Ok((commit, feature_path(sheet, "ole", index)))
    }
}
