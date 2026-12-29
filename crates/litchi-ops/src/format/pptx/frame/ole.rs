//! Slide OLE properties and the file behind a graphic frame.
use super::super::{
    Nav, Pptx, PptxOwner, eager_slide,
    node::{Item, TreeItem},
    picture,
    spec::{FRAME_PROPS, Kind},
    structure::{bound, error},
    write::{
        Commit,
        request::{Owner, Request},
    },
};
use super::FrameValues;
use crate::format::embedded::{self, Content};
use crate::node::{Value, spec::PropSpec};
use crate::registry::{Access, Alias, Constraint, Entry, Operation, Table};
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::{Scalar, Tokens, ValueType};
use crate::{Code, Error, NewNode, Placement, Props, Result};
use litchi_core::{
    FileFormat, Position,
    selector::{Path, Predicate, Step},
};
use litchi_pptx::media_parts::Resource;

#[derive(Clone, Copy)]
pub(in crate::format::pptx) enum Field {
    Source,
    Program,
    Preview,
    Mime,
    Extension,
    Kind,
}

static KINDS: Tokens = Tokens::new("embedded part kind", &["package", "object"], &[]);
const fn property(
    name: &'static str,
    access: Access<Field>,
    get: bool,
    ty: ValueType,
) -> Entry<Field> {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = get;
    Entry {
        spec,
        access,
        constraint: if matches!(ty, ValueType::Text) {
            Constraint::NotEmpty
        } else {
            Constraint::None
        },
        clear: false,
    }
}

pub(in crate::format::pptx) static TABLE: Table<Field, 9, 1> = {
    use Access::{Add, SetAndAdd};
    use ValueType::Text;
    let entries = [
        Entry::read(PropSpec::new("objectType", Text)),
        property("progId", SetAndAdd(Field::Program), true, Text),
        Entry::read(PropSpec::new("relId", Text)),
        property("contentType", Add(Field::Mime), true, Text),
        Entry::read(PropSpec::new("fileSize", ValueType::Int)),
        property("src", SetAndAdd(Field::Source), false, Text),
        property("preview", SetAndAdd(Field::Preview), false, Text),
        property("oleKind", Add(Field::Kind), false, ValueType::Token(&KINDS)),
        property("embedExt", Add(Field::Extension), false, Text),
    ];
    Table::new(entries, [Alias::of(&entries, "path", "src")])
};
pub(crate) static ALIASES: &[crate::registry::PropAlias] = &TABLE.prop_aliases();
pub(in crate::format::pptx) static PROPS: &[PropSpec] = &{
    let mut all = [FRAME_PROPS[0]; FRAME_PROPS.len() + 9];
    let mut i = 0;
    while i < FRAME_PROPS.len() {
        all[i] = FRAME_PROPS[i];
        i += 1;
    }
    let extra = TABLE.readable();
    while i < all.len() {
        all[i] = extra[i - FRAME_PROPS.len()];
        i += 1;
    }
    super::properties::<{ FRAME_PROPS.len() + 9 }>(Kind::Ole, &all)
};

#[derive(Default)]
pub(in crate::format::pptx) struct Metadata {
    program: Option<String>,
    relationship: Option<String>,
    part: Option<(String, u64)>,
}

impl Metadata {
    pub(in crate::format::pptx) fn read(file: &Pptx, tree: &TreeItem) -> Result<Self> {
        let shape = tree.handle.view();
        let payload = litchi_pptx::shape::raw::payload(shape).ok().flatten();
        let relationship = payload
            .and_then(|p| p.relationship_id().ok())
            .map(|s| s.into_owned());
        // The scene already resolved r:id to the real p:oleObj. Start at
        // that tag, skipping unrelated extensions with the same local name.
        // Without a relationship an incomplete frame can still name a program.
        let xml = shape.xml()?;
        let start = shape.span()?.start();
        let tag = payload
            .and_then(|p| p.span().start().checked_sub(start))
            .and_then(|end| xml.get(..end as usize))
            .and_then(|before| memchr::memrchr(b'<', before))
            .unwrap_or(0);
        let mut reader = quick_xml::Reader::from_reader(&xml[tag..]);
        let program = loop {
            use quick_xml::events::Event;
            match reader.read_event() {
                Ok(Event::Start(tag) | Event::Empty(tag))
                    if tag.local_name().as_ref() == b"oleObj" =>
                {
                    break litchi_ooxml_common::xml::unqualified_attribute_value(
                        &tag,
                        b"progId",
                        reader.decoder(),
                    )
                    .ok()
                    .flatten();
                },
                Err(_) | Ok(Event::Eof) => break None,
                _ => {},
            }
        };
        let part = match (relationship.as_deref(), tree.container.slide()) {
            (Some(id), Some(slide)) => file.embedding(slide as usize, id)?,
            _ => None,
        };
        Ok(Self {
            program,
            relationship,
            part,
        })
    }

    pub(in crate::format::pptx) fn value(&self, index: usize) -> Option<Value<'static>> {
        let text = |s: &str| Some(Value::Text(s.to_owned().into()));
        match PROPS.get(index)?.name {
            "objectType" => text("ole"),
            "progId" => text(self.program.as_deref()?),
            "relId" => text(self.relationship.as_deref()?),
            "contentType" => text(&self.part.as_ref()?.0),
            "fileSize" => i64::try_from(self.part.as_ref()?.1).ok().map(Value::Int),
            _ => None,
        }
    }
}

#[derive(Default)]
pub(super) struct Input {
    content: Option<Content>,
    program: Option<String>,
    original_name: Option<String>,
    preview: Option<Resource>,
    key: String,
}

impl Input {
    pub(super) fn prepare(props: &Props<'_>, operation: Operation, maximum: usize) -> Result<Self> {
        let mut input = Self::default();
        let mut hints = embedded::Hints::default();
        for (key, value) in props.iter() {
            let wire = key.as_str();
            let named = |e: Error| e.with_property_wire(wire);
            let (_, entry) = TABLE.resolve(wire).map_err(named)?;
            entry
                .prepare(operation, value, |field, scalar| {
                    if let (Field::Source | Field::Preview, Some(Scalar::Text(src))) =
                        (field, &scalar)
                        && (src.starts_with(r"\\")
                            || src.starts_with("//")
                            || (!src.starts_with("data:") && src.contains("://")))
                    {
                        return Err(error(
                            Code::UnsupportedProperty,
                            "use a local file or base64 data URI for an embedded object",
                        ));
                    }
                    match (field, scalar) {
                        (Field::Source, Some(Scalar::Text(src))) => {
                            input.key = wire.to_owned();
                            hints.source = Some(src.to_owned());
                        },
                        (Field::Program, Some(Scalar::Text(id))) => {
                            if !litchi_ooxml_common::embedded::is_prog_id(id) {
                                return Err(error(Code::InvalidValue, "invalid OLE ProgID"));
                            }
                            input.program = Some(id.to_owned());
                        },
                        (Field::Preview, Some(Scalar::Text(src))) => {
                            if hints.source.is_none() {
                                input.key = wire.to_owned();
                            }
                            let bytes = picture::read_source(src, maximum)?;
                            let (mime, ext) = picture::classify(&bytes).ok_or_else(|| {
                                error(Code::InvalidValue, "unrecognized preview image")
                            })?;
                            input.preview = Some(Resource::new(
                                format!("/ppt/media/image.{ext}"),
                                mime,
                                bytes,
                            ));
                        },
                        (Field::Kind, Some(Scalar::Token(kind))) => {
                            hints.package = Some(kind == "package")
                        },
                        (Field::Mime, Some(Scalar::Text(mime))) => {
                            hints.content_type = Some(embedded::content_type(mime)?)
                        },
                        (Field::Extension, Some(Scalar::Text(ext))) => {
                            hints.extension = Some(embedded::extension(ext)?)
                        },
                        _ => return Err(error(Code::InvalidValue, "invalid object property")),
                    }
                    if input.key.is_empty() {
                        input.key = wire.to_owned()
                    }
                    Ok(())
                })
                .map_err(named)?;
        }
        let left = maximum.saturating_sub(input.preview.as_ref().map_or(0, |p| p.data.len()));
        input.content = embedded::read(&hints, left, FileFormat::Pptx).map_err(|e| {
            let name = e.property_wire().unwrap_or("src");
            let key = props
                .iter()
                .find(|(k, _)| k.as_str().eq_ignore_ascii_case(name))
                .map_or(input.key.as_str(), |(k, _)| k.as_str());
            e.with_property_wire(key)
        })?;
        if let Some(file) = &input.content {
            bound(LimitKind::StagedBytes, file.content.bytes().len(), left)?;
            // Keep the supplied basename on the frame when the native
            // package needs a different extension for PowerPoint.
            if matches!(operation, Operation::Add)
                && file.content.is_package()
                && let Some(source) = hints.source.as_deref().filter(|s| !s.starts_with("data:"))
            {
                let path = std::path::Path::new(source);
                if !path
                    .extension()
                    .and_then(|s| s.to_str())
                    .is_some_and(|e| e.eq_ignore_ascii_case(file.content.extension()))
                {
                    input.original_name = path
                        .file_name()
                        .and_then(|s| s.to_str())
                        .filter(|s| litchi_core::xml::is_xml_text(s))
                        .map(str::to_owned);
                }
            }
        }
        Ok(input)
    }
    fn program(&self) -> Option<&str> {
        self.program
            .as_deref()
            .or_else(|| self.content.as_ref().map(|c| c.prog_id))
    }
    pub(super) fn apply<'a>(
        &'a self,
        native: &mut litchi_pptx::opened::Edit,
        slide: usize,
        shape: Position,
        mut change: litchi_pptx::opened::OleFrameChange<'a>,
    ) -> Result<()> {
        change.content = self.content.as_ref().map(|c| &c.content);
        change.prog_id = self.program();
        change.preview = self.preview.as_ref();
        native.set_ole_frame(slide, shape, &change).map_err(|e| {
            let Some(refusal) = e.refusal() else {
                return Error::from(e);
            };
            let key = match refusal.operation() {
                key @ ("name" | "alt" | "x" | "y" | "width" | "height") => key,
                _ if !self.key.is_empty() => self.key.as_str(),
                _ if change.name.is_some() => "name",
                _ if change.description.is_some() => "alt",
                _ => return unsupported_axis(&change.axes),
            };
            let reason = if refusal.operation() == "add_shape" {
                refusal.reason()
            } else {
                "the selected OLE object cannot store this property"
            };
            error(Code::UnsupportedProperty, reason).with_property_wire(key)
        })?;
        Ok(())
    }
}

pub(super) fn unsupported_axis(axes: &[Option<i64>; 4]) -> Error {
    let axis = axes.iter().position(Option::is_some).unwrap_or(0);
    error(
        Code::UnsupportedProperty,
        "the object needs an editable frame and preview transform",
    )
    .with_property_wire(["x", "y", "width", "height"][axis])
}

impl Pptx {
    fn embedding(&self, position: usize, id: &str) -> Result<Option<(String, u64)>> {
        self.finish(|| {
            if let Some(slide) = self.revised_slide(position)? {
                return Ok(slide.embedded_metadata(id)?);
            }
            match &self.0.owner {
                PptxOwner::Source(deck) => {
                    let Some(slide) = deck.slide(position) else {
                        return Ok(None);
                    };
                    let Some(part) = slide.embedded_part(id)? else {
                        return Ok(None);
                    };
                    Ok(Some((
                        part.content_type().to_owned(),
                        part.declared_uncompressed_size()?,
                    )))
                },
                PptxOwner::Eager(package) => Ok(eager_slide(self, package, position)?
                    .and_then(|slide| slide.embedded_part(id))
                    .map(|p| (p.content_type().to_owned(), p.blob().len() as u64))),
            }
        })
    }

    pub(in crate::format::pptx) fn add_ole(
        &self,
        parent: crate::path::PathArg<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let parent = crate::path::resolve::get(&Nav::new(self), &parent)?;
        let Item::Slide(slide) = parent.item() else {
            return Err(error(
                Code::UnsupportedType,
                "embedded files require a slide",
            ));
        };
        if !matches!(node.placement(), None | Some(Placement::End)) {
            return Err(error(
                Code::UnsupportedCapability,
                "embedded files require end placement",
            ));
        }
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        let request = Request::for_add(Kind::Ole, node.props(), limits)?;
        let (values, extra) =
            FrameValues::prepare(Kind::Ole, node.props(), Operation::Add, limits)?;
        let input = Input::prepare(
            &extra,
            Operation::Add,
            request.limits(Owner::Payload, limits).max_staged_bytes(),
        )?;
        let file = input.content.as_ref().ok_or_else(|| {
            error(Code::MissingProperty, "an embedded object requires a file")
                .with_property_wire("src")
        })?;
        let slide = slide.position as usize;
        let [x, y, w, h] = values.axes;
        let source = self.editable_owner()?;
        let mut native = self.native_edit(&source, limits)?;
        let (id, ordinal) = native.add_embedded_object(
            slide,
            values
                .name
                .as_deref()
                .or(input.original_name.as_deref())
                .unwrap_or("Object"),
            values.alt.flatten().as_deref(),
            (
                x.unwrap_or(0),
                y.unwrap_or(0),
                w.unwrap_or(1_828_800),
                h.unwrap_or(1_371_600),
            ),
            &file.content,
            input.program().unwrap_or(file.prog_id),
            input.preview.as_ref(),
        )?;
        let commit = self.commit_native(source, native)?;
        let path = Path::from_steps([
            Step::new("slide").with(Predicate::Index(Position::new(slide))),
            Step::new("ole").with(Predicate::Index(Position::new(ordinal))),
        ]);
        commit
            .after
            .verify_inserted_drawing(&path, Kind::Ole, id, 0)?;
        Ok((commit, path))
    }
}
