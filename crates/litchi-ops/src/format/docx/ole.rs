//! Embedded objects of a paragraph: `/body/p[N]/ole[M]`, a workbook, a
//! document or any other file that opens in its own program.
//!
//! `add(<paragraph or body>, ole, {src, …})` reads the file from a path or a
//! base64 `data:` URI and stores it as Word does ([`content`]); `set`
//! changes the shown size, the ProgID and the file; `remove` drops the
//! object with its file and its preview. `get` reports what the embedded
//! part is, never its bytes.

use crate::format::embedded as content;

use litchi_core::selector::Path;
use litchi_core::{FileFormat, Position};
use litchi_docx::document::{
    ElementPath, ElementStep, EmbeddedObjectChange, NewEmbeddedObject, NewParagraph,
};
use litchi_docx::object::{EmbeddedObject, EmbeddedPart};

use super::element::{StoryKey, element_path, path_with, refusal, run_locations, story_path};
use super::marks::MarkValue;
use super::node::{Node, Value};
use super::spec::Kind;
use super::write::{Commit, WorkEdit};
use super::{Docx, DocxEditor};
use crate::error::{Code, Error, Result};
use crate::new_node::NewNode;
use crate::node::Value as NodeValue;
use crate::node::spec::PropSpec;
use crate::props::Props;
use crate::registry::{Access, Alias, Constraint, Entry, Operation, Table};
use crate::value::{Length, LengthSpec, Scalar, Tokens, ValueType};
use content::Content;

/// Whether the embedded part is an Office Open XML file or a compound file.
static OLE_KIND: Tokens = Tokens::new("embedded part kind", &["package", "object"], &[]);

#[derive(Clone, Copy, PartialEq, Eq)]
enum Field {
    ProgId,
    Width,
    Height,
    Source,
    Preview,
    ContentType,
    Extension,
    Kind,
}

const fn write_only(name: &'static str, ty: ValueType, access: Access<Field>) -> Entry<Field> {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = false;
    let constraint = match ty {
        ValueType::Text => Constraint::NotEmpty,
        _ => Constraint::None,
    };
    Entry {
        spec,
        access,
        constraint,
        clear: false,
    }
}

const fn read_write(name: &'static str, ty: ValueType, access: Access<Field>) -> Entry<Field> {
    Entry {
        access,
        ..Entry::read(PropSpec::new(name, ty))
    }
}

static REGISTRY: Table<Field, 12, 1> = {
    use Access::{Add, SetAndAdd};
    use ValueType::{Length, Text};
    let entries = [
        Entry::read(PropSpec::new("objectType", Text)),
        Entry::read(PropSpec::new("display", Text)),
        read_write("progId", Text, SetAndAdd(Field::ProgId)),
        Entry::read(PropSpec::new("relId", Text)),
        read_write("width", Length(LengthSpec::EXTENT), SetAndAdd(Field::Width)),
        read_write(
            "height",
            Length(LengthSpec::EXTENT),
            SetAndAdd(Field::Height),
        ),
        read_write("contentType", Text, Add(Field::ContentType)),
        Entry::read(PropSpec::new("fileSize", ValueType::Int)),
        write_only("src", Text, SetAndAdd(Field::Source)),
        write_only("preview", Text, Add(Field::Preview)),
        write_only("embedExt", Text, Add(Field::Extension)),
        write_only("oleKind", ValueType::Token(&OLE_KIND), Add(Field::Kind)),
    ];
    let path = Alias::of(&entries, "path", "src");
    Table::new(entries, [path])
};
pub(super) static PROPS: &[PropSpec] = &REGISTRY.readable();

fn error(code: Code, message: &'static str) -> Error {
    Error::new(code, message).with_format(FileFormat::Docx)
}

/// Resolve an embedded object or picture relative to its own story.
pub(super) fn part(node: &Node<'_>, id: Option<&str>) -> Result<Option<EmbeddedPart>> {
    let Some(id) = id else {
        return Ok(None);
    };
    let key = super::picture::story_of(node)?;
    let story = super::picture::story(key.as_ref());
    super::parts::source_or(
        node.docx,
        |package| package.embedded_part(story, id),
        |package| package.embedded_part(story, id),
    )
}

/// The shown width and height, when the shape states both.
fn size(object: &EmbeddedObject) -> [Option<i64>; 2] {
    let preview = object.preview_image();
    [
        preview.map(|image| image.width_emu()),
        preview.map(|image| image.height_emu()),
    ]
    .map(|side| side.filter(|side| *side > 0))
}

pub(super) fn value(
    mark: &MarkValue,
    part: Option<&EmbeddedPart>,
    index: usize,
) -> Option<NodeValue<'static>> {
    let MarkValue::Ole(object) = mark else {
        return None;
    };
    let text = |text: &str| NodeValue::Text(text.to_owned().into());
    let length = |emu| NodeValue::Length(Length::from_emu(emu));
    match PROPS.get(index)?.name {
        "objectType" => Some(text("ole")),
        "progId" => object.prog_id().map(text),
        "relId" => object.ole_r_id().map(text),
        "display" => {
            let icon = object
                .draw_aspect()
                .is_some_and(|aspect| aspect.eq_ignore_ascii_case("icon"));
            Some(text(if icon { "icon" } else { "content" }))
        },
        "width" => size(object)[0].map(length),
        "height" => size(object)[1].map(length),
        "contentType" => part.map(|part| text(part.content_type())),
        "fileSize" => part
            .and_then(|part| i64::try_from(part.size()).ok())
            .map(NodeValue::Int),
        _ => None,
    }
}

/// The properties of an object to add or change.
#[derive(Default)]
struct Request {
    size: [Option<Length>; 2],
    prog_id: Option<String>,
    preview: Option<Vec<u8>>,
    content: Option<Content>,
    /// `src` as the caller spelled it.
    source_key: String,
}

fn request(props: &Props<'_>, operation: Operation) -> Result<Request> {
    let mut request = Request::default();
    let mut hints = content::Hints::default();
    let mut seen: Vec<Field> = Vec::new();
    for (key, value) in props.iter() {
        let named = |error: Error| {
            error
                .with_property_wire(key.as_str().to_owned())
                .with_format(FileFormat::Docx)
        };
        let (_, entry) = REGISTRY.resolve(key.as_str()).map_err(named)?;
        entry
            .prepare(operation, value, |field, value| {
                if seen.contains(&field) {
                    return Err(error(
                        Code::InvalidValue,
                        "a property was supplied more than once",
                    ));
                }
                seen.push(field);
                if matches!(value, Some(Scalar::Length(length)) if length.emu() <= 0) {
                    return Err(error(
                        Code::InvalidValue,
                        "an object is wider and higher than 0",
                    ));
                }
                match (field, value) {
                    (Field::Width, Some(Scalar::Length(length))) => request.size[0] = Some(length),
                    (Field::Height, Some(Scalar::Length(length))) => request.size[1] = Some(length),
                    (Field::ProgId, Some(Scalar::Text(id))) => {
                        if !litchi_docx::object::is_prog_id(id) {
                            return Err(error(
                                Code::InvalidValue,
                                "a ProgID has at most 39 letters, digits, `.`, `_` and `-`, and starts with no digit",
                            ));
                        }
                        hints.word_program = Some(id.to_owned());
                    },
                    (Field::Preview, Some(Scalar::Text(source))) => {
                        request.preview = Some(super::picture::image("preview", source)?);
                    },
                    (Field::Source, Some(Scalar::Text(source))) => {
                        hints.source = Some(source.to_owned());
                        request.source_key = key.as_str().to_owned();
                    },
                    (Field::ContentType, Some(Scalar::Text(text))) => {
                        hints.content_type = Some(content::content_type(text)?);
                    },
                    (Field::Extension, Some(Scalar::Text(text))) => {
                        hints.extension = Some(content::extension(text)?);
                    },
                    (Field::Kind, Some(Scalar::Token(kind))) => {
                        hints.package = Some(kind == "package");
                    },
                    _ => return Err(error(Code::InvalidValue, "invalid object property value")),
                }
                Ok(())
            })
            .map_err(named)?;
    }
    request.content = content::read(
        &hints,
        crate::transaction::SemanticLimits::default().max_staged_bytes(),
        FileFormat::Docx,
    )
    .map_err(|e| e.with_format(FileFormat::Docx))?;
    request.prog_id = hints.word_program;
    Ok(request)
}

/// The story and the paragraph of the object `node`, and its position there.
type Target = (Option<StoryKey>, ElementPath, Position);

fn paragraph_of(node: &Node<'_>) -> Result<(Option<StoryKey>, ElementPath)> {
    Ok(match story_path(node)? {
        Some((key, path)) => (Some(key), path),
        None => (None, element_path(node)?),
    })
}

impl Docx {
    fn object_target(&self, node: &Node<'_>) -> Result<Target> {
        let (story, path) = paragraph_of(&super::nested::parent_node(self, node)?)?;
        let step = node
            .address
            .steps()
            .last()
            .ok_or_else(|| error(Code::InternalError, "the object has no address"))?;
        Ok((story, path, Position::new(step.ordinal as usize)))
    }

    /// Edit with the package editor, which can change parts.
    fn edit_objects(
        &self,
        editor: DocxEditor,
        apply: &mut dyn FnMut(&mut litchi_docx::document::Edit) -> Result<()>,
    ) -> Result<Commit> {
        self.owner().check_source()?;
        let mut edit = WorkEdit::from(self.eager_editor(editor)?)?;
        let WorkEdit::Eager(eager) = &mut edit else {
            return Err(refusal("objects need the owning package editor"));
        };
        apply(eager)?;
        edit.commit(self)
    }

    pub(super) fn set_embedded_objects(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        props: &Props<'_>,
    ) -> Result<Commit> {
        let request = request(props, Operation::Set)?;
        let mut changes = Vec::with_capacity(nodes.len());
        for node in nodes {
            let Value::Mark(mark) = &node.value else {
                return Err(error(Code::InternalError, "an object node holds no object"));
            };
            let MarkValue::Ole(object) = mark.as_ref() else {
                return Err(error(Code::InternalError, "an object node holds no object"));
            };
            // What the object cannot take is refused by its name, so that a
            // caller can leave it out.
            let refused = |key: &str, message| {
                Err(error(Code::UnsupportedProperty, message).with_property_wire(key.to_owned()))
            };
            let linked = object
                .object_type()
                .is_some_and(|kind| kind.eq_ignore_ascii_case("Link"));
            if request.content.is_some() && (linked || object.ole_r_id().is_none()) {
                return refused(
                    &request.source_key,
                    "a linked object holds no file to replace",
                );
            }
            if object.preview_image().is_none() && request.size.iter().any(Option::is_some) {
                let key = ["width", "height"][usize::from(request.size[0].is_none())];
                return refused(key, "an object that shows no picture has no size");
            }
            // A size as `get` shows it keeps the exact one of the file.
            let shown = |length: Length| length.display(LengthSpec::EXTENT.style).to_string();
            let current = size(object);
            let side = |side: usize| {
                request.size[side]
                    .filter(|new| {
                        current[side]
                            .is_none_or(|current| shown(Length::from_emu(current)) != shown(*new))
                    })
                    .map(Length::emu)
            };
            let mut change = EmbeddedObjectChange::new().with_size(side(0), side(1));
            if let Some(content) = &request.content {
                change = change
                    .with_content(content.content.clone())
                    .with_prog_id(content.prog_id);
            }
            if let Some(prog_id) = &request.prog_id {
                change = change.with_prog_id(prog_id);
            }
            changes.push((self.object_target(node)?, change));
        }
        self.edit_objects(editor, &mut |edit| {
            for ((story, paragraph, index), change) in &changes {
                let story = story.as_ref().map(super::story::target);
                edit.set_embedded_object_at(story, paragraph, *index, change)?;
            }
            Ok(())
        })
    }

    pub(super) fn remove_embedded_objects(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
    ) -> Result<Commit> {
        let mut targets = Vec::with_capacity(nodes.len());
        for node in nodes {
            targets.push(self.object_target(node)?);
        }
        // From the end of each paragraph, so that no removal moves another.
        let places = targets.iter().map(|(_, _, index)| index.get());
        let mut order: Vec<_> = places.zip(0_usize..).collect();
        order.sort_unstable();
        order.reverse();
        self.edit_objects(editor, &mut |edit| {
            for (_, place) in &order {
                let (story, paragraph, index) = &targets[*place];
                let story = story.as_ref().map(super::story::target);
                edit.remove_embedded_object_at(story, paragraph, *index)?;
            }
            Ok(())
        })
    }

    pub(super) fn add_embedded_object(
        &self,
        editor: DocxEditor,
        parent: &Node<'_>,
        node: &NewNode<'_>,
    ) -> Result<(Commit, Path<'static>)> {
        let request = request(node.props(), Operation::Add)?;
        let content = request.content.ok_or_else(|| {
            error(
                Code::MissingProperty,
                "a new object needs the file it holds",
            )
            .with_property_wire("src")
        })?;
        let prog_id = request.prog_id.as_deref().unwrap_or(content.prog_id);
        let [width, height] = request.size.map(|side| side.map(Length::emu));
        let mut object = NewEmbeddedObject::new(prog_id, content.content).with_size(width, height);
        if let Some(preview) = request.preview {
            object = object.with_preview(preview);
        }
        match (&parent.value, parent.element_kind()) {
            (Value::Paragraph { paragraph, .. }, _) => {
                let (story, path) = paragraph_of(parent)?;
                let runs = run_locations(self, paragraph)?;
                let at = super::nested::sibling_position(
                    self,
                    parent,
                    Kind::Run,
                    runs.len(),
                    node.placement(),
                )?;
                let at = match at.filter(|at| *at < runs.len()) {
                    None => None,
                    Some(at) => match runs[at].as_slice() {
                        [ElementStep::Run(run)] => Some(*run),
                        _ => {
                            return Err(refusal(
                                "an object can only be added beside a direct run of the paragraph",
                            ));
                        },
                    },
                };
                let story = story.as_ref().map(super::story::target);
                let mut index = Position::new(0);
                let commit = self.edit_objects(editor, &mut |edit| {
                    index = edit.insert_embedded_object_at(story, &path, at, &object)?;
                    Ok(())
                })?;
                Ok((commit, path_with(parent, Some((Kind::Ole, index)))))
            },
            (_, Kind::Body | Kind::Cell | Kind::Sdt) => {
                let container = super::nested::container_path(parent)?;
                let anchor =
                    super::nested::block_anchor(self, parent, &container, node.placement(), None)?;
                let mut raw = Position::new(0);
                let commit = self.edit_objects(editor, &mut |edit| {
                    raw = edit.insert_paragraph_at(&container, anchor, &NewParagraph::new())?;
                    let paragraph = container.child(ElementStep::Paragraph(raw));
                    edit.insert_embedded_object_at(None, &paragraph, None, &object)?;
                    Ok(())
                })?;
                let place = super::nested::visible_child(
                    self,
                    commit.file(),
                    parent,
                    Kind::Paragraph,
                    raw,
                )?;
                let mut path = path_with(parent, Some((Kind::Paragraph, place)));
                path.push(
                    litchi_core::selector::Step::new("ole")
                        .with(litchi_core::selector::Predicate::Index(Position::new(0))),
                )
                .map_err(|_| error(Code::InternalError, "the object's path is too deep"))?;
                Ok((commit, path))
            },
            _ => Err(refusal("an object is added to a paragraph or to the body")),
        }
    }
}
