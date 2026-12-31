//! Writes to Word shapes and their text-box stories.
use super::{
    Docx, DocxEditor, Kind,
    element::{element_path, path_with, refusal},
    marks::MarkValue,
    node::{Node, Value},
    spec::SIGNED_POINTS,
    write::{Commit, WorkEdit},
};
use crate::{
    Code, Error, Props, Result,
    format::chart::formatting::{fill, paint},
    node::spec::PropSpec,
    registry::{Access, Constraint, Entry, Operation},
    value::{ColorContext, Length, LengthContext, LengthSpec, Scalar, ValueType},
};
use litchi_core::{
    Position,
    selector::{Path, Predicate, Step},
};
use litchi_docx::{
    document::{BodyAnchor, ElementPath, ElementStep, NewParagraph},
    drawing::ShapeChange,
    textbox::TextBoxAnchor,
};
use litchi_drawingml::{chart::edit::formatting::Fill, geom::Preset, line::PresetDash};

/// A text box of the main story and the blocks of its own story.
pub(super) struct TextBox {
    pub(super) shape: std::sync::Arc<litchi_docx::textbox::TextBox>,
    pub(super) story: Option<litchi_docx::textbox::Story>,
    blocks: std::sync::OnceLock<litchi_docx::Blocks>,
}

impl TextBox {
    /// The story's blocks, indexed on first use; `WordArt` may have none.
    pub(super) fn blocks(&self) -> Result<Option<&litchi_docx::Blocks>> {
        let Some(story) = &self.story else {
            return Ok(None);
        };
        if let Some(blocks) = self.blocks.get() {
            return Ok(Some(blocks));
        }
        let blocks = story.blocks()?;
        Ok(Some(self.blocks.get_or_init(|| blocks)))
    }
}

/// The text boxes of the main story, read once per handle.
pub(super) fn text_boxes(docx: &Docx) -> Result<&[TextBox]> {
    let cache = &docx.parts().text_boxes;
    if let Some(boxes) = cache.get() {
        docx.owner().check_source()?;
        return Ok(boxes);
    }
    #[cfg(test)]
    BOX_READS.set(BOX_READS.get() + 1);
    let loaded = super::marks::source_or(
        docx,
        |package| package.document()?.text_box_stories(),
        |package| package.document()?.text_box_stories(),
    )?;
    let boxes = loaded
        .into_iter()
        .map(|(shape, story)| TextBox {
            shape: std::sync::Arc::new(shape),
            story,
            blocks: std::sync::OnceLock::new(),
        })
        .collect();
    Ok(cache.get_or_init(|| boxes))
}

pub(super) fn text_box(docx: &Docx, index: usize) -> Result<&TextBox> {
    text_boxes(docx)?
        .get(index)
        .ok_or_else(|| refusal("the text box has no story"))
}

#[cfg(test)]
std::thread_local! {
    pub(super) static BOX_READS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[derive(Clone, Copy)]
enum Field {
    Read,
    Alt,
    Geometry,
    Size(u8),
    Wrap,
    Offset(bool),
    Relative(bool),
    Align(bool),
    Fill,
    Gradient,
    Opacity,
    Line,
    Color,
    Width,
    Dash,
    Rotation,
    Inset(u8),
    Direction,
    Anchor,
    Fit,
    Shadow,
    Text,
}

const fn entry(name: &'static str, ty: ValueType, field: Field) -> Entry<Field> {
    let access = match field {
        Field::Read => Access::ReadOnly,
        Field::Shadow => Access::Add(field),
        _ => Access::SetAndAdd(field),
    };
    Entry {
        spec: PropSpec::new(name, ty),
        access,
        constraint: Constraint::None,
        clear: false,
    }
}

// Shape rows end at rotation. Text boxes share the writable rows and add
// their own body properties, while retaining both original read projections.
static FIELDS: [Entry<Field>; 35] = {
    use Field as F;
    use ValueType::{Bool, Length, Text};
    [
        entry("name", Text, F::Read),
        entry("alt", Text, F::Alt),
        entry("geometry", Text, F::Geometry),
        entry("width", Length(LengthSpec::EXTENT), F::Size(0)),
        entry("height", Length(LengthSpec::EXTENT), F::Size(1)),
        entry("floating", Bool, F::Read),
        entry("wrap", Text, F::Wrap),
        entry("hPosition", Length(SIGNED_POINTS), F::Read),
        entry("vPosition", Length(SIGNED_POINTS), F::Read),
        entry("anchor.x", Length(SIGNED_POINTS), F::Offset(true)),
        entry("anchor.y", Length(SIGNED_POINTS), F::Offset(false)),
        entry("hRelative", Text, F::Relative(true)),
        entry("vRelative", Text, F::Relative(false)),
        entry("hAlign", Text, F::Align(true)),
        entry("vAlign", Text, F::Align(false)),
        entry("behindText", Bool, F::Read),
        entry("behindDoc", Bool, F::Read),
        entry("relativeHeight", ValueType::Int, F::Read),
        entry("fill", ValueType::Color(ColorContext::Drawing), F::Fill),
        entry("fill.gradient", Text, F::Gradient),
        entry("fill.opacity", Text, F::Opacity),
        entry("line", Text, F::Line),
        entry(
            "line.color",
            ValueType::Color(ColorContext::Drawing),
            F::Color,
        ),
        entry("line.width", Length(LengthSpec::LINE_WIDTH), F::Width),
        entry("line.style", Text, F::Dash),
        entry("rotation", ValueType::Number, F::Rotation),
        entry("inset.left", Length(SIGNED_POINTS), F::Inset(0)),
        entry("inset.top", Length(SIGNED_POINTS), F::Inset(1)),
        entry("inset.right", Length(SIGNED_POINTS), F::Inset(2)),
        entry("inset.bottom", Length(SIGNED_POINTS), F::Inset(3)),
        entry("textDirection", Text, F::Direction),
        entry("textAnchor", Text, F::Anchor),
        entry("autoFit", Bool, F::Fit),
        entry("text", Text, F::Text),
        entry("shadow", Bool, F::Shadow),
    ]
};

// Only the public specs and compact setter indices need runtime storage.
const fn project<const N: usize>(kind: Kind) -> ([PropSpec; N], [Access<Field>; N]) {
    let mut specs = [FIELDS[0].readable(); N];
    let mut access = [Access::ReadOnly; N];
    let mut i = 0;
    let mut n = 0;
    let textbox = matches!(kind, Kind::TextBox);
    while n < N {
        let row = FIELDS[i];
        if !textbox || i == 0 || !matches!(row.access, Access::ReadOnly) {
            specs[n] = row.readable();
            specs[n].access.get = if textbox { matches!(i, 0 | 2) } else { i < 18 };
            access[n] = row.access;
            n += 1;
        }
        i += 1;
    }
    (specs, access)
}

static SHAPE: ([PropSpec; 26], [Access<Field>; 26]) = project(Kind::Shape);
static BOX: ([PropSpec; 29], [Access<Field>; 29]) = project(Kind::TextBox);
pub(super) static SHAPE_PROPS: &[PropSpec] = &SHAPE.0;
pub(super) static TEXT_BOX_PROPS: &[PropSpec] = &BOX.0;

fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid DOCX shape property")
}

fn prepare(kind: Kind, props: &Props<'_>, operation: Operation) -> Result<(ShapeChange, String)> {
    let mut p = ShapeChange::default();
    let mut text = String::new();
    let mut compound = false;
    let (specs, setters) = if kind == Kind::TextBox {
        (TEXT_BOX_PROPS, BOX.1.as_slice())
    } else {
        (SHAPE_PROPS, SHAPE.1.as_slice())
    };
    for (key, value) in props.iter() {
        let index = specs
            .iter()
            .position(|s| key.eq_ignore_ascii_case(s.name))
            .ok_or_else(|| {
                Error::new(Code::UnsupportedProperty, "unknown drawing property")
                    .with_property_wire(key.as_str().to_owned())
            })?;
        let mut row = Entry {
            spec: specs[index],
            access: setters[index],
            constraint: Constraint::None,
            clear: false,
        };
        if matches!(row.spec.ty, ValueType::Color(_))
            && value
                .as_text()
                .is_some_and(|s| s.eq_ignore_ascii_case("none"))
        {
            row.spec.ty = ValueType::Text;
        }
        row.prepare(operation, value, |field, v| {
            use Field as F;
            if matches!(field, F::Fill | F::Gradient) && p.fill.is_some() {
                return Err(Error::new(
                    Code::InvalidValue,
                    "specify one fill or fill.gradient",
                ));
            }
            let dash = |s: &str| PresetDash::from_token_ignore_case(s.trim()).ok_or_else(invalid);
            let solid = |s: &str| {
                fill(s.trim(), false)
                    .filter(|f| !matches!(f, Fill::Linear(..)))
                    .ok_or_else(invalid)
            };
            let width = |l: Length| u32::try_from(l.emu()).map_err(|_| invalid());
            match (field, v.ok_or_else(invalid)?) {
                (F::Text, Scalar::Text(s)) => match operation {
                    Operation::Add => text = s.to_owned(),
                    Operation::Set => p.text = Some(s.to_owned()),
                },
                (F::Alt, Scalar::Text(s)) => p.alt = Some(s.to_owned()),
                (F::Geometry, Scalar::Text(s)) => {
                    // Text boxes report Rust preset names, including RightTriangle for rtTriangle.
                    let token = if s == "RightTriangle" {
                        "rtTriangle"
                    } else {
                        s
                    };
                    p.geometry = Some(
                        Preset::ALL
                            .iter()
                            .copied()
                            .find(|g| g.token().eq_ignore_ascii_case(token))
                            .ok_or_else(invalid)?,
                    );
                },
                (F::Size(i), Scalar::Length(n)) => p.extent[usize::from(i)] = Some(n.emu()),
                (F::Rotation, Scalar::Number(n)) => {
                    let rot = (n * 60_000.).round();
                    if !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&rot) {
                        return Err(invalid());
                    }
                    p.rotation = Some(rot as i32);
                },
                (F::Fill, Scalar::Color(c)) => {
                    p.fill = Some(Fill::Solid(paint(c).ok_or_else(invalid)?))
                },
                (F::Color, Scalar::Color(c)) if !compound => {
                    p.line = Some(Fill::Solid(paint(c).ok_or_else(invalid)?))
                },
                (F::Fill, Scalar::Text(s)) => p.fill = Some(solid(s)?),
                (F::Gradient, Scalar::Text(s)) => {
                    p.fill = Some(fill(&s.replace(',', "-"), true).ok_or_else(invalid)?)
                },
                (F::Opacity, Scalar::Text(s)) => {
                    p.opacity = Some(
                        super::picture::crop_percent(s)
                            .map_err(|_| invalid())?
                            .unsigned_abs(),
                    )
                },
                (F::Color, Scalar::Text(s)) if !compound => p.line = Some(solid(s)?),
                (F::Width, Scalar::Length(n)) if !compound => p.line_width = Some(width(n)?),
                (F::Dash, Scalar::Text(s)) if !compound => p.dash = Some(dash(s)?),
                (F::Line, Scalar::Text(s))
                    if p.line.is_none() && p.line_width.is_none() && p.dash.is_none() =>
                {
                    compound = true;
                    p.line = Some(if s.eq_ignore_ascii_case("none") {
                        Fill::None
                    } else {
                        let (style, rest) = s.split_once(';').ok_or_else(invalid)?;
                        let (size, color) = rest.split_once(';').ok_or_else(invalid)?;
                        p.dash = Some(dash(style)?);
                        p.line_width = Some(width(
                            Length::parse_in(size.trim(), LengthContext::LineWidth)
                                .map_err(|_| invalid())?,
                        )?);
                        solid(color)?
                    });
                },
                (F::Inset(i), Scalar::Length(n)) => {
                    p.insets[usize::from(i)] = Some(n.emu().try_into().map_err(|_| invalid())?)
                },
                (F::Anchor, Scalar::Text(s)) => {
                    p.anchor = Some(
                        match s {
                            "top" => "t",
                            "center" => "ctr",
                            "bottom" => "b",
                            s => s,
                        }
                        .parse()
                        .map_err(|_| invalid())?,
                    )
                },
                (F::Direction, Scalar::Text(s)) => {
                    p.direction = Some(
                        match s {
                            "vertical" => "vert",
                            "horizontal" => "horz",
                            s => s,
                        }
                        .parse()
                        .map_err(|_| invalid())?,
                    )
                },
                (F::Shadow, Scalar::Bool(v)) => p.shadow = v,
                (F::Fit, Scalar::Bool(v)) => p.auto_fit = Some(v),
                (F::Wrap, Scalar::Text(s)) => {
                    let pos = p.placement.get_or_insert_default();
                    if pos.wrap.is_some() {
                        return Err(Error::new(Code::InvalidValue, "specify wrap only once"));
                    }
                    pos.wrap = Some(match s {
                        "behind" | "front" => {
                            pos.behind_text = Some(s == "behind");
                            "none"
                        },
                        _ => ["none", "square", "tight", "through", "topAndBottom"]
                            .into_iter()
                            .find(|v| v.eq_ignore_ascii_case(s))
                            .ok_or_else(invalid)?,
                    });
                },
                (F::Relative(h) | F::Offset(h) | F::Align(h), v) => {
                    let pos = p.placement.get_or_insert_default();
                    let axis = if h {
                        &mut pos.horizontal
                    } else {
                        &mut pos.vertical
                    };
                    if matches!(field, F::Align(_)) && axis.offset.is_some()
                        || matches!(field, F::Offset(_)) && axis.alignment.is_some()
                    {
                        return Err(Error::new(
                            Code::InvalidValue,
                            "specify either alignment or offset on each axis",
                        ));
                    }
                    match (field, v) {
                        (F::Offset(_), Scalar::Length(n)) => axis.offset = Some(n.emu()),
                        (F::Relative(_), Scalar::Text(s)) => axis.relative = Some(s.to_owned()),
                        (F::Align(_), Scalar::Text(s)) => axis.alignment = Some(s.to_owned()),
                        _ => return Err(invalid()),
                    }
                },
                _ => return Err(invalid()),
            }
            Ok(())
        })
        .map_err(|e| e.with_property_wire(key.as_str()))?;
    }
    Ok((p, text))
}

impl Docx {
    pub(super) fn set_shapes(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        props: &Props<'_>,
    ) -> Result<Commit> {
        self.apply_shapes(editor, nodes, props, None)
    }

    pub(crate) fn retry_box_text(
        &self,
        target: &crate::TargetArg<'_>,
        props: &Props<'_>,
        budget: usize,
        warnings: &mut Vec<Error>,
    ) -> Result<Option<Commit>> {
        let nodes = self.resolve_targets(target)?;
        if nodes.len() < 2 || nodes.iter().any(|node| node.kind != Kind::TextBox) {
            return Ok(None);
        }
        let editor = self.edit_for_write_with_snapshot_budget(budget)?;
        self.owner()
            .finish(self.apply_shapes(editor, &nodes, props, Some(warnings)))
            .map(Some)
    }

    fn apply_shapes(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        props: &Props<'_>,
        mut warnings: Option<&mut Vec<Error>>,
    ) -> Result<Commit> {
        let (change, _) = prepare(nodes[0].kind, props, Operation::Set)?;
        let mut edit = WorkEdit::from(self.eager_editor(editor)?)?;
        let WorkEdit::Eager(owner) = &mut edit else {
            return Err(refusal("drawing edits require the owning package"));
        };
        for node in nodes {
            let Value::Mark(mark) = &node.value else {
                return Err(invalid());
            };
            let context = |reason: &str| {
                Error::new(
                    Code::UnsupportedCapability,
                    format!("{} {reason}", node.canonical_path()),
                )
                .with_format(litchi_core::FileFormat::Docx)
            };
            let id = match mark.as_ref() {
                MarkValue::Shape(shape) => {
                    let path = node.address.steps();
                    if !matches!(path, [body, _, _] if body.kind == Kind::Body) {
                        return Err(context(if path.iter().any(|s| s.kind == Kind::Table) {
                            "cannot edit a drawing inside a table"
                        } else if path
                            .iter()
                            .any(|s| matches!(s.kind, Kind::Header | Kind::Footer))
                        {
                            "cannot edit a drawing in a header or footer"
                        } else {
                            "only drawings in direct body paragraphs can be edited"
                        }));
                    }
                    shape.drawing_id()
                },
                MarkValue::TextBox(t) if t.anchor == TextBoxAnchor::Vml => {
                    return Err(context("cannot edit a VML text box or fallback"));
                },
                MarkValue::TextBox(t) => t.id,
                _ => None,
            }
            .ok_or_else(|| context("the drawing has no valid identifier"))?;
            // The public point spelling rounds offsets to two decimals. Preserve
            // the stored EMUs when the caller passes that exact spelling back.
            let mut adjusted = std::borrow::Cow::Borrowed(&change);
            // The text projection joins paragraphs and soft breaks with LF.
            // Writing it back must preserve the original boundaries.
            if let MarkValue::TextBox(t) = mark.as_ref()
                && let Some(text) = &change.text
                && t.text() == *text
            {
                adjusted.to_mut().text = None;
            }
            if let MarkValue::Shape(shape) = mark.as_ref()
                && let Some(current) = shape.floating_position()
                && change.placement.is_some()
            {
                for (horizontal, key, offset) in [
                    (true, "anchor.x", current.horizontal.offset),
                    (false, "anchor.y", current.vertical.offset),
                ] {
                    if let Some(n) = offset
                        && let Some(value) =
                            props.get(crate::Key::wire(key)).and_then(|v| v.as_text())
                        && value == Length::from_emu(n).display(SIGNED_POINTS.style).to_string()
                    {
                        let position = adjusted.to_mut().placement.get_or_insert_default();
                        if horizontal {
                            position.horizontal.offset = None;
                        } else {
                            position.vertical.offset = None;
                        }
                    }
                }
            }
            let result = owner.set_shape(id, &adjusted).map_err(|error| {
                // Name the property, so that a caller who allows unsupported
                // properties still gets the others applied.
                if node.kind == Kind::TextBox
                    && adjusted.text.is_some()
                    && let Some((key, _)) = props
                        .iter()
                        .find(|(key, _)| key.eq_ignore_ascii_case("text"))
                    && let Some(message) = super::write::text_box::blocked_text(
                        self,
                        node.address.steps()[1].ordinal,
                        &error,
                    )
                {
                    return super::structure::property_error(
                        Error::new(Code::UnsupportedProperty, message),
                        key,
                    );
                }
                if let litchi_docx::document::Error::Refused { reason, .. } = error {
                    let path = path_with(node, None);
                    Error::new(
                        crate::error::refusal_code(reason.kind()),
                        format!("{path} {reason}"),
                    )
                    .with_format(litchi_core::FileFormat::Docx)
                } else {
                    error.into()
                }
            });
            if let Err(error) = result {
                if error.code() != Code::UnsupportedProperty || adjusted.text.is_none() {
                    return Err(error);
                }
                let Some(skipped) = warnings.as_deref_mut() else {
                    return Err(error);
                };
                skipped.push(error);
                adjusted.to_mut().text = None;
                owner.set_shape(id, &adjusted)?;
            }
        }
        edit.commit(self)
    }

    pub(super) fn add_shape(
        &self,
        editor: DocxEditor,
        parent: &Node<'_>,
        kind: Kind,
        props: &Props<'_>,
    ) -> Result<(Commit, Path<'static>)> {
        let (change, text) = prepare(kind, props, Operation::Add)?;
        let mut edit = WorkEdit::from(self.eager_editor(editor)?)?;
        let (path, new) = match parent.kind {
            Kind::Body => {
                let raw = edit.insert_paragraph(BodyAnchor::End, &NewParagraph::new())?;
                (ElementPath::new([ElementStep::Paragraph(raw)]), Some(raw))
            },
            Kind::Paragraph if kind == Kind::Shape => (element_path(parent)?, None),
            _ => return Err(refusal("add a shape or text box to the document body")),
        };
        let WorkEdit::Eager(owner) = &mut edit else {
            return Err(refusal("drawing edits require the owning package"));
        };
        let id = owner.insert_shape_at(
            &path,
            (kind == Kind::TextBox).then_some(text.as_str()),
            &change,
        )?;
        let commit = edit.commit(self)?;
        let result = if kind == Kind::TextBox {
            let i = text_boxes(commit.file())?
                .iter()
                .position(|t| t.shape.id == Some(id))
                .ok_or_else(invalid)?;
            path_with(parent, Some((kind, Position::new(i))))
        } else if let Some(raw) = new {
            let visible =
                super::nested::visible_child(self, commit.file(), parent, Kind::Paragraph, raw)?;
            let mut result = super::structure::paragraph_path(visible);
            result
                .push(Step::new("shape").with(Predicate::Index(Position::new(0))))
                .map_err(|_| invalid())?;
            result
        } else {
            let n = super::objects::items(self, &parent.value, kind)?.len();
            path_with(parent, Some((kind, Position::new(n))))
        };
        Ok((commit, result))
    }
}
