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
use litchi_drawingml::{chart::edit::formatting::Fill, line::PresetDash};

#[derive(Clone, Copy)]
enum Field {
    Read,
    Alt,
    Geometry,
    Size(usize),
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
    Inset(usize),
    Direction,
    Anchor,
    Fit,
    Shadow,
    Text,
}

const fn entry(name: &'static str, ty: ValueType, field: Field) -> Entry<Field> {
    let access = match field {
        Field::Read => Access::ReadOnly,
        Field::Text | Field::Shadow => Access::Add(field),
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

pub(super) static SHAPE_PROPS: &[PropSpec] = &{
    let mut rows = [FIELDS[0].readable(); 26];
    let mut i = 0;
    while i < rows.len() {
        rows[i] = FIELDS[i].readable();
        rows[i].access.get = i < 18;
        i += 1;
    }
    rows
};

pub(super) static TEXT_BOX_PROPS: &[PropSpec] = &{
    let mut rows = [FIELDS[0].readable(); 29];
    let mut n = 1;
    let mut i = 1;
    while i < FIELDS.len() {
        if !matches!(FIELDS[i].access, Access::ReadOnly) {
            rows[n] = FIELDS[i].readable();
            rows[n].access.get = i == 2;
            n += 1;
        }
        i += 1;
    }
    rows
};

fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid DOCX shape property")
}

fn prepare(kind: Kind, props: &Props<'_>, operation: Operation) -> Result<(ShapeChange, String)> {
    let mut p = ShapeChange::default();
    let mut text = String::new();
    let mut compound = false;
    let mut gradient = None;
    let fields = if kind == Kind::TextBox {
        &FIELDS[..]
    } else {
        &FIELDS[..SHAPE_PROPS.len()]
    };
    for (key, value) in props.iter() {
        let mut row = *fields
            .iter()
            .find(|r| r.spec.name.eq_ignore_ascii_case(key.as_str()))
            .ok_or_else(|| {
                Error::new(Code::UnsupportedProperty, "unknown drawing property")
                    .with_property_wire(key.as_str().to_owned())
            })?;
        if matches!(row.spec.ty, ValueType::Color(_))
            && value
                .as_text()
                .is_some_and(|s| s.eq_ignore_ascii_case("none"))
        {
            row.spec.ty = ValueType::Text;
        }
        row.prepare(operation, value, |field, v| {
            use Field as F;
            let dash = |s: &str| PresetDash::from_token_ignore_case(s.trim()).ok_or_else(invalid);
            let solid = |s: &str| {
                fill(s.trim(), false)
                    .filter(|f| !matches!(f, Fill::Linear(..)))
                    .ok_or_else(invalid)
            };
            let width = |l: Length| u32::try_from(l.emu()).map_err(|_| invalid());
            match (field, v.ok_or_else(invalid)?) {
                (F::Text, Scalar::Text(s)) => text = s.to_owned(),
                (F::Alt, Scalar::Text(s)) => p.alt = Some(s.to_owned()),
                (F::Geometry, Scalar::Text(s)) => {
                    p.geometry = Some(s.parse().map_err(|_| invalid())?)
                },
                (F::Size(i), Scalar::Length(n)) => p.extent[i] = Some(n.emu()),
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
                    gradient = Some(fill(&s.replace(',', "-"), true).ok_or_else(invalid)?)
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
                    p.insets[i] = Some(n.emu().try_into().map_err(|_| invalid())?)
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
        })?;
    }
    p.fill = gradient.or(p.fill);
    Ok((p, text))
}

impl Docx {
    pub(super) fn set_shapes(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        props: &Props<'_>,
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
            let direct = matches!(node.address.steps(), [body,_,_] if body.kind==Kind::Body);
            let id = match mark.as_ref() {
                MarkValue::Shape(shape) if direct => shape.drawing_id(),
                MarkValue::TextBox(t) if t.anchor != TextBoxAnchor::Vml => t.id,
                _ => None,
            }
            .ok_or_else(|| refusal("select a DrawingML shape without a VML fallback"))?;
            owner.set_shape(id, &change)?;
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
            let i = super::marks::text_boxes(commit.file())?
                .iter()
                .position(|t| t.id == Some(id))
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
