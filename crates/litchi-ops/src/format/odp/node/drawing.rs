//! Drawing properties, click targets and embedded media.
use super::{
    Cow, FrameContent, Item, Kind, Length, Node, Object, ObjectKind, ObjectRef, Odp, Result, Story,
    Value, count,
};

pub(super) fn graphic_value<'a>(
    file: &'a Odp,
    object: &Object,
    graphic: &std::cell::OnceCell<Option<litchi_odp::scene::parts::GraphicProperties<'a>>>,
    index: usize,
    key: &str,
) -> Option<Value<'static>> {
    if let Some(i) = index.checked_sub(super::super::spec::SHAPE_PROPS.len()) {
        return super::super::placement::read(file, object, None, i);
    }
    let attr = super::super::graphic::SHAPE[index - super::super::spec::SHAPE_BASE.len()].0;
    if attr == litchi_odf_common::drawing::GraphicAttribute::WritingMode {
        let vertical = file.scene().ok()?.vertical_text(
            file.content_xml().ok()?,
            object,
            file.automatic_styles().ok()?,
            file.common_styles().ok()?,
        )?;
        return Some(Value::Token(if vertical { "eaVert" } else { "horizontal" }));
    }
    let style = graphic.get_or_init(|| {
        object.style_name().or(object.text_style_name())?;
        file.scene().ok()?.graphic_properties(
            file.content_xml().ok()?,
            file.automatic_styles().ok()?,
            object,
        )
    });
    if attr == litchi_odf_common::drawing::GraphicAttribute::Repeat {
        return super::super::graphic::rect::read(style.as_ref()?, object);
    }
    if let Some(i) =
        index.checked_sub(super::super::spec::SHAPE_BASE.len() + super::super::graphic::LINE_START)
        && i < super::super::graphic::PEN.len()
    {
        return super::super::graphic::outline::cached(file, style.as_ref()?, i);
    }
    super::super::graphic::outline::read(file, style.as_ref()?, attr, key)
}

/// A chart, video, audio or equation object's value: the frame keys, then the
/// media or the equation.
pub(super) fn special_value<'a>(
    file: &'a Odp,
    reference: &ObjectRef,
    object: &'a Object,
    kind: Kind,
    key: &str,
) -> Option<Value<'a>> {
    if let Some(value) = object_value(object, key) {
        return Some(value);
    }
    if kind == Kind::Chart {
        if key != "chartType" {
            return None;
        }
        let chart = file.parts().ok()?.chart(reference)?;
        return Some(Value::Text(Cow::Borrowed(chart.chart_type.as_deref()?)));
    }
    if kind == Kind::Equation {
        return match key {
            "latex" => file
                .parts()
                .ok()?
                .equation(reference)?
                .latex
                .clone()
                .map(|latex| Value::Text(Cow::Owned(latex))),
            _ => None,
        };
    }
    let plugin = litchi_odp::scene::parts::plugin(file.content_xml().ok()?, object)?;
    let flag = |name: &str| {
        plugin
            .parameter(name)
            .map(|value| Value::Bool(value.eq_ignore_ascii_case("true")))
    };
    match key {
        "mediaType" => Some(Value::Text(Cow::Borrowed(if kind == Kind::Video {
            "video"
        } else {
            "audio"
        }))),
        "mimeType" => plugin
            .mime_type()
            .map(|mime| Value::Text(Cow::Owned(mime.to_owned()))),
        "loop" => flag("Loop"),
        "mute" => flag("Mute"),
        _ => None,
    }
}

/// A hyperlink node's `link` and `tooltip`: a shape's click action (a URL,
/// `slide[N]` or a jump name), else its first link run's; a link run's
/// target and `office:title`.
pub(super) fn link_values(node: &Node<'_>) -> Result<(Option<String>, Option<String>)> {
    let xml = node.file.content_xml()?;
    let scene = node.scene;
    let run_values = |run: &litchi_odp::scene::Run| {
        (
            run.href().map(str::to_owned),
            litchi_odp::scene::parts::link_title(xml, run),
        )
    };
    Ok(match &node.item {
        Item::RunLink(story, paragraph, run) => scene
            .story(story)
            .and_then(|story| story.paragraphs().get(*paragraph))
            .and_then(|paragraph| paragraph.runs().get(*run))
            .map_or((None, None), run_values),
        Item::ShapeLink(object) => {
            let Some(shape) = scene.object(object) else {
                return Ok((None, None));
            };
            if let Some(click) = litchi_odp::scene::parts::shape_click(xml, shape) {
                (super::super::parts::click_link(node.file, &click), None)
            } else {
                shape
                    .story()
                    .and_then(first_link_run)
                    .map_or((None, None), run_values)
            }
        },
        _ => (None, None),
    })
}

/// The first link run of a story.
pub(crate) fn first_link_run(story: &Story) -> Option<&litchi_odp::scene::Run> {
    story
        .paragraphs()
        .iter()
        .flat_map(|paragraph| paragraph.runs())
        .find(|run| run.kind() == litchi_odp::scene::RunKind::Link)
}

#[inline]
pub(super) fn object_value<'a>(object: &'a Object, key: &str) -> Option<Value<'a>> {
    let text = |value: Option<&'a str>| value.map(|value| Value::Text(Cow::Borrowed(value)));
    match key {
        "name" => text(object.name()),
        "id" => text(object.id()),
        "alt" if object.content() == FrameContent::Image => {
            text(object.description().or(object.title()))
        },
        "alt" => text(object.title().or(object.description())),
        "title" if object.editable_labels()[0] => text(object.title()),
        "description" if object.editable_labels()[1] => text(object.description()),
        "shapeType" => Some(Value::Text(Cow::Borrowed(shape_type(object)))),
        "placeholderType" => text(object.class()),
        "isTitle" => Some(Value::Bool(object.class() == Some("title"))),
        "source" => text(object.href()),
        "x" => position(object, 0),
        "y" => position(object, 1),
        "width" => length(object.width()),
        "height" => length(object.height()),
        "zorder" => object
            .z_index()
            .and_then(|value| value.trim().parse::<i64>().ok().filter(|z| *z >= 0))
            .map(Value::Int),
        "style" => match object.table() {
            Some(table) => text(table.style_name()),
            None => text(object.style_name()),
        },
        "rows" => object.table().map(|table| count(table.rows().len())),
        "cols" => object.table().map(|table| count(table.columns())),
        _ => None,
    }
}

fn position(object: &Object, axis: usize) -> Option<Value<'static>> {
    if let Some(corner) = super::super::placement::turned_position(object) {
        return Some(Value::Length(corner[axis]));
    }
    length(
        object
            .translation()
            .map(|xy| xy[axis])
            .or_else(|| [object.x(), object.y()][axis]),
    )
}

/// The ODF drawing element name of a shape.
fn shape_type(object: &Object) -> &'static str {
    match object.kind() {
        ObjectKind::Frame => match object.content() {
            FrameContent::TextBox => "textBox",
            _ => "frame",
        },
        ObjectKind::Rectangle => "rect",
        ObjectKind::Ellipse => "ellipse",
        ObjectKind::Line => "line",
        ObjectKind::Connector => "connector",
        ObjectKind::CustomShape => "customShape",
        ObjectKind::Polygon => "polygon",
        ObjectKind::Annotation => "caption",
        ObjectKind::Control => "control",
        ObjectKind::Group => "group",
        ObjectKind::PageThumbnail => "pageThumbnail",
        ObjectKind::Scene3d => "scene3d",
        _ => "shape",
    }
}

/// An ODF length attribute as a unified length.
pub(super) fn length(value: Option<&str>) -> Option<Value<'static>> {
    Length::parse(value?.trim()).ok().map(Value::Length)
}
