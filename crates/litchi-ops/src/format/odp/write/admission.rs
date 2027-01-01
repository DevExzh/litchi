//! Admit and coerce properties against the target's original styles.
use super::super::registry::{FRAME_WRITE_TABLE, GROUP_WRITE_TABLE, Setter};
use super::{Kind, Node, Values, bound, rgb, unsupported_target};
use crate::{
    Code, Error, PropValue, Result,
    props::Props,
    registry::Operation,
    transaction::{LimitKind, SemanticLimits},
    value::{Length, Scalar},
};
use litchi_core::FileFormat;

/// A font size as ODF points (`18pt`, `10.5pt`).
fn points(length: Length) -> litchi_odf_common::value::Length {
    // Rounded to four decimals, as the size is written in points.
    let points = (length.emu() as f64 / 12_700.0 * 10_000.0).round() / 10_000.0;
    litchi_odf_common::value::Length::new(points, litchi_odf_common::value::LengthUnit::Point)
}

/// Resolve the element-specific entry before coercion so add and set share
/// the same property handling for all drawing targets.
pub(super) fn admit(
    file: &super::Odp,
    target: Option<&Node<'_>>,
    kind: Kind,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Values> {
    if matches!(kind, Kind::Shape | Kind::Placeholder | Kind::Connector)
        && let Some((key, expanded, includes_dash)) =
            super::super::graphic::outline::compound(props, kind == Kind::Connector)?
    {
        return admit(file, target, kind, &expanded, limits).map_err(|error| {
            if error.property_wire() == Some("lineWidth")
                || error.property_wire() == Some("lineDash") && includes_dash
            {
                error.with_property_wire(key)
            } else {
                error
            }
        });
    }
    let operation = if target.is_some() {
        Operation::Set
    } else {
        Operation::Add
    };
    let mut values = Values::default();
    let mut current = None;
    let mut same_style = !matches!(kind, Kind::Cell | Kind::Notes);
    let mut position = false;
    let mut kerning = false;
    let mut all_scripts = false;
    let mut crop = super::super::crop::Crop::default();
    let mut crop_key = None;
    let mut paint = super::fill::Paint::default();
    let mut outline = super::super::graphic::outline::Edit::default();
    let mut clear_time = false;
    let mut seen = 0_u128;
    for (key, value) in props.iter() {
        let key = key.as_str();
        let property_entry;
        let (index, entry) = match kind {
            Kind::Media => FRAME_WRITE_TABLE.resolve(key),
            Kind::Slide
            | Kind::Chart
            | Kind::Ole
            | Kind::Picture
            | Kind::Shape
            | Kind::Placeholder
            | Kind::Paragraph
            | Kind::Notes
            | Kind::Comment
            | Kind::Run
            | Kind::Table
            | Kind::Connector
            | Kind::Cell => match super::super::registry::property_entry(kind, key) {
                Ok((index, mut entry)) => {
                    // A new slide can have an empty name. A rename cannot.
                    if target.is_none() && kind == Kind::Slide && entry.spec.name == "name" {
                        entry.constraint = crate::registry::Constraint::None;
                    }
                    property_entry = entry;
                    Ok((index, &property_entry))
                },
                Err(error) => Err(error),
            },
            Kind::Group => GROUP_WRITE_TABLE.resolve(key),

            _ => {
                return Err(unsupported_target(
                    "this ODP element has no writable properties",
                ));
            },
        }
        .map_err(|error| {
            error
                .with_format(FileFormat::Odp)
                .with_property_wire(key.to_owned())
        })?;
        let bit = 1_u128 << (index % 128);
        // New slides historically take the last supplied name.
        if seen & bit != 0
            && !(target.is_none() && kind == Kind::Slide && entry.spec.name == "name")
        {
            return Err(Error::new(
                Code::InvalidArgument,
                "an ODP property was assigned more than once",
            )
            .with_format(FileFormat::Odp)
            .with_property_wire(key));
        }
        seen |= bit;
        // Clearing is a distinct request even on a slide timed at zero.
        let clear_dash = matches!(entry.spec.name, "lineDash" | "lineDashPattern")
            && value
                .as_text()
                .is_some_and(|s| s.eq_ignore_ascii_case("none"));
        let opacity;
        let value = if (matches!(kind, Kind::Shape | Kind::Placeholder)
            && entry.spec.name == "opacity"
            || kind != Kind::Picture && entry.spec.name == "lineOpacity")
            && let Some(fraction) = percentage(value)
        {
            opacity = PropValue::Number(fraction);
            &opacity
        } else if matches!(kind, Kind::Shape | Kind::Placeholder)
            && value.is_null()
            && matches!(
                entry.spec.name,
                "gradient" | "image" | "pattern" | "fillRect"
            )
        {
            &PropValue::Text(std::borrow::Cow::Borrowed("none"))
        } else if clear_dash && entry.spec.name == "lineDash" {
            &PropValue::Text(std::borrow::Cow::Borrowed("solid"))
        } else if entry.spec.name == "advanceTime" && clears_timer(value) {
            clear_time = true;
            &PropValue::Int(0)
        } else if kind == Kind::Slide
            && value.is_null()
            && matches!(entry.spec.name, "background" | "transition")
        {
            &PropValue::Text(std::borrow::Cow::Borrowed("none"))
        } else {
            value
        };
        entry
            .prepare(operation, value, |setter, value| {
                use litchi_odp::scene::TextAttribute;
                if let Some(node) = target
                    && matches!(setter, Setter::Table(_))
                {
                    node.file().automatic_styles()?;
                }
                values.reads_style |= matches!(
                    setter,
                    Setter::Style(_)
                        | Setter::Strike
                        | Setter::Align
                        | Setter::Graphic(
                            litchi_odf_common::drawing::GraphicAttribute::WritingMode
                        )
                );
                let label = match setter {
                    Setter::Label(index) => Some(index),
                    Setter::Alt => Some(1),
                    Setter::Table(litchi_odp::scene::TableAttribute::Title) => Some(0),
                    _ => None,
                };
                if matches!(setter, Setter::Label(_) | Setter::Alt)
                    && let Some(Scalar::Text(text)) = &value
                    && !text.chars().all(litchi_core::xml::is_xml_char)
                {
                    return Err(Error::new(Code::InvalidValue, "a drawing label must be valid XML text"));
                }
                if let Some(index) = label
                    && let Some(shape) = target.and_then(Node::object)
                    && !shape.editable_labels()[index]
                    && let Some(Scalar::Text(text)) = &value
                    && [shape.title(), shape.description()][index] != Some(*text)
                {
                    return Err(Error::new(
                        Code::UnsupportedProperty,
                        "use a single SVG label without child markup",
                    ));
                }
                let mut same_position = false;
                if let Some(node) = target
                    && !matches!(kind, Kind::Cell | Kind::Notes)
                    && matches!(
                        setter,
                        Setter::Style(_)
                            | Setter::Strike
                            | Setter::Align
                            | Setter::Bold
                            | Setter::Italic
                            | Setter::Underline
                            | Setter::Size
                            | Setter::Color
                            | Setter::Font
                    )
                {
                    // A whole-story shortcut decides which runs to update
                    // from the current paragraph and run styles.
                    values.reads_style |= kind != Kind::Run;
                    let equal = agrees(&mut current, node, index, value)?;
                    if !equal && kind==Kind::Run {
                        check_inline(node,key)?;
                    }
                    same_style &= equal;
                    same_position =
                        equal && matches!(setter, Setter::Style(TextAttribute::Position));
                    // Preserve an existing RFC language tag verbatim, including
                    // variants outside the language/script/country writer.
                    if equal
                        && matches!(setter, Setter::Style(TextAttribute::Language))
                        && !props
                            .iter()
                            .any(|(key, _)| key.as_str().eq_ignore_ascii_case("text"))
                    {
                        return Ok(());
                    }
                }
                match setter {
                    Setter::Font => {
                        let Some(Scalar::Text(font)) = value else {
                            unreachable!("ODP font coercion requires text")
                        };
                        if kind == Kind::Run
                            && !font.is_empty()
                            && !TextAttribute::Asian.accepts(font)
                        {
                            return Err(Error::new(
                                Code::UnsupportedProperty,
                                "the font name cannot be stored on an ODP run",
                            ));
                        }
                        all_scripts |= entry.spec.name == "font";
                        if values.format.font.as_deref().is_some_and(|old| old != font) {
                            return Err(Error::new(
                                Code::InvalidArgument,
                                "font and font.latin disagree",
                            ));
                        }
                        values.format.font = Some(font.to_owned());
                    },
                    Setter::Style(attr) => {
                        if attr == TextAttribute::Position && std::mem::replace(&mut position, true)
                        {
                            return Err(Error::new(
                                Code::UnsupportedProperty,
                                "conflicting baseline properties",
                            ));
                        }
                        // Clearing a subscript that is already off must keep a
                        // superscript even when another property changes.
                        if same_position {
                            return Ok(());
                        }
                        if attr == TextAttribute::Kerning && std::mem::replace(&mut kerning, true) {
                            return Err(Error::new(
                                Code::UnsupportedProperty,
                                "specify either kern or kerning",
                            ));
                        }
                        if let Some(node) = target
                            && matches!(kind, Kind::Cell | Kind::Notes)
                        {
                            let equal = agrees(&mut current, node, index, value)?;
                            let text = props.iter().find(|(k, _)| k.eq_ignore_ascii_case("text"));
                            if equal && text.is_none() {
                                return Ok(());
                            }
                            if let Some((cell, _)) =
                                current.as_ref().and_then(super::super::node::Props::cell)
                                && (cell.is_repeated()
                                    || cell.is_covered()
                                    || cell.story().paragraphs().is_empty()
                                        && text
                                            .and_then(|(_, v)| v.as_text())
                                            .is_none_or(str::is_empty))
                            {
                                return Err(Error::new(
                                    Code::UnsupportedProperty,
                                    "the cell needs an independent text paragraph",
                                ));
                            }
                        }
                        super::super::text::stage(
                            &mut values.format,
                            attr,
                            entry.spec.name,
                            value.expect("style properties cannot be cleared"),
                        )?;
                    },
                    Setter::Placeholder => {
                        let Some(Scalar::Text(role)) = value else {unreachable!("placeholder role")};
                        values.role = Some(super::roles::role(file, target, role)?.to_owned());
                    },
                    Setter::Slide(i) => {
                        let Some(Scalar::Text(text)) = value else {
                            unreachable!("slide content")
                        };
                        bound(
                            LimitKind::StagedBytes,
                            text.len(),
                            limits.max_staged_bytes(),
                        )?;
                        let slide = values.slide.get_or_insert_default();
                        match i {
                            2 => slide.title = Some(text.to_owned()),
                            3 if target.is_some() => {
                                super::roles::check(file)?;
                                slide.layout = Some(text.to_owned());
                            },
                            3 => slide.layout = Some(super::super::slide::layout(file, text, false)?),
                            5 => slide.text = Some(text.to_owned()),
                            _ => slide.notes = Some(text.to_owned()),
                        }
                    },
                    Setter::Comment(i) => {
                        let Some(Scalar::Text(text)) = value else {
                            unreachable!("comment property")
                        };
                        bound(
                            LimitKind::StagedBytes,
                            text.len(),
                            limits.max_staged_bytes(),
                        )?;
                        if i == 2 && litchi_core::metadata::Timestamp::parse_exact(text).is_none() {
                            return Err(Error::new(
                                Code::InvalidValue,
                                "a comment date is an XML dateTime such as 2026-10-17T09:30:00Z",
                            ));
                        }
                        values.comment[i] = Some(text.to_owned());
                    },
                    Setter::Span(i) => {
                        let Some(Scalar::Int(n)) = value else {
                            unreachable!("cell span coercion")
                        };
                        if !(1..=65_535 - i64::from(i == 2)).contains(&n) {
                            return Err(Error::new(Code::InvalidValue, "invalid cell span"));
                        }
                        if values.span[usize::from(i % 2)]
                            .replace((n as u16 + u16::from(i == 2), key.to_owned()))
                            .is_some()
                        {
                            return Err(Error::new(
                                Code::UnsupportedProperty,
                                "a cell span was assigned twice",
                            ));
                        }
                    },
                    Setter::Table(key) => super::super::table::stage(
                        &mut values.table,
                        key,
                        value.expect("table property requires a value"),
                    )?,
                    Setter::Strike | Setter::Align => {
                        let Some(Scalar::Token(s)) = value else {
                            unreachable!("ODP formatting token")
                        };
                        if setter == Setter::Strike {
                            values.format.strike = litchi_odp::scene::Strike::parse(s);
                        } else {
                            values.format.align = litchi_odf_common::value::TextAlign::parse(s);
                        }
                    },
                    Setter::Crop(index) => {
                        let Some(Scalar::Text(value)) = value else {
                            unreachable!("picture crop")
                        };
                        values.reads_style = true;
                        crop.set(usize::from(index), value)?;
                        crop_key = Some(key);
                    },
                    Setter::Source => {
                        let Some(Scalar::Text(src)) = value else {
                            unreachable!("picture source")
                        };
                        values.src = Some(src.to_owned());
                    },
                    Setter::Label(index) => {
                        let Some(Scalar::Text(s)) = value else {
                            unreachable!("drawing label")
                        };
                        bound(LimitKind::StagedBytes, s.len(), limits.max_staged_bytes())?;
                        if s.trim() != s {
                            return Err(Error::new(
                                Code::UnsupportedProperty,
                                "shape labels cannot have outer whitespace",
                            ));
                        }
                        values.labels[index] = Some(s.to_owned());
                    },
                    Setter::Alt | Setter::Link => {
                        let Some(Scalar::Text(s)) = value else {
                            unreachable!("drawing text")
                        };
                        bound(LimitKind::StagedBytes, s.len(), limits.max_staged_bytes())?;
                        if setter == Setter::Alt {
                            if s.trim() != s {
                                return Err(Error::new(
                                    Code::UnsupportedProperty,
                                    "picture alt text cannot have outer whitespace",
                                ));
                            }
                            values.alt = Some(s.to_owned());
                        } else {
                            if s.is_empty() {
                                return Err(Error::new(
                                    Code::UnsupportedProperty,
                                    "use none to clear a link",
                                ));
                            }
                            if let Some(object) = target.and_then(Node::object)
                                && object.shared_link_members().is_some()
                                && super::super::picture::link(file, object).as_deref() != Some(s)
                            {
                                if !s.eq_ignore_ascii_case("none") {
                                    super::super::parts::shape_action(file.scene()?, s)?;
                                }
                                return Err(Error::new(
                                    Code::UnsupportedProperty,
                                    "this drawing shares a link with other drawings. Separate the link before editing its target",
                                ));
                            }
                            values.link = Some(s.to_owned());
                        }
                    },
                    Setter::Graphic(attr) => {
                        use litchi_odf_common::drawing::GraphicAttribute as Attr;
                        if matches!(
                            attr,
                            Attr::Fill
                                | Attr::FillGradientName
                                | Attr::FillHatchName
                                | Attr::FillImageName
                                | Attr::Repeat
                        ) {
                            let Some(Scalar::Text(s)) = value else {
                                unreachable!("ODP area paint")
                            };
                            if attr == Attr::Repeat
                                && let Some(node) = target
                            {
                                values.reads_style = true;
                                if !props.iter().any(|(k, _)| {
                                    ["width","height","image","imageFill","gradient","pattern","fill"].iter().any(|key|k.eq_ignore_ascii_case(key))
                                }) && agrees(&mut current, node, index, value)?
                                {
                                    return Ok(());
                                }
                            }
                            let attr = if attr == Attr::Fill
                                && s.contains(['-', ';', ','])
                                && crate::value::Color::parse(
                                    s,
                                    crate::value::ColorContext::Drawing,
                                )
                                .is_err()
                                && super::super::slide::other_background(s)
                            {
                                Attr::FillGradientName
                            } else {
                                attr
                            };
                            paint.stage(file, key, attr, s, &mut values.graphic, limits)?;
                            if attr != Attr::Fill {
                                return Ok(());
                            }
                        }
                        if attr == Attr::Opacity {
                            paint.opacity = Some(key);
                        }
                        let before = values.graphic.len();
                        let line = matches!(
                            attr,
                            Attr::Stroke | Attr::StrokeWidth | Attr::StrokeOpacity
                                | Attr::StrokeLineCap | Attr::StrokeLineJoin | Attr::StrokeDash
                                | Attr::MarkerStart | Attr::MarkerEnd
                                | Attr::MarkerStartWidth | Attr::MarkerEndWidth
                        );
                        let equal = if line && let Some(node) = target {
                            values.reads_style = true;
                            agrees(&mut current, node, index, value)?
                        } else {
                            false
                        };
                        if clear_dash {
                            let dashed = if let Some(node) = target && let Some(object) = node.object() {
                                node.scene().connector_effects(file.content_xml()?, object,
                                    file.automatic_styles()?, file.common_styles()?)[0]
                            } else { false };
                            outline.clear_dash(key, dashed)?;
                            if !dashed { return Ok(()); }
                        } else if line {
                            // A connector colour keeps its stored opacity.
                            outline.record(
                                key,
                                attr,
                                value,
                                equal || kind == Kind::Connector && attr == Attr::Stroke,
                            )?;
                        }
                        if equal {
                            return Ok(());
                        }
                        if matches!(attr, Attr::StrokeDash | Attr::MarkerStart | Attr::MarkerEnd) {
                            outline.stage(file, attr, value, &mut values.graphic)?;
                        } else {
                            super::super::graphic::stage(
                                &mut values.graphic,
                                target,
                                attr,
                                value.expect("graphic properties cannot be cleared"),
                                line,
                            )?;
                        }
                        if line
                            && kind == Kind::Connector
                            && !file.scene()?.can_style_connector(file.is_flat())
                        {
                            return Err(style_refusal());
                        }
                        if line
                            && !file.scene()?.can_write_outline(
                                file.content_xml()?,
                                target.and_then(Node::object),
                                &values.graphic[before..],
                            )
                        {
                            return Err(style_refusal());
                        }
                        let key = attr;
                        if let Some(node) = target
                            && let Some(object) = node.object()
                        {
                            let writable = node.scene().can_edit_graphic_style(
                                node.file().content_xml()?,
                                node.file().automatic_styles()?,
                                object,
                            );
                            if matches!(key, Attr::Fill | Attr::Opacity)
                                && !node.scene().can_sync_paint(
                                    node.file().content_xml()?,
                                    node.file().automatic_styles()?,
                                    object,
                                    &values.graphic[before..],
                                )
                            {
                                return Err(style_refusal());
                            }
                            if !writable
                                || key == litchi_odf_common::drawing::GraphicAttribute::ImageOpacity
                            {
                                values.reads_style = true;
                                if agrees(&mut current, node, index, value)? {
                                    values.graphic.truncate(before);
                                } else if !writable {
                                    return Err(style_refusal());
                                }
                            }
                        }
                    },
                    Setter::Placement(index) => {
                        let value = value.expect("placement cannot be cleared");
                        values.placement.get_or_insert_default().stage(
                            usize::from(index),
                            key,
                            value,
                        );
                    },
                    Setter::ZIndex => {
                        let Some(Scalar::Int(index)) = value else {
                            unreachable!("ODP stacking order requires an integer")
                        };
                        values.z_index = Some(u32::try_from(index).map_err(|_| {
                            Error::new(Code::InvalidValue, "invalid stacking order")
                        })?);
                    },
                    Setter::Text => {
                        let text = match value {
                            Some(Scalar::Text(text)) => text,
                            None => "",
                            _ => unreachable!("ODP text coercion returned a non-text scalar"),
                        };
                        bound(
                            LimitKind::StagedBytes,
                            text.len(),
                            limits.max_staged_bytes(),
                        )?;
                        if kind == Kind::Run && target.is_none() && text.contains(['\n', '\r']) {
                            return Err(Error::new(
                                Code::InvalidValue,
                                "run text cannot contain a line break",
                            ));
                        }
                        if let Some(node)=target && let super::Item::Run(owner,p,r)=node.item()
                            && let Some(item)=node.scene().story(owner).and_then(|s|s.paragraphs().get(*p)).and_then(|p|p.runs().get(*r))
                            && item.kind()==litchi_odp::scene::RunKind::Field && item.text() != text
                        {
                            return Err(Error::new(Code::UnsupportedProperty,"ODP field runs (page numbers, dates) are computed and cannot be set"));
                        }
                        if let Some(node) = target {
                            super::text::check_replacement(node, text)?;
                        }
                        if kind==Kind::Run && let Some(node)=target && node.text_member()?.as_deref()!=Some(text){
                            check_inline(node,key)?;
                        }
                        values.text = Some(text.to_owned());
                    },
                    Setter::Page(setting) => {
                        super::super::slide::stage(
                            &mut values.page,
                            setting,
                            value.expect("page value"),
                        )?;
                        if clear_time {
                            if values.page.advance_click == Some(false) {
                                return Err(Error::new(
                                    Code::UnsupportedProperty,
                                    "an ODP slide without a timer requires manual advance",
                                ));
                            }
                            values.page.advance_click = Some(true);
                        }
                        if let Some(node) = target
                            && let Some(page) =
                                node.slide_position().and_then(|i| node.scene().page(i))
                            && !node.scene().can_edit_page_style(
                                node.file().automatic_styles()?,
                                page,
                                &values.page,
                            )
                            && !agrees(&mut current, node, index, value)?
                        {
                            return Err(style_refusal());
                        }
                    },
                    Setter::Connector(i) => {
                        values.connector.get_or_insert_default().stage(i, value)?
                    },
                    Setter::Members => {
                        values.members = Some(match value {
                            Some(Scalar::Text(s)) => s.to_owned(),
                            Some(Scalar::List(items)) => items.join(","),
                            _ => unreachable!("group members"),
                        });
                    },
                    Setter::Ungroup => {
                        if matches!(value, Some(Scalar::Bool(true))) {
                            let scene = file.scene()?;
                            let xml = file.content_xml()?;
                            if props.len() != 1
                                || target.and_then(Node::object).is_none_or(|g|
                                    !scene.can_ungroup(xml, g)
                                        || !scene.can_reparent(xml, &mut g.children().iter()))
                            {
                                return Err(Error::new(
                                    Code::UnsupportedProperty,
                                    "ungroup needs a plain group and no other assignments",
                                ));
                            }
                            values.ungroup = true;
                        }
                    },
                    Setter::Name => {
                        let Some(Scalar::Text(name)) = value else {
                            unreachable!("ODP name coercion returned a non-text scalar");
                        };
                        if kind == Kind::Group && target.is_none() && !name.chars().all(litchi_core::xml::is_xml_char) {
                            return Err(Error::new(Code::InvalidValue, "a group name must be valid XML text"));
                        }
                        values.name = Some(name.to_owned());
                    },
                    Setter::X | Setter::Y | Setter::Width | Setter::Height => {
                        let Some(Scalar::Length(length)) = value else {
                            unreachable!("ODP geometry coercion returned a non-length scalar");
                        };
                        let index = match setter {
                            Setter::X => 0,
                            Setter::Y => 1,
                            Setter::Width => 2,
                            _ => 3,
                        };
                        if target.is_none()
                            && kind == Kind::Picture
                            && index >= 2
                            && length.emu() <= 0
                        {
                            return Err(Error::new(
                                Code::InvalidValue,
                                "picture extents must be positive",
                            ));
                        }
                        values.geometry[index] = Some(crate::format::odf_units::odf_length(length));
                    },
                    Setter::Bold | Setter::Italic | Setter::Underline => {
                        let Some(Scalar::Bool(flag)) = value else {
                            unreachable!("ODP boolean coercion returned a non-boolean scalar");
                        };
                        let slot = match setter {
                            Setter::Bold => &mut values.format.bold,
                            Setter::Italic => &mut values.format.italic,
                            _ => &mut values.format.underline,
                        };
                        *slot = Some(flag);
                    },
                    Setter::Size => {
                        let Some(Scalar::Length(length)) = value else {
                            unreachable!("ODP size coercion returned a non-length scalar");
                        };
                        if length.emu() <= 0 {
                            return Err(Error::new(
                                Code::OutOfRange,
                                "ODP font sizes are positive",
                            )
                            .with_property_wire("size"));
                        }
                        values.format.size = Some(points(length));
                    },
                    Setter::Color => {
                        let Some(Scalar::Color(color)) = value else {
                            unreachable!("ODP colour coercion returned a non-colour scalar");
                        };
                        values.format.color = Some(rgb(color)?);
                    },
                }
                Ok(())
            })
            .map_err(|error| {
                use crate::vocab::{TokenEnum, tokens::connector::Shape};
                let error = if kind == Kind::Run
                    && error.code() == Code::InvalidValue
                    && value.as_text().is_some_and(|s| match entry.spec.name {
                        "underline" => {
                            crate::vocab::tokens::Underline::ALL
                                .iter()
                                .any(|t| t.as_str().eq_ignore_ascii_case(s))
                                || s.eq_ignore_ascii_case("dbl")
                        },
                        "color" | "highlight" => {
                            crate::value::Color::parse(s, crate::value::ColorContext::Drawing)
                                .is_ok_and(|c| matches!(c.base(), crate::value::Base::Rgb(_)))
                        },
                        _ => false,
                    }) {
                    Error::new(
                        Code::UnsupportedProperty,
                        "ODP runs support single underline and opaque RGB colours",
                    )
                } else if kind == Kind::Connector
                    && entry.spec.name == "shape"
                    && value.as_text().is_some_and(|s| {
                        Shape::ALL
                            .iter()
                            .any(|v| v.as_str().eq_ignore_ascii_case(s))
                    })
                {
                    Error::new(
                        Code::UnsupportedProperty,
                        "ODP cannot fix the number of bends in this connector preset",
                    )
                } else if matches!(entry.spec.name, "opacity" | "lineOpacity") && percentage(value).is_some()
                {
                    Error::new(
                        Code::UnsupportedProperty,
                        "ODP opacity requires a fraction from zero to one",
                    )
                } else {
                    error
                };
                error.with_format(FileFormat::Odp).with_property_wire(key)
            })?;
    }
    if seen == 0
        && (target.is_some()
            || !matches!(
                kind,
                Kind::Paragraph | Kind::Run | Kind::Notes | Kind::Slide | Kind::Connector
            ))
    {
        return Err(Error::new(
            Code::InvalidArgument,
            "the ODP write has no writable property",
        )
        .with_format(FileFormat::Odp));
    }
    // The general font shortcut spans all scripts. A script-specific
    // font in the same call takes precedence regardless of input order.
    if all_scripts && let Some(font) = &values.format.font {
        use litchi_odp::scene::TextAttribute::{Asian, Complex};
        for attr in [Asian, Complex] {
            if !values.format.attributes.iter().any(|(key, _)| *key == attr) {
                values.format.attributes.push((attr, font.clone()));
            }
        }
    }
    if let Some(node) = target
        && same_style
        && !values.format.is_empty()
        && current
            .as_ref()
            .is_some_and(|p| p.scripts_agree(&values.format))
        && (values.text.is_none() || values.text.as_deref() == node.text_member()?.as_deref())
    {
        values.reads_style = true;
        // Changing the text area's writing mode replaces the value a
        // paragraph may inherit. Keep an explicit direction in that case.
        let mut requested = std::mem::take(&mut values.format);
        if values
            .graphic
            .iter()
            .any(|(key, _)| *key == litchi_odf_common::drawing::GraphicAttribute::WritingMode)
        {
            requested
                .attributes
                .retain(|(key, _)| *key == litchi_odp::scene::TextAttribute::WritingMode);
            values.format.attributes = requested.attributes;
        }
    }
    paint.finish(file, target, &mut values)?;
    outline.finish(target, &mut values.graphic)?;
    if let Some(key) = crop_key {
        let before = values.graphic.len();
        crop.apply(target, &mut values.graphic)
            .map_err(|e| e.with_format(FileFormat::Odp).with_property_wire(key))?;
        if target.is_none() {
            values.crop_key = Some(key.to_owned());
        } else if values.graphic.len() != before
            && let Some(node) = target
            && let Some(extent) = super::super::picture::size::existing(node)
        {
            super::super::picture::size::validate(&values.graphic, extent)
                .map_err(|e| e.with_format(FileFormat::Odp).with_property_wire(key))?;
        }
        if values.graphic.len() != before
            && let Some(node) = target
            && let Some(object) = node.object()
            && (!node.scene().can_write_clip()
                || !node.scene().can_edit_graphic_style(
                    node.file().content_xml()?,
                    node.file().automatic_styles()?,
                    object,
                ))
        {
            return Err(style_refusal()
                .with_format(FileFormat::Odp)
                .with_property_wire(key));
        }
    }
    Ok(values)
}

// OfficeCLI also accepts percentage opacity. Keep invalid numbers strict.
fn percentage(value: &PropValue<'_>) -> Option<f64> {
    let (n, min) = match value {
        PropValue::Int(n) => (*n as f64, 2.),
        PropValue::Number(n) => (*n, 2.),
        PropValue::Text(s) => {
            let s = s.trim();
            let min = if s.ends_with('%') { 0. } else { 2. };
            (s.strip_suffix('%').unwrap_or(s).parse::<f64>().ok()?, min)
        },
        _ => return None,
    };
    (min..=100.).contains(&n).then_some(n / 100.)
}

pub(super) fn style_refusal() -> Error {
    Error::new(
        Code::UnsupportedProperty,
        "the target style has missing or alternate namespace prefixes",
    )
}

/// Compare against the same original node for every key in one assignment.
#[inline(never)]
fn agrees<'a>(
    current: &mut Option<super::super::node::Props<'a>>,
    node: &'a Node<'_>,
    index: usize,
    value: Option<Scalar<'_>>,
) -> Result<bool> {
    if current.is_none() {
        *current = Some(super::super::node::Props::new(node)?);
    }
    Ok(current
        .as_ref()
        .and_then(|p| p.get(index))
        .is_some_and(|v| {
            if Some(v.as_scalar()) == value {
                return true;
            }
            let drawing = node.element() == Kind::Connector
                || matches!(node.element(), Kind::Shape | Kind::Placeholder)
                    && index >= super::super::spec::SHAPE_BASE.len();
            if drawing
                && let (Scalar::Text(old), Some(Scalar::Text(new))) = (v.as_scalar(), value)
                && let Some(rgb) = old.strip_prefix('#')
            {
                return rgb.eq_ignore_ascii_case(new.strip_prefix('#').unwrap_or(new));
            }
            // Points can round a more precise source length, including
            // font sizes PowerPoint stores in inches.
            if (node.element() == Kind::Run || drawing)
                && let (Scalar::Length(old), Some(Scalar::Length(requested))) =
                    (v.as_scalar(), value)
            {
                let shown = old
                    .display(if node.element() == Kind::Run {
                        crate::value::LengthStyle::Points
                    } else {
                        crate::value::LengthStyle::LineWidth
                    })
                    .to_string();
                return Length::parse(&shown).ok() == Some(requested);
            }
            false
        }))
}

fn clears_timer(value: &PropValue<'_>) -> bool {
    matches!(value, PropValue::Bool(false) | PropValue::Null)
        || value.as_text().is_some_and(|s| {
            let s = s.trim();
            s.is_empty() || s.eq_ignore_ascii_case("none") || s.eq_ignore_ascii_case("false")
        })
}

fn check_inline(node: &Node<'_>, key: &str) -> Result<()> {
    if let super::Item::Run(at, p, r) = node.item()
        && let Some(item) = node
            .scene()
            .story(at)
            .and_then(|s| s.paragraphs().get(*p))
            .and_then(|p| p.runs().get(*r))
        && (item.kind() == litchi_odp::scene::RunKind::Link || key.eq_ignore_ascii_case("text"))
        && !item.accepts_link_edit()
    {
        return Err(super::protected_link(key));
    }
    Ok(())
}
