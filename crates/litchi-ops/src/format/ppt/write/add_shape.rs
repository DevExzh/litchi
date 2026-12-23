//! Insertion and placement of text shapes and free connectors.
use super::super::{children, spec};
use super::{
    Anchor, Code, Error, FileFormat, Kind, LimitKind, Node, Operation, Placement, Position, Ppt,
    Props, Result, SHAPE_WRITE_TABLE, Scalar, SemanticLimits, WriteCommit, admit_shape_props,
    admit_structural_targets, authored_charge, bound, elements, finish_commit, invalid_geometry,
    master_from_emu, native_anchor_error, stage_structural, unsupported_target,
};

pub(super) fn add_shape(
    file: &Ppt,
    parent: &Node<'_>,
    node: &crate::NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    use litchi_ppt::writer::ShapeKind;

    let slide = parent
        .slide()
        .filter(|_| parent.element() == Kind::Slide)
        .ok_or_else(|| {
            Error::new(Code::UnsupportedType, "PPT shapes require a slide parent")
                .with_format(FileFormat::Ppt)
        })?;
    admit_structural_targets(1, limits)?;
    let authored = authored_charge(node.props(), 1, limits)?;
    let connector = node.kind_name().eq_ignore_ascii_case("connector")
        || node.kind_name().eq_ignore_ascii_case("connection");
    let element = if connector {
        Kind::Connector
    } else {
        Kind::Shape
    };
    let mut preset = None;
    let (values, style, language) = if connector {
        let mut rest = Props::new();
        for (key, value) in node.props().iter() {
            if key.eq_ignore_ascii_case("shape") {
                if preset.is_some() {
                    return Err(invalid_geometry("duplicate connector preset"));
                }
                let (_, entry) = spec::CONNECTOR_FRAME.resolve("shape")?;
                preset = Some(entry.prepare(Operation::Add, value, |_, v| match v {
                    Some(Scalar::Token("straightConnector1")) => Ok(ShapeKind::Connector),
                    Some(Scalar::Token("bentConnector3")) => Ok(ShapeKind::BentConnector),
                    Some(Scalar::Token("curvedConnector3")) => Ok(ShapeKind::CurvedConnector),
                    _ => Err(invalid_geometry("invalid connector preset")),
                })?);
            } else {
                rest.push(key.reborrow(), value.reborrow());
            }
        }
        (
            admit_shape_props(&rest, element, limits)?,
            Default::default(),
            None,
        )
    } else {
        for (key, _) in node.props().iter() {
            if !SHAPE_WRITE_TABLE
                .lookup(key.as_str())
                .is_some_and(|(index, _)| spec::SHAPE_CAPABILITY_PROPS[index].access.add)
            {
                return Err(super::text::property_error(
                    key.as_str(),
                    Error::new(
                        Code::UnsupportedProperty,
                        "this property cannot be set on a new PPT shape",
                    ),
                ));
            }
        }
        let (props, style, language) = elements::body_values(file, &[], node.props(), limits)?;
        (admit_shape_props(&props, element, limits)?, style, language)
    };
    bound(
        LimitKind::StagedBytes,
        authored
            .saturating_add(values.charge())
            .saturating_add(size_of_val(&style)),
        limits.max_staged_bytes(),
    )?;
    let [x, y, Some(w), Some(h)] = values.geometry else {
        return Err(Error::new(
            Code::MissingProperty,
            "a new PPT shape requires width and height",
        )
        .with_format(FileFormat::Ppt));
    };
    let x = master_from_emu(x.unwrap_or(0), "x")?;
    let y = master_from_emu(y.unwrap_or(0), "y")?;
    let edge = |n| {
        i16::try_from(n)
            .map_err(|_| invalid_geometry("the PPT shape is outside the compact anchor range"))
    };
    let anchor = Anchor::small(
        edge(x)?,
        edge(y)?,
        edge(x + master_from_emu(w, "width")?)?,
        edge(y + master_from_emu(h, "height")?)?,
    )
    .map_err(native_anchor_error)?;
    let kind = if connector {
        preset.unwrap_or(ShapeKind::Connector)
    } else if node.kind_name().eq_ignore_ascii_case("textbox") {
        ShapeKind::TextBox
    } else {
        ShapeKind::Rectangle
    };
    let order = match (node.placement(), values.order) {
        (None | Some(Placement::End), order) => order,
        (Some(Placement::Start), None) => Some(Position::new(0)),
        (Some(Placement::Position(at)), None) => Some(*at),
        _ => {
            return Err(unsupported_target(
                "use a single stacking position for a new PPT shape",
            ));
        },
    };
    let mut text = values.text.unwrap_or_default();
    if text.contains('\n') {
        text = text.replace("\r\n", "\r").replace('\n', "\r");
    }
    let mut at = 0;
    let native = stage_structural(file, 1, limits, |edit| {
        let units = text.encode_utf16().count() + 1;
        let target = edit.append_shape(slide, kind, anchor, text)?;
        if !values.drawing.is_empty() {
            edit.set_drawing(target, None, &values.drawing)?;
        }
        if values.flips != [None; 2] {
            edit.set_shape_flip(target, values.flips[0], values.flips[1])?;
        }
        if style != Default::default() {
            edit.set_text_style(target, None, 0..units, &style)?;
        }
        if let Some(language) = language {
            edit.set_text_language(target, 0..units, language)?;
        }
        if let Some(position) = order {
            edit.set_shape_order(target, position)?;
        }
        at = order.unwrap_or(target.shape()).get();
        Ok(())
    })?;
    let commit = finish_commit(file, native, limits)?;
    // A native target counts all children. Paths count only direct shape siblings.
    let page = commit
        .after
        .reader()?
        .slide_at(slide.get())?
        .ok_or_else(|| unsupported_target("missing PPT slide"))?;
    let shapes = page.shapes()?;
    if connector && shapes.get(at).and_then(children::physical_kind) != Some(element) {
        return Err(unsupported_target(
            "the new connector did not reopen as a connector",
        ));
    }
    let ordinal = shapes
        .iter()
        .take(at)
        .filter(|s| children::physical_kind(s) == Some(element))
        .count();
    Ok((
        commit,
        crate::path::Path::from_steps([
            crate::path::Step::new("slide").with(crate::path::Predicate::Index(slide)),
            crate::path::Step::new(element.name())
                .with(crate::path::Predicate::Index(Position::new(ordinal))),
        ]),
    ))
}
