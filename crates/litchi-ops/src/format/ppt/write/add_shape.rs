//! Insertion and placement of text shapes and connectors.
use super::super::{children, spec};
use super::add_slide::Refused;
use super::{
    Anchor, Code, Error, FileFormat, Kind, LimitKind, Node, Operation, Placement, Position, Ppt,
    Props, Result, SHAPE_WRITE_TABLE, SemanticLimits, ShapeValues, WriteCommit, admit_shape_props,
    admit_structural_targets, authored_charge, bound, elements, finish_commit, invalid_geometry,
    master_from_emu, native_anchor_error, stage_structural, unsupported_target,
};
use litchi_ppt::slide_order::ShapeCopy;
use litchi_ppt::text_edit::{TextLanguage, TextStyle};
use litchi_ppt::writer::ShapeKind;

/// Whether `add` calls this element a connector.
pub(crate) fn is_connector(kind: &str) -> bool {
    kind.eq_ignore_ascii_case("connector") || kind.eq_ignore_ascii_case("connection")
}

/// A checked shape or connector for the end or another position of a slide.
struct Drawing {
    slide: Position,
    element: Kind,
    kind: ShapeKind,
    anchor: Anchor,
    text: String,
    values: ShapeValues,
    binding: Option<super::connector::Binding>,
    style: TextStyle,
    language: Option<TextLanguage>,
    order: Option<Position>,
}

impl Drawing {
    fn prepare(
        file: &Ppt,
        parent: &Node<'_>,
        name: &str,
        props: &Props<'_>,
        placement: Option<&Placement<'_>>,
        limits: &SemanticLimits,
    ) -> Result<Self> {
        let slide = parent
            .slide()
            .filter(|_| parent.element() == Kind::Slide)
            .ok_or_else(|| {
                Error::new(Code::UnsupportedType, "PPT shapes require a slide parent")
                    .with_format(FileFormat::Ppt)
            })?;
        let authored = authored_charge(props, 1, limits)?;
        let connector = is_connector(name);
        let element = if connector {
            Kind::Connector
        } else {
            Kind::Shape
        };
        let mut preset = None;
        let mut binding = None;
        let (mut values, style, language) = if connector {
            let (mut values, request) = super::connector::parse(props, Operation::Add, limits)?;
            binding = request.resolve(file, slide, None, props, &values)?;
            preset = request.preset;
            if binding.is_some() {
                values.geometry = [None; 4];
            }
            values.geometry[2].get_or_insert(914400);
            values.geometry[3].get_or_insert(0);
            (values, Default::default(), None)
        } else {
            for (key, _) in props.iter() {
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
            let (props, style, language) = elements::body_values(file, &[], props, limits)?;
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
        } else if name.eq_ignore_ascii_case("textbox") {
            ShapeKind::TextBox
        } else {
            ShapeKind::Rectangle
        };
        let order = match (placement, values.order) {
            (None | Some(Placement::End), order) => order,
            (Some(Placement::Start), None) => Some(Position::new(0)),
            (Some(Placement::Position(at)), None) => Some(*at),
            _ => {
                return Err(unsupported_target(
                    "use a single stacking position for a new PPT shape",
                ));
            },
        };
        let mut text = values.text.take().unwrap_or_default();
        if text.contains('\n') {
            text = text.replace("\r\n", "\r").replace('\n', "\r");
        }
        Ok(Self {
            slide,
            element,
            kind,
            anchor,
            text,
            values,
            binding,
            style,
            language,
            order,
        })
    }

    /// Append the drawing and return its position among all shapes.
    fn stage(
        self,
        edit: &mut litchi_ppt::package::edit::Edit,
    ) -> std::result::Result<usize, litchi_ppt::package::edit::Error> {
        let units = self.text.encode_utf16().count() + 1;
        let target = edit.append_shape(self.slide, self.kind, self.anchor, self.text)?;
        if !self.values.drawing.is_empty() {
            edit.set_drawing(target, None, &self.values.drawing)?;
        }
        if let Some(binding) = self.binding {
            binding.stage(edit, target)?;
        } else if self.values.flips != [None; 2] {
            edit.set_shape_flip(target, self.values.flips[0], self.values.flips[1])?;
        }
        if self.style != Default::default() {
            edit.set_text_style(target, None, 0..units, &self.style)?;
        }
        if let Some(language) = self.language {
            edit.set_text_language(target, 0..units, language)?;
        }
        if let Some(position) = self.order {
            edit.set_shape_order(target, position)?;
        }
        Ok(self.order.unwrap_or(target.shape()).get())
    }

    /// Whether the finished shape refers to nothing else in its presentation,
    /// so that it can be made in another one.
    fn stands_alone(&self) -> bool {
        use litchi_ppt::slide_order::DrawingChange::{Image, KeepImage};
        self.binding.is_none()
            && self.style.font.is_none()
            && self.style.east_asian_font.is_none()
            && !self
                .values
                .drawing
                .iter()
                .any(|change| matches!(change, Image { .. } | KeepImage))
    }
}

/// Make the shapes on one slide of a small presentation and then copy them.
/// Each change of a shape is checked by reading its presentation again, which
/// would be slow for many shapes in a large one.
fn copied(
    file: &Ppt,
    drawings: Vec<Drawing>,
    limits: &SemanticLimits,
) -> std::result::Result<(litchi_ppt::Commit, Vec<Position>), Refused> {
    let crate::File::Ppt(small) = crate::create(FileFormat::Ppt).map_err(|_| Refused::Group)?
    else {
        return Err(Refused::Group);
    };
    let count = drawings.len();
    let copies: Vec<_> = drawings
        .iter()
        .map(|drawing| ShapeCopy {
            slide: drawing.slide,
            order: drawing.order,
        })
        .collect();
    let mut taken = 0;
    let made = stage_structural(&small, count, limits, |edit| {
        edit.insert_slide(Position::new(0))
    })
    .map_err(|_| Refused::Group)?;
    let mut edit = made.package().edit().map_err(|_| Refused::Group)?;
    let made = (|| {
        edit.join_drawing_changes()?;
        for drawing in drawings {
            taken += 1;
            Drawing {
                slide: Position::new(0),
                order: None,
                ..drawing
            }
            .stage(&mut edit)?;
        }
        taken = 0;
        edit.commit()
    })()
    .map_err(|_: litchi_ppt::package::edit::Error| match taken {
        0 => Refused::Group,
        taken => Refused::Item(taken - 1),
    })?;
    let mut positions = Vec::new();
    let native = stage_structural(file, count, limits, |edit| {
        positions = edit.copy_shapes(made.package(), &copies)?;
        Ok(())
    })
    .map_err(|_| Refused::Group)?;
    Ok((native, positions))
}

type Path = crate::path::Path<'static>;

fn path(slide: Position, element: Kind, ordinal: usize) -> Path {
    crate::path::Path::from_steps([
        crate::path::Step::new("slide").with(crate::path::Predicate::Index(slide)),
        crate::path::Step::new(element.name())
            .with(crate::path::Predicate::Index(Position::new(ordinal))),
    ])
}

/// The path kind of each direct drawing on a slide, in stacking order.
fn kinds(file: &Ppt, slide: Position) -> Result<Vec<Option<Kind>>> {
    let page = file
        .reader()?
        .slide_at(slide.get())?
        .ok_or_else(|| unsupported_target("missing PPT slide"))?;
    Ok(page.shapes()?.iter().map(children::physical_kind).collect())
}

/// A native position counts all drawings. Paths count only siblings of the
/// same kind.
fn ordinal(kinds: &[Option<Kind>], at: usize, element: Kind) -> usize {
    kinds
        .iter()
        .take(at)
        .filter(|k| **k == Some(element))
        .count()
}

pub(super) fn add_shape(
    file: &Ppt,
    parent: &Node<'_>,
    node: &crate::NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, Path)> {
    admit_structural_targets(1, limits)?;
    let drawing = Drawing::prepare(
        file,
        parent,
        node.kind_name(),
        node.props(),
        node.placement(),
        limits,
    )?;
    let (slide, element) = (drawing.slide, drawing.element);
    let mut at = 0;
    let native = stage_structural(file, 1, limits, |edit| {
        at = drawing.stage(edit)?;
        Ok(())
    })
    .map_err(|e| super::connector::annotate(e, node.props()))?;
    let commit = finish_commit(file, native, limits)?;
    let kinds = kinds(&commit.after, slide)?;
    if element == Kind::Connector && kinds.get(at) != Some(&Some(element)) {
        return Err(unsupported_target(
            "the new connector did not reopen as a connector",
        ));
    }
    let ordinal = ordinal(&kinds, at, element);
    Ok((commit, path(slide, element, ordinal)))
}

/// Append the drawings of a group in one revision. No item refers to
/// another one of the group.
pub(crate) fn append(
    file: &Ppt,
    items: &[crate::BatchItem<'_>],
    limits: &SemanticLimits,
) -> std::result::Result<(WriteCommit, Vec<Path>), Refused> {
    let group = |_| Refused::Group;
    file.admit_edit_for_write().map_err(group)?;
    let nav = super::Nav::new(file);
    let empty = Props::new();
    let mut drawings = Vec::with_capacity(items.len());
    for (i, item) in items.iter().enumerate() {
        let prepare = || {
            let parent = crate::path::raw::path(item.parent.as_deref().unwrap_or_default())?;
            let parent = crate::path::resolve::get(&nav, &parent)?;
            let name = item.kind.as_deref().unwrap_or_default();
            let props = item.props.as_ref().unwrap_or(&empty);
            Drawing::prepare(file, &parent, name, props, None, limits)
        };
        drawings.push(prepare().map_err(|_| Refused::Item(i))?);
    }
    let mut slides: Vec<(Position, Vec<Option<Kind>>)> = Vec::new();
    let mut paths = Vec::with_capacity(items.len());
    for drawing in &drawings {
        if !slides.iter().any(|(slide, _)| *slide == drawing.slide) {
            slides.push((drawing.slide, kinds(file, drawing.slide).map_err(group)?));
        }
    }
    let mut place = |slide, element, at: usize| {
        if let Some((_, kinds)) = slides.iter_mut().find(|(s, _)| *s == slide) {
            kinds.insert(at.min(kinds.len()), Some(element));
            paths.push(path(slide, element, ordinal(kinds, at, element)));
        }
    };
    let native = if drawings.iter().all(Drawing::stands_alone) {
        let kinds: Vec<_> = drawings.iter().map(|d| (d.slide, d.element)).collect();
        let (native, positions) = copied(file, drawings, limits)?;
        for ((slide, element), at) in kinds.into_iter().zip(positions) {
            place(slide, element, at.get());
        }
        native
    } else {
        let mut taken = 0;
        let mut accepted = false;
        stage_structural(file, items.len(), limits, |edit| {
            edit.join_drawing_changes()?;
            for drawing in drawings {
                taken += 1;
                let (slide, element) = (drawing.slide, drawing.element);
                place(slide, element, drawing.stage(edit)?);
            }
            accepted = true;
            Ok(())
        })
        .map_err(|_| match taken {
            taken if taken > 0 && !accepted => Refused::Item(taken - 1),
            _ => Refused::Group,
        })?
    };
    finish_commit(file, native, limits)
        .map(|commit| (commit, paths))
        .map_err(group)
}
