//! Insertion and placement of text shapes and connectors.
use super::super::{children, spec};
use super::add_slide::Refused;
use super::fonts::NewFonts;
use super::{
    Anchor, Code, Error, FileFormat, Kind, LimitKind, Node, Operation, Placement, Position, Ppt,
    Props, Result, SHAPE_WRITE_TABLE, SemanticLimits, ShapeValues, WriteCommit, admit_shape_props,
    admit_structural_targets, authored_charge, bound, elements, finish_commit, invalid_geometry,
    master_from_emu, native_anchor_error, stage_structural, unsupported_target,
};
use litchi_ppt::slide_order::{Attachment, ShapeCopy, ShapeRef};
use litchi_ppt::text_edit::{TextLanguage, TextStyle};
use litchi_ppt::writer::ShapeKind;

/// Whether `add` calls this element a connector.
pub(crate) fn is_connector(kind: &str) -> bool {
    kind.eq_ignore_ascii_case("connector") || kind.eq_ignore_ascii_case("connection")
}

/// The shapes and connectors that share one binary revision.
pub(crate) const DRAWINGS: usize = 4096;
/// How many of them are made at once. Each change of a shape reads the
/// presentation that it is made in.
const BLOCK: usize = 64;

/// Group replay uses a native preset and sparse, zero-based adjustment
/// slots on creation. Ordinary geometry names still go through the registry.
fn shape_values(props: &Props<'_>, limits: &SemanticLimits) -> Result<ShapeValues> {
    let Some((key, geometry)) = props.iter().find_map(|(k, v)| {
        if !k.eq_ignore_ascii_case("geometry") {
            return None;
        }
        Some((k.as_str(), v.as_text()?.strip_prefix("ppt:")?))
    }) else {
        return admit_shape_props(props, Kind::Shape, limits);
    };
    let mut fields = geometry.split(',');
    let invalid = || invalid_geometry("invalid PPT preset adjustments").with_property_wire(key);
    let preset = fields
        .next()
        .and_then(|v| v.parse::<u16>().ok())
        .filter(|&kind| DrawingChange::restorable_preset(kind))
        .ok_or_else(invalid)?;
    let rest: Props<'_> = props
        .iter()
        .filter(|(k, _)| !k.eq_ignore_ascii_case("geometry"))
        .map(|(k, v)| (k.reborrow(), v.reborrow()))
        .collect();
    if rest.len() + 1 != props.len() {
        return Err(invalid());
    }
    let mut values = admit_shape_props(&rest, Kind::Shape, limits)?;
    use litchi_ppt::slide_order::DrawingChange;
    values.drawing.push(DrawingChange::Preset(preset));
    let mut seen = 0u16;
    for field in fields {
        let (i, n) = field.split_once('=').ok_or_else(invalid)?;
        let i = i
            .parse::<u16>()
            .ok()
            .filter(|i| *i < 10)
            .ok_or_else(invalid)?;
        if seen & (1 << i) != 0 {
            return Err(invalid());
        }
        seen |= 1 << i;
        values.drawing.push(DrawingChange::Scalar(
            litchi_ppt::odraw::prop::Id::from(327 + i),
            n.parse().map_err(|_| invalid())?,
        ));
    }
    if seen == 0 {
        return Err(invalid());
    }
    Ok(values)
}

/// A checked shape or connector for the end or another position of a slide.
struct Drawing {
    slide: Position,
    element: Kind,
    kind: ShapeKind,
    anchor: Anchor,
    picture: Option<litchi_ppt::package::edit::PictureSource>,
    text: String,
    values: ShapeValues,
    attachment: Option<Attachment>,
    style: TextStyle,
    language: Option<TextLanguage>,
    order: Option<Position>,
    click: Option<litchi_ppt::hyperlink::Click>,
}

impl Drawing {
    fn prepare(
        file: &Ppt,
        parent: &Node<'_>,
        name: &str,
        props: &Props<'_>,
        placement: Option<&Placement<'_>>,
        page: Option<&Page>,
        fonts: &mut NewFonts,
        limits: &SemanticLimits,
    ) -> Result<Self> {
        let slide = parent
            .slide()
            .filter(|_| {
                parent.element() == Kind::Slide || page.is_none() && parent.element() == Kind::Group
            })
            .ok_or_else(|| {
                Error::new(Code::UnsupportedType, "PPT shapes require a slide parent")
                    .with_format(FileFormat::Ppt)
            })?;
        let authored = authored_charge(props, 1, limits)?;
        let connector = is_connector(name);
        let element = if connector {
            Kind::Connector
        } else if <Kind as crate::path::navigate::ElementKind>::from_name(
            &name.to_ascii_lowercase(),
        ) == Some(Kind::Picture)
        {
            Kind::Picture
        } else {
            Kind::Shape
        };
        let mut picture = None;
        let mut click = None;
        let mut preset = None;
        let mut attachment = None;
        let (mut values, style, language) = if connector {
            let (mut values, request) = super::connector::parse(props, Operation::Add, limits)?;
            attachment = match page {
                Some(page) => {
                    let find = |path: &str| page.find(file, path);
                    request.attach(&find, None, [None; 2], props, &values)?
                },
                None => request.resolve(file, slide, None, props, &values)?,
            };
            preset = request.preset;
            if attachment.is_some() {
                values.geometry = [None; 4];
            }
            values.geometry[2].get_or_insert(914400);
            values.geometry[3].get_or_insert(0);
            (values, Default::default(), None)
        } else if element == Kind::Picture {
            let mut values = if props.is_empty() {
                ShapeValues::default()
            } else {
                admit_shape_props(props, element, limits)?
            };
            picture = Some(
                super::picture::source(file, values.source.as_deref(), limits)
                    .map_err(|error| super::text::authored_key(error, props))?,
            );
            values.geometry[2].get_or_insert(914400);
            values.geometry[3].get_or_insert(914400);
            (values, Default::default(), None)
        } else {
            let mut other = Props::new();
            let mut link = Props::new();
            let props = if props.iter().any(|(k, _)| spec::is_link_key(k.as_str())) {
                for (key, value) in props.iter() {
                    if spec::is_link_key(key.as_str()) {
                        link.push(key.reborrow(), value.reborrow());
                    } else {
                        other.push(key.reborrow(), value.reborrow());
                    }
                }
                let assignment =
                    elements::admit_link(&link, Operation::Add, file.slide_count()?, limits)
                        .map_err(|e| {
                            if e.code() == Code::UnsupportedCapability {
                                super::text::authored_key(
                                    super::presentation::named_error(e, "link"),
                                    props,
                                )
                            } else {
                                e
                            }
                        })?;
                let tooltip = assignment.tooltip.flatten();
                let target = assignment.link.flatten();
                if tooltip.is_some()
                    && matches!(target, None | Some(litchi_ppt::hyperlink::Target::Jump(_)))
                {
                    return Err(super::text::authored_key(
                        Error::new(Code::UnsupportedProperty, "a tooltip requires a hyperlink")
                            .with_format(FileFormat::Ppt)
                            .with_property_wire("tooltip"),
                        props,
                    ));
                }
                click = target.map(|target| litchi_ppt::hyperlink::Click { target, tooltip });
                &other
            } else {
                props
            };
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
            let (props, style, language) =
                elements::body_values(file, &[], Operation::Set, props, limits, fonts)?;
            let values = shape_values(&props, limits)?;
            (values, style, language)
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
            picture,
            text,
            values,
            attachment,
            style,
            language,
            order,
            click,
        })
    }

    /// Append the drawing and return its position among all shapes.
    fn stage(
        self,
        edit: &mut litchi_ppt::package::edit::Edit,
    ) -> std::result::Result<usize, litchi_ppt::package::edit::Error> {
        let units = self.text.encode_utf16().count() + 1;
        let target = if let Some(source) = self.picture {
            edit.append_picture(self.slide, self.anchor, source)?
        } else {
            edit.append_shape(self.slide, self.kind, self.anchor, self.text)?
        };
        if !self.values.drawing.is_empty() {
            edit.set_drawing(target, None, &self.values.drawing)?;
        }
        if let Some(line) = &self.attachment {
            super::connector::stage(line, edit, target)?;
        } else if self.values.flips != [None; 2] {
            edit.set_shape_flip(target, self.values.flips[0], self.values.flips[1])?;
        }
        if self.style != Default::default() {
            edit.set_text_style(target, None, 0..units, &self.style)?;
        }
        if let Some(language) = self.language {
            edit.set_text_language(target, 0..units, language)?;
        }
        if let Some(click) = self.click {
            edit.set_shape_hyperlink(target, Some(&click))?;
        }
        if let Some(position) = self.order {
            edit.set_shape_order(target, position)?;
        }
        Ok(self.order.unwrap_or(target.shape()).get())
    }

    /// Whether the shape can be made in another presentation. It keeps the
    /// numbers of its fonts, which are those of this one.
    fn stands_alone(&self) -> bool {
        use litchi_ppt::slide_order::DrawingChange::{Image, KeepImage};
        self.click.is_none()
            && !self
                .values
                .drawing
                .iter()
                .any(|change| matches!(change, Image { .. } | KeepImage))
    }
}

/// Make shapes on the one slide of a small presentation, to copy them from
/// there. An error names the shape, or none.
fn donor(
    presentation: &litchi_ppt::Presentation,
    drawings: Vec<Drawing>,
    limits: &SemanticLimits,
) -> std::result::Result<litchi_ppt::Package, Option<usize>> {
    let Ok(crate::File::Ppt(small)) = crate::create(FileFormat::Ppt) else {
        return Err(None);
    };
    let made = stage_structural(&small, 1, limits, |edit| {
        edit.insert_slide(Position::new(0))
    })
    .map_err(|_| None)?;
    let mut edit = made.package().edit().map_err(|_| None)?;
    let mut taken = None;
    let made = (|| {
        for (at, mut drawing) in drawings.into_iter().enumerate() {
            taken = Some(at);
            edit.draft_shapes_for(presentation, drawing.slide)?;
            // The copy is mirrored when it is attached.
            if drawing.attachment.take().is_some() {
                drawing.values.flips = [None; 2];
            }
            Drawing {
                slide: Position::new(0),
                order: None,
                ..drawing
            }
            .stage(&mut edit)?;
        }
        taken = None;
        edit.commit()
    })();
    made.map(|commit| commit.into_parts().0)
        .map_err(|_: litchi_ppt::package::edit::Error| taken)
}

type Path = crate::path::Path<'static>;

pub(super) fn path(slide: Position, element: Kind, ordinal: usize) -> Path {
    crate::path::Path::from_steps([
        crate::path::Step::new("slide").with(crate::path::Predicate::Index(slide)),
        crate::path::Step::new(element.name())
            .with(crate::path::Predicate::Index(Position::new(ordinal))),
    ])
}

/// The direct drawings of a slide in stacking order, with the additions of
/// a group.
struct Page {
    slide: Position,
    shapes: Vec<(Option<Kind>, ShapeRef)>,
    changed: bool,
}

impl Page {
    fn read(file: &Ppt, slide: Position) -> Result<Self> {
        let page = file
            .reader()?
            .slide_at(slide.get())?
            .ok_or_else(|| unsupported_target("missing PPT slide"))?;
        let shapes = page
            .shapes()?
            .iter()
            .map(|shape| (children::physical_kind(shape), ShapeRef::Id(shape.id())))
            .collect();
        Ok(Self {
            slide,
            shapes,
            changed: false,
        })
    }

    /// The drawing that a connector end names. A path that needs more than
    /// the positions on this slide, or its last drawing of a kind, is looked up in the file, which does not
    /// have the additions.
    fn find(&self, file: &Ppt, path: &str) -> Option<ShapeRef> {
        let position = || {
            let (slide, rest) = path.strip_prefix("/slide[")?.split_once("]/")?;
            let (name, at) = rest.strip_suffix(']')?.split_once('[')?;
            let element = [Kind::Shape, Kind::Picture, Kind::Group, Kind::Table]
                .into_iter()
                .find(|kind| kind.name() == name)?;
            let at = if at == "last()" {
                let same = self
                    .shapes
                    .iter()
                    .filter(|(kind, _)| *kind == Some(element));
                same.count()
            } else {
                at.parse().ok()?
            };
            let at = at.checked_sub(1)?;
            (slide.parse::<usize>().ok()?.checked_sub(1)? == self.slide.get())
                .then_some((element, at))
        };
        if let Some((element, at)) = position() {
            return self
                .shapes
                .iter()
                .filter(|(kind, _)| *kind == Some(element))
                .nth(at)
                .map(|(_, shape)| *shape);
        }
        if self.changed {
            return None;
        }
        super::connector::target(file, self.slide, path).map(ShapeRef::Id)
    }

    /// The path of the drawing at a native position, which counts drawings
    /// of all kinds. Paths count only siblings of the same kind.
    fn path(&self, at: usize, element: Kind) -> Path {
        let before = self.shapes.iter().take(at);
        path(
            self.slide,
            element,
            before.filter(|(kind, _)| *kind == Some(element)).count(),
        )
    }
}

pub(super) fn add_shape(
    file: &Ppt,
    parent: &Node<'_>,
    node: &crate::NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, Path)> {
    admit_structural_targets(1, limits)?;
    let mut fonts = NewFonts::default();
    let mut drawing = Drawing::prepare(
        file,
        parent,
        node.kind_name(),
        node.props(),
        node.placement(),
        None,
        &mut fonts,
        limits,
    )?;
    let (slide, element) = (drawing.slide, drawing.element);
    let mut at = 0;
    let mut added = 0;
    let group = parent
        .shape_item()
        .filter(|_| parent.element() == Kind::Group);
    let mut position = 0;
    if group.is_some() {
        let len = parent
            .shape()
            .and_then(|s| s.as_group())
            .ok_or_else(|| unsupported_target("missing PPT group"))?
            .children()
            .len();
        position = drawing.order.take().map_or(len, Position::get);
        if position > len {
            return Err(super::text::authored_key(
                invalid_geometry("choose a position among the group members")
                    .with_property_wire("zorder"),
                node.props(),
            ));
        }
    }
    let native = stage_structural(file, 1 + fonts.len(), limits, |edit| {
        fonts.stage(edit)?;
        at = drawing.stage(edit)?;
        if let Some(group) = group {
            added = edit.nest_drawing(
                super::NativeTarget::new(slide, Position::new(at)),
                &group.path,
                position,
            )?;
        }
        Ok(())
    })
    .map_err(|e| super::connector::annotate(e, node.props()))?;
    let commit = finish_commit(file, native, limits)?;
    if let Some(group) = group {
        let missing = || {
            unsupported_target(
                "the added PPT drawing did not reopen at the requested group position",
            )
        };
        let page = commit
            .after
            .reader()?
            .slide_at(slide.get())?
            .ok_or_else(missing)?;
        let mut level = page.shapes()?;
        for &i in group.path.iter() {
            level = level
                .get(i)
                .and_then(|s| s.as_group())
                .ok_or_else(missing)?
                .children();
        }
        if level
            .get(position)
            .is_none_or(|s| s.id() != added || children::physical_kind(s) != Some(element))
        {
            return Err(missing());
        }
        let ordinal = level[..position]
            .iter()
            .filter(|s| children::physical_kind(s) == Some(element))
            .count();
        let step = crate::node::PathStep::at(element.name(), Position::new(ordinal)).to_step();
        let path = Path::from_steps(
            parent
                .steps()
                .iter()
                .cloned()
                .map(|s| s.to_step())
                .chain([step]),
        );
        return Ok((commit, path));
    }
    let page = Page::read(&commit.after, slide)?;
    if matches!(element, Kind::Connector | Kind::Picture)
        && page.shapes.get(at).is_none_or(|s| s.0 != Some(element))
    {
        return Err(unsupported_target(
            "the new drawing did not reopen with the expected type",
        ));
    }
    let path = page.path(at, element);
    Ok((commit, path))
}

/// Append the drawings of a group in one revision. A connector can join
/// shapes of the same group.
pub(crate) fn append(
    file: &Ppt,
    items: &[crate::BatchItem<'_>],
    limits: &SemanticLimits,
) -> std::result::Result<(WriteCommit, Vec<Path>), Refused> {
    let group = |_| Refused::Group;
    file.admit_edit_for_write().map_err(group)?;
    let nav = super::Nav::new(file);
    let empty = Props::new();
    let mut pages: Vec<Page> = Vec::new();
    let mut paths = Vec::with_capacity(items.len());
    let mut copies = Vec::with_capacity(items.len());
    let mut donors = Vec::new();
    let mut fonts = NewFonts::default();
    // The presentation with the new fonts, and how many it has.
    let mut named = None;
    for (block, part) in items.chunks(BLOCK).enumerate() {
        let start = block * BLOCK;
        let mut drawings = Vec::with_capacity(part.len());
        for (item, i) in part.iter().zip(start..) {
            let mut prepare = || {
                let parent = crate::path::raw::path(item.parent.as_deref().unwrap_or_default())?;
                let parent = crate::path::resolve::get(&nav, &parent)?;
                let slide = parent
                    .slide()
                    .ok_or_else(|| unsupported_target("missing PPT slide"))?;
                let at = match pages.iter().rposition(|page| page.slide == slide) {
                    Some(at) => at,
                    None => {
                        pages.push(Page::read(file, slide)?);
                        pages.len() - 1
                    },
                };
                let page = &mut pages[at];
                let name = item.kind.as_deref().unwrap_or_default();
                let props = item.props.as_ref().unwrap_or(&empty);
                let drawing = Drawing::prepare(
                    file,
                    &parent,
                    name,
                    props,
                    None,
                    Some(page),
                    &mut fonts,
                    limits,
                )?;
                if !drawing.stands_alone() {
                    return Err(unsupported_target("a picture needs its own presentation"));
                }
                let at = drawing.order.map_or(page.shapes.len(), Position::get);
                if at > page.shapes.len() {
                    return Err(invalid_geometry("invalid stacking position"));
                }
                paths.push(page.path(at, drawing.element));
                let shape = (Some(drawing.element), ShapeRef::Copy(i));
                page.shapes.insert(at, shape);
                page.changed = true;
                Ok(drawing)
            };
            drawings.push(prepare().map_err(|_| Refused::Item(i))?);
        }
        copies.extend(drawings.iter().map(|drawing| ShapeCopy {
            slide: drawing.slide,
            order: drawing.order,
            attachment: drawing.attachment,
        }));
        if named
            .as_ref()
            .is_none_or(|(_, count)| *count != fonts.len())
        {
            let presentation = if fonts.len() == 0 {
                file.reader().map_err(group)?.clone()
            } else {
                let made = stage_structural(file, fonts.len(), limits, |edit| fonts.stage(edit))
                    .map_err(group)?;
                let presentation = made.package().presentation();
                presentation.map_err(|_: litchi_ppt::Error| Refused::Group)?
            };
            named = Some((presentation, fonts.len()));
        }
        let Some((presentation, _)) = &named else {
            return Err(Refused::Group);
        };
        donors.push(
            donor(presentation, drawings, limits).map_err(|at| match at {
                Some(at) => Refused::Item(start + at),
                None => Refused::Group,
            })?,
        );
    }
    let native = stage_structural(file, items.len() + fonts.len(), limits, |edit| {
        fonts.stage(edit)?;
        edit.copy_shapes(&donors, &copies).map(drop)
    })
    .map_err(group)?;
    finish_commit(file, native, limits)
        .map(|commit| (commit, paths))
        .map_err(group)
}
