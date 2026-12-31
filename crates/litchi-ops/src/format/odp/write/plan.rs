//! Assemble a property set on the addressed nodes.
use super::text;
use super::{
    Attribute, Change, Code, Error, FileFormat, Item, Kind, LimitKind, Node, Plan, Props, Result,
    SemanticLimits, StoryRef, Values, admit, bound, connector, format_story, shape_click_change,
    unsupported_target,
};
/// Plan a set on resolved nodes.
pub(crate) fn plan_set(
    nodes: &[Node<'_>],
    props: &Props<'_>,
    limits: &SemanticLimits,
    replay: bool,
) -> Result<Plan> {
    let mut plan = Plan::default();
    for node in nodes {
        let mut values = admit(node.file(), Some(node), node.element(), props, limits)?;
        if let Some(slide) = &mut values.slide
            && let Some(name) = &mut slide.layout
        {
            *name = super::super::slide::layout(node.file(), name, replay).map_err(|error| {
                let wire = props
                    .iter()
                    .find(|(key, _)| key.eq_ignore_ascii_case("layout"))
                    .map_or("layout", |(key, _)| key.as_str());
                error.with_format(FileFormat::Odp).with_property_wire(wire)
            })?;
        }
        if values.span.iter().any(Option::is_some) {
            plan.separate = true;
            super::super::table::merge(node, &values.span, nodes.len(), &mut plan)?;
        }
        if let Item::Object(object, Kind::Group) = node.item()
            && values.ungroup
        {
            plan.separate = true;
            plan.cell_text.push(Change::Ungroup {
                object: object.clone(),
            });
            continue;
        }
        if let Item::Object(object, Kind::Connector) = node.item() {
            connector::set(node, object, &mut values, props, &mut plan)?;
        }
        if let Item::Object(object, kind) = node.item()
            && (values.placement.is_some() || values.geometry.iter().any(Option::is_some))
        {
            plan.placement_read = Some(object.clone());
            // The mirror of a picture belongs to its style.
            values.reads_style |= values.placement.is_some() && *kind == Kind::Picture;
        }
        // A second whole-shape replacement takes list levels and styles from the
        // staged story, even if it restores the original wording.
        if values.text.is_some()
            && node.element() == Kind::Shape
            && node.object().and_then(|o| o.story()).is_some_and(|s| {
                s.first_run_style().is_some() || s.paragraphs().iter().any(|p| p.level() > 0)
            })
        {
            values.reads_style = true;
        }
        // Only direct positional sets join a pending run. A suppressed
        // equal-value set still depends on the original style.
        if values.reads_style && nodes.len() == 1 {
            plan.style_read = match node.item() {
                Item::Run(story, paragraph, _) | Item::Paragraph(story, paragraph) => {
                    Some((story.clone(), Some(*paragraph)))
                },
                Item::Object(object, _) => Some((StoryRef::object(object.clone()), None)),
                _ => node.own_story().map(|story| (story, None)),
            };
        }
        plan_node(node, values, &mut plan, limits, props).map_err(|error| {
            if error.property_wire() == Some("link")
                && let Some((key, _)) = props
                    .iter()
                    .find(|(key, _)| key.as_str().eq_ignore_ascii_case("link"))
            {
                error.with_property_wire(key.as_str())
            } else {
                error
            }
        })?;
        bound(
            LimitKind::StagedBytes,
            plan.staged,
            limits.max_staged_bytes(),
        )?;
    }
    if let Some(node) = nodes.first()
        && matches!(plan.cell_text.first(), Some(Change::Ungroup { .. }))
    {
        super::stack::normalize(node.scene(), node.file().content_xml()?, &mut plan);
    }
    Ok(plan)
}

/// Admit cell-only overrides before dropping any redundant ones. Legacy
/// character writes keep their original repeated and covered cell semantics.
fn prepare_cell(node: &Node<'_>, values: &mut Values, plan: &mut Plan) -> Result<()> {
    let current = super::super::node::Props::new(node)?;
    let (cell, style) = current
        .cell()
        .ok_or_else(|| unsupported_target("missing ODP cell"))?;
    if cell.is_covered() || cell.is_repeated() {
        return Err(unsupported_target(
            "a covered or repeated ODP cell cannot be styled separately",
        ));
    }
    if !values.format.is_empty()
        && cell.story().paragraphs().is_empty()
        && values.text.as_ref().is_none_or(String::is_empty)
    {
        return Err(unsupported_target(
            "the ODP cell has no paragraph to format",
        ));
    }
    if let Some(style) = style {
        let count = values.table.len();
        values
            .table
            .retain(|(k, v)| super::super::table::normalized(style, *k).as_ref() != Some(v));
        plan.separate |= count != values.table.len();
    }
    if values.text.is_none() && (values.format.strike.is_some() || values.format.align.is_some()) {
        plan.separate = true;
        let same = |key, value| {
            matches!(current.shared(node.file(), cell.story().paragraphs(), key),
                    Some(crate::node::Value::Token(token)) if token == value)
        };
        if values
            .format
            .strike
            .is_some_and(|v| same("strike", v.as_str()))
        {
            values.format.strike = None;
        }
        if values
            .format
            .align
            .is_some_and(|v| same("align", v.as_str()))
        {
            values.format.align = None;
        }
    }
    Ok(())
}

/// The scene changes one node's values make.
fn plan_node(
    node: &Node<'_>,
    mut values: Values,
    plan: &mut Plan,
    limits: &SemanticLimits,
    props: &Props<'_>,
) -> Result<()> {
    let text_len = values.text.as_ref().map_or(0, String::len);
    plan.staged = plan.staged.saturating_add(text_len);
    let style_cell = matches!(node.item(), Item::Cell(..))
        && (!values.table.is_empty() || !values.format.is_empty());
    if matches!(node.item(), Item::Cell(..))
        && (!values.table.is_empty()
            || values.format.align.is_some()
            || values.format.strike.is_some())
    {
        prepare_cell(node, &mut values, plan)?;
    }
    if !values.table.is_empty() {
        let target = match node.item() {
            Item::Object(object, Kind::Table) => StoryRef::object(object.clone()),
            _ => node
                .own_story()
                .ok_or_else(|| unsupported_target("missing ODP cell"))?,
        };
        for (attr, value) in &values.table {
            use litchi_odp::scene::TableAttribute::{ColumnWidth, RowHeight};
            plan.separate |= matches!(attr, ColumnWidth | RowHeight);
            plan.staged = plan.staged.saturating_add(value.len());
        }
        plan.changes.push(Change::SetTableProperties {
            target,
            properties: values.table,
        });
    }
    match node.item() {
        Item::Slide(page) => {
            if let Some(name) = values.slide.and_then(|slide| slide.layout) {
                plan.changes.push(Change::SetPageLayout {
                    page: *page,
                    name: (!name.is_empty()).then_some(name),
                });
            }
            if values.page != Default::default() {
                plan.changes.push(Change::SetPageSettings {
                    page: *page,
                    settings: values.page,
                });
            }
            if let Some(name) = values.name {
                if super::super::parts::page_named(node.file(), &name)
                    .is_some_and(|owner| owner != *page)
                    && node.scene().page(*page).and_then(|p| p.name()) != Some(name.as_str())
                {
                    return Err(Error::new(
                        Code::InvalidArgument,
                        "another ODP page already has this name",
                    )
                    .with_format(FileFormat::Odp)
                    .with_property_wire("name"));
                }
                plan.changes.push(Change::SetPageName { page: *page, name });
            }
        },
        Item::Object(object, kind) => {
            super::super::placement::plan(
                node,
                object,
                values.placement.as_deref(),
                &mut values.geometry,
                &mut values.graphic,
                &mut plan.changes,
            )?;
            if let Some(role) = values.role {
                // Paint derives from the presentation style installed by the
                // role change. Resolve it against that frame in a second splice.
                let changes = if values.graphic.is_empty() {
                    &mut plan.changes
                } else {
                    &mut plan.cell_text
                };
                changes.push(Change::SetAttribute {
                    object: object.clone(),
                    attribute: Attribute::Placeholder,
                    value: Some(role),
                });
            }
            if *kind == Kind::Picture && values.labels[0].is_some() {
                // Picture alt text is the SVG description. Insert both
                // labels in one splice, even if neither existed before.
                values.labels[1] = values.alt.take();
            }
            if values.labels.iter().any(Option::is_some) {
                for value in values.labels.iter().flatten() {
                    plan.staged = plan.staged.saturating_add(value.len());
                }
                let shape = node.object().expect("shape label target");
                let connector_first = matches!(plan.cell_text.last(),
                    Some(Change::SetConnector { object: owner, .. } | Change::SetMemberSites { object: owner, .. })
                        if owner == object);
                let change = Change::SetShapeLabels {
                    object: object.clone(),
                    labels: values.labels,
                };
                // Expand an empty drawing before editing its start tag.
                // A new click listener is positioned relative to the labels.
                if values.link.is_some()
                    || !connector_first && node.file().content_xml()?[shape.range()].ends_with("/>")
                {
                    plan.cell_text.push(change);
                } else {
                    plan.changes.push(change);
                }
            }
            if let Some(link) = values.link {
                plan.staged = plan.staged.saturating_add(link.len());
                plan.changes
                    .push(shape_click_change(node.file(), object, &link)?);
            }
            if let Some(alt) = values.alt {
                plan.staged = plan.staged.saturating_add(alt.len());
                plan.changes.push(Change::SetPictureAlt {
                    object: object.clone(),
                    alt,
                });
            }
            if let Some(text) = values.text {
                if *kind != Kind::Shape || node.own_story().is_none() {
                    return Err(unsupported_target(
                        "this ODP shape has no text story to replace",
                    ));
                }
                plan.changes.push(Change::SetStoryText {
                    story: StoryRef::object(object.clone()),
                    text,
                });
            }
            if !values.format.is_empty() {
                let story = node
                    .own_story()
                    .filter(|_| *kind == Kind::Shape)
                    .ok_or_else(|| {
                        unsupported_target("this ODP shape has no text story to format")
                    })?;
                format_story(node, &story, None, &values.format, plan, props, limits)?;
            }
            if let Some(area) = values.area {
                if matches!(
                    &*area,
                    Change::AreaFill {
                        picture: Some(_),
                        ..
                    }
                ) {
                    plan.separate = true;
                }
                plan.changes.push(*area);
            }
            if !values.graphic.is_empty() {
                plan.changes.push(Change::SetGraphicProperties {
                    object: object.clone(),
                    properties: values.graphic,
                });
            }
            if let Some(z) = values.z_index {
                plan.changes.push(Change::SetAttribute {
                    object: object.clone(),
                    attribute: Attribute::ZIndex,
                    value: Some(z.to_string()),
                });
            }
            if let Some(name) = values.name {
                plan.changes.push(Change::SetAttribute {
                    object: object.clone(),
                    attribute: Attribute::Name,
                    value: Some(name),
                });
            }
            for (attribute, value) in [
                Attribute::X,
                Attribute::Y,
                Attribute::Width,
                Attribute::Height,
            ]
            .into_iter()
            .zip(values.geometry)
            {
                if let Some(value) = value {
                    plan.changes.push(Change::SetAttribute {
                        object: object.clone(),
                        attribute,
                        value: Some(value),
                    });
                }
            }
        },
        Item::Paragraph(story, paragraph) => {
            if let Some(text) = values.text {
                plan.changes.push(Change::SetParagraphText {
                    story: story.clone(),
                    paragraph: *paragraph,
                    text,
                });
            }
            if !values.format.is_empty() {
                format_story(
                    node,
                    story,
                    Some(*paragraph),
                    &values.format,
                    plan,
                    props,
                    limits,
                )?;
            }
        },
        Item::Run(story, paragraph, run) => {
            if let Some(text) = values.text {
                plan.changes.push(Change::SetRunText {
                    story: story.clone(),
                    paragraph: *paragraph,
                    run: *run,
                    text,
                });
            }
            if !values.format.is_empty() {
                if let Some(item) = node
                    .scene()
                    .story(story)
                    .and_then(|s| s.paragraphs().get(*paragraph))
                    .and_then(|p| p.runs().get(*run))
                    && item.kind() != litchi_odp::scene::RunKind::Link
                    && item.has_nested_styles()
                    && node.file().automatic_styles()?.nested_override(
                        node.file().common_styles()?,
                        item,
                        &values.format,
                    )
                {
                    return Err(text::nested_error(node, item, props, limits)?);
                }
                plan.changes.push(Change::SetTextProperties {
                    story: story.clone(),
                    paragraph: *paragraph,
                    run: Some(*run),
                    properties: values.format,
                });
            }
        },
        Item::Cell(..) | Item::Notes(_) => {
            let story = || {
                node.own_story()
                    .ok_or_else(|| unsupported_target("this ODP element has no text story"))
            };
            if let Some(text) = values.text {
                if style_cell && node.text_member()?.as_deref() != Some(text.as_str()) {
                    let story = story()?;
                    if !values.format.is_empty() {
                        let count = text.split('\n').count();
                        bound(
                            LimitKind::ExpandedTargets,
                            plan.changes.len().saturating_add(count),
                            limits.max_expanded_targets(),
                        )?;
                        for paragraph in 0..count {
                            plan.changes.push(Change::SetTextProperties {
                                story: story.clone(),
                                paragraph,
                                run: None,
                                properties: values.format.clone(),
                            });
                        }
                    }
                    plan.cell_text.push(Change::SetStoryText { story, text });
                    return Ok(());
                }
                plan.changes.push(Change::SetStoryText {
                    story: story()?,
                    text,
                });
            }
            if !values.format.is_empty() {
                format_story(node, &story()?, None, &values.format, plan, props, limits)?;
            }
        },
        _ => {
            return Err(unsupported_target(
                "this ODP element has no writable properties",
            ));
        },
    }
    Ok(())
}
