//! Insert an element under its resolved parent.
use super::{
    Change, Code, Error, FileFormat, Item, Kind, Nav, NewPage, Odp, PathArg, Placement, Position,
    Result, SemanticLimits, WriteCommit, add_property, admit, check_link_run, comments,
    commit_changes, commit_scene, connector, drawing_path, group, link_refusal, link_values,
    missing_link, new_text_box, out_of_range, owned_path, picture, shape_click_change, text,
    unsupported_target,
};
/// Add a slide under `/`, a frame under a slide, or a paragraph under a
/// text story (shape, notes, table cell).
pub(crate) fn add_with_limits(
    file: &Odp,
    parent: PathArg<'_>,
    node: crate::NewNode<'_>,
    limits: &SemanticLimits,
    replay: bool,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    file.package()?;
    let nav = Nav::new(file);
    let parent = crate::path::resolve::get(&nav, &parent)?;
    if let Some(path) = node.copy_source() {
        return super::story::copy(&parent, path, &node, limits);
    }
    let kind = node.kind_name().to_ascii_lowercase();
    let scene = file.scene()?;
    match (parent.item(), kind.as_str()) {
        (_, "tr" | "row" | "col" | "column" | "tc" | "cell") => super::grid::add(&parent,&node,&kind,limits),
        (Item::Presentation, "slide") => {
            let values = admit(file,None, Kind::Slide, node.props(), limits)?;
            let mut new_page = NewPage { name: values.name, ..Default::default() };
            if scene.pages().is_empty() {
                new_page.master = file.masters()?.first().map(|master| master.name.clone());
            }
            let count = scene.pages().len();
            let index = insertion_index(&parent, count, node.placement(), Kind::Slide)?;
            let insert = [match values.slide {
                Some(content)=>Change::InsertSlide{index,page:new_page,content},
                None=>Change::InsertPage { index, page: new_page },
            }];
            let commit = if values.page == Default::default() {
                commit_changes(file, &insert, limits)?
            } else {
                let settings = Change::SetPageSettings { page: index, settings: values.page };
                commit_scene(file, &insert, &[settings], limits)?
            };
            let path = crate::path::Path::from_steps([crate::path::Step::new("slide")
                .with(crate::path::Predicate::Index(Position::new(index)))]);
            Ok((commit, path))
        },
        (Item::Slide(page), "comment") => {
            if !matches!(node.placement(),None|Some(Placement::End)){
                return Err(unsupported_target("comment insertion supports end placement"));
            }
            let ordinal=super::super::node::page_comments(file,*page)?.count();
            let commit=comments::write(&parent,node.props(),limits,replay)?;
            Ok((commit,drawing_path(&parent,Kind::Comment,ordinal)))
        },
        (Item::Slide(page), "notes") => text::add_notes(&parent, *page, &node, limits),
        (Item::Slide(page), "picture" | "image" | "img" | "pic") => picture::add(file, &parent, *page, &node, limits),
        (Item::Slide(page), "group") => group::add(file, &parent, *page, &node, limits),
        (Item::Slide(page), "connector" | "connection" | "line") => connector::add(file, &parent, *page, &node, limits),
        (Item::Slide(page), "shape" | "textbox") => {
            let values = admit(file,None, Kind::Shape, node.props(), limits)?;
            let text_box = new_text_box(values.geometry, values.name, values.text.unwrap_or_default())?;
            let transform = values.placement.map_or(Ok(None), |p| p.of_new(&text_box.geometry))?;
            let change = if values.graphic.is_empty() && values.format.is_empty() && values.z_index.is_none() && transform.is_none() {
                Change::InsertTextBox { page: *page, text_box }
            } else {
                Change::InsertStyledTextBox {
                    page: *page,
                    text_box: Box::new(text_box),
                    properties: values.graphic,
                    format: values.format,
                    z_index: values.z_index,
                    transform,
                }
            };
            let mut changes=vec![change];
            if let Some(area)=values.area {changes.push(*area);}
            super::stack::add(&parent,&node,Kind::Shape,&changes,values.z_index,values.link.as_deref(),limits)
        },
        (Item::Object(_, Kind::Shape) | Item::Notes(_) | Item::Cell(..), "paragraph" | "p") => {
            let story = parent.own_story().ok_or_else(|| {
                unsupported_target("this ODP element has no text story to add a paragraph to")
            })?;
            let values = admit(file,None, Kind::Paragraph, node.props(), limits)?;
            let text = values.text.unwrap_or_default();
            let count = scene
                .story(&story)
                .map_or(0, |story| story.paragraphs().len());
            let index = insertion_index(&parent, count, node.placement(), Kind::Paragraph)?;
            let mut changes = vec![if matches!(node.placement(),Some(Placement::Before(_))) {
                Change::InsertParagraphBefore { story: story.clone(), index, text }
            } else {
                Change::InsertParagraph { story: story.clone(), index, text }
            }];
            if !values.format.is_empty() {
                changes.push(Change::SetTextProperties {
                    story,
                    paragraph: index,
                    run: None,
                    properties: values.format,
                });
            }
            let commit = commit_changes(file, &changes, limits)?;
            let mut steps = parent.steps().to_vec();
            steps.push(crate::node::PathStep::at("paragraph", Position::new(index)));
            Ok((commit, owned_path(&steps)))
        },
        (Item::Object(object, Kind::Shape), "hyperlink" | "hlink") => {
            let values = link_values(node.props())?;
            if values.tooltip.is_some() {
                return Err(Error::new(
                    Code::UnsupportedCapability,
                    "an ODP shape's click action has no tooltip; add the link to a run instead",
                )
                .with_format(FileFormat::Odp)
                .with_property_wire("tooltip"));
            }
            let Some(link) = values.link.filter(|link| !link.eq_ignore_ascii_case("none")) else {
                return Err(missing_link());
            };
            let shape = scene.object(object).ok_or_else(|| {
                Error::new(Code::InternalError, "the ODP shape vanished").with_format(FileFormat::Odp)
            })?;
            if litchi_odp::scene::parts::shape_click(file.content_xml()?, shape).is_some() {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "the ODP shape already has a click action; set its hyperlink instead",
                )
                .with_format(FileFormat::Odp));
            }
            let change = shape_click_change(file, object, &link)?;
            let commit = commit_changes(file, &[change], limits)?;
            let mut steps = parent.steps().to_vec();
            steps.push(crate::node::PathStep::new("hyperlink"));
            Ok((commit, owned_path(&steps)))
        },
        (Item::Run(..), "hyperlink" | "hlink") => {
            let change = run_link(&parent, node.props())?;
            let commit = commit_changes(file, &[change], limits)?;
            let mut steps = parent.steps().to_vec();
            steps.push(crate::node::PathStep::new("hyperlink"));
            Ok((commit, owned_path(&steps)))
        },
        (_, "run" | "r") => text::add_run(&parent, &node, limits),
        (Item::Paragraph(story, paragraph), "linebreak" | "br") => {
            if let Some((key, _)) = node.props().iter().next() {
                return Err(add_property(key.as_str(), "a new ODP line break takes no properties"));
            }
            let count = super::super::parts::line_break_count(file, scene, story, *paragraph)?;
            let commit = commit_changes(
                file,
                &[Change::InsertLineBreak {
                    story: story.clone(),
                    paragraph: *paragraph,
                }],
                limits,
            )?;
            let mut steps = parent.steps().to_vec();
            steps.push(crate::node::PathStep::at("linebreak", Position::new(count)));
            Ok((commit, owned_path(&steps)))
        },
        _ => Err(Error::new(
            Code::UnsupportedElement,
            "ODP add supports slides under /, text boxes, pictures and connectors under slides, paragraphs in text stories, hyperlinks on shapes or runs and runs or line breaks in paragraphs",
        )
        .with_format(FileFormat::Odp)),
    }
}

pub(super) fn run_link(parent: &super::Node<'_>, props: &crate::Props<'_>) -> Result<Change> {
    let Item::Run(story, paragraph, run) = parent.item() else {
        unreachable!("resolved run")
    };
    let values = link_values(props)?;
    let Some(link) = values
        .link
        .filter(|link| !link.eq_ignore_ascii_case("none"))
    else {
        return Err(missing_link());
    };
    super::super::parts::check_url(&link).map_err(link_refusal)?;
    check_link_run(parent, props)?;
    Ok(Change::LinkRun {
        story: story.clone(),
        paragraph: *paragraph,
        run: *run,
        href: link,
        title: values.tooltip.filter(|tooltip| !tooltip.is_empty()),
    })
}

/// The final position an `add` placement names among `count` siblings.
fn insertion_index(
    parent: &super::Node<'_>,
    count: usize,
    placement: Option<&Placement<'_>>,
    kind: Kind,
) -> Result<usize> {
    let index = match placement {
        None | Some(Placement::End) => count,
        Some(Placement::Start) => 0,
        Some(Placement::Position(position)) => position.get(),
        Some(Placement::Before(path)) => sibling_index(parent, path, kind)?,
        Some(Placement::After(path)) => sibling_index(parent, path, kind)? + 1,
        Some(Placement::Into(_, position)) => position.map_or(count, Position::get),
    };
    if index > count {
        return Err(out_of_range(
            "the ODP insertion position is outside its parent",
        ));
    }
    Ok(index)
}

fn sibling_index(parent: &super::Node<'_>, path: &PathArg<'_>, kind: Kind) -> Result<usize> {
    let node = crate::path::resolve::get(&Nav::new(parent.file()), path)?;
    match (node.item(), kind) {
        (Item::Slide(page), Kind::Slide) => Ok(*page),
        (Item::Paragraph(owner, index), Kind::Paragraph)
            if parent.own_story().as_ref() == Some(owner) =>
        {
            Ok(*index)
        },
        _ => Err(Error::new(
            Code::UnsupportedType,
            "the ODP placement anchor is not a sibling of the new element",
        )
        .with_format(FileFormat::Odp)),
    }
}
