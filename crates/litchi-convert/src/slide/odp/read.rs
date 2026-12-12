//! Resolve slide, master and layout styles and read direct drawing children in z order.

use super::*;
use crate::shared::odf::read::Node;
use crate::shared::odf::{
    package::Kind,
    read::{Styles, child, document, limit, package, paragraph},
};
use crate::{
    Category, Error, FileFormat, Location, Reason, Result, ShapeContainer, report::Recorder,
};
use litchi_odf_common::namespace::*;
use std::collections::HashMap;

const FORMAT: FileFormat = FileFormat::Odp;

pub(in crate::slide) fn read(
    input: &[u8],
    target: FileFormat,
    rec: &mut Recorder<'_>,
) -> Result<SourceDeck> {
    let pkg = package(input, Kind::Presentation, rec.options())?;
    let content = document(pkg.content_xml(), FORMAT)?;
    let common = pkg.styles_xml().map(|s| document(s, FORMAT)).transpose()?;
    let styles = Styles::new(common.iter().chain([&content]));
    let mut reader = Reader {
        target,
        pkg: &pkg,
        styles: &styles,
        rec,
        images: Vec::new(),
        paths: HashMap::new(),
        ids: HashMap::new(),
        next: 2,
        hidden_layers: common
            .iter()
            .chain([&content])
            .flat_map(|d| d.descendants())
            .filter(|n| {
                n.has_tag_name((DRAWNS, "layer"))
                    && n.attribute((DRAWNS, "display")) == Some("none")
            })
            .filter_map(|n| n.copied((DRAWNS, "name")))
            .collect(),
    };
    let mut deck = Deck {
        width: 9_144_000,
        height: 6_858_000,
        metadata: pkg.metadata().cloned(),
        ..Default::default()
    };
    let mut master_ids = HashMap::new();
    let mut first_notes_master = None;
    if let Some(doc) = &common {
        for n in doc
            .descendants()
            .filter(|n| n.has_tag_name((STYLENS, "master-page")))
        {
            n.consumed();
            let i = deck.masters.len();
            let loc = Location::Master { index: i };
            if let Some(name) = n.copied((STYLENS, "name")) {
                master_ids.insert(name, i);
            }
            let style = n.copied((DRAWNS, "style-name")).unwrap_or("");
            if let Some(size) = size(n, &styles) {
                if i == 0 {
                    (deck.width, deck.height) = size;
                } else if size != (deck.width, deck.height) {
                    reader
                        .rec
                        .degraded(Category::SlideSize, loc, Reason::NotRepresentable)?;
                }
            }
            let background = reader.fill("drawing-page", style, "drawing-page-properties", loc)?;
            let shapes = reader.shapes(n, ShapeContainer::Master(i))?;
            let hf = header_footer(style, &styles);
            let (title_style, body_style) = if target == FileFormat::Ppt {
                if n.children().any(|p| {
                    p.has_tag_name((DRAWNS, "frame"))
                        && matches!(
                            p.attribute((PRESENTATIONNS, "class")),
                            Some("title" | "outline")
                        )
                        && p.attribute((PRESENTATIONNS, "style-name")).is_some()
                }) {
                    reader
                        .rec
                        .degraded(Category::MastersLayouts, loc, Reason::NotYetSupported)?;
                }
                (ListStyle::default(), ListStyle::default())
            } else {
                (
                    text::master_text(n, &styles, "title"),
                    text::master_text(n, &styles, "outline"),
                )
            };
            deck.masters.push(Master {
                title_style,
                body_style,
                background,
                shapes,
                header_footer: hf,
                ..Default::default()
            });
            if let Some(notes) = child(n, PRESENTATIONNS, "notes") {
                let source = &doc.xml.input_text()[notes.raw.range()];
                if first_notes_master.is_some_and(|first| first != source) {
                    reader
                        .rec
                        .degraded(Category::SpeakerNotes, loc, Reason::NotRepresentable)?;
                }
                let shapes = reader.shapes(notes, ShapeContainer::Master(i))?;
                let dimensions = size(notes, &styles);
                if first_notes_master.is_none() {
                    deck.notes_size = dimensions;
                    deck.notes_master = Some(PrintMaster {
                        shapes,
                        ..Default::default()
                    });
                    first_notes_master = Some(source);
                }
            }
        }
        if let Some(n) = doc.descendants().find(|n| {
            n.has_tag_name((PRESENTATIONNS, "handout-master"))
                || n.has_tag_name((STYLENS, "handout-master"))
        }) {
            deck.handout_master = Some(PrintMaster {
                shapes: reader.shapes(n, ShapeContainer::Document)?,
                ..Default::default()
            });
        }
    }
    if deck.masters.is_empty() {
        deck.masters.push(Master::default());
    }
    let mut layout_ids = HashMap::new();
    let mut pages = links::Pages::default();
    let mut names = Vec::new();
    let Some(body) = content
        .descendants()
        .find(|n| n.has_tag_name((OFFICENS, "presentation")))
    else {
        return Err(Error::read(
            FORMAT,
            litchi_core::Error::InvalidFormat("missing presentation body".into()),
        ));
    };
    body.consumed();
    let declarations = footer::declarations(body);
    for n in body.children().filter(|n| n.has_tag_name((DRAWNS, "page"))) {
        n.consumed();
        let i = deck.slides.len();
        let loc = Location::Slide { slide: i };
        if let Some(name) = n.copied((DRAWNS, "name")) {
            pages.add(name, i);
            if !name.is_empty() {
                names.push((i, name.to_owned()));
            }
        }
        let master = n
            .map_attribute((DRAWNS, "master-page-name"), |name| master_ids.get(name))
            .copied()
            .unwrap_or(0);
        let mut layout = None;
        if let Some(name) = n.copied((PRESENTATIONNS, "presentation-page-layout-name")) {
            if let Some(&j) = layout_ids.get(&(master, name)) {
                layout = Some(j);
            } else if let Some(l) = styles.get("presentation-page-layout", name) {
                let mut shapes = Vec::new();
                for ph in l
                    .children()
                    .filter(|n| n.has_tag_name((PRESENTATIONNS, "placeholder")))
                {
                    if let Some(kind) =
                        ph.map_attribute((PRESENTATIONNS, "object"), placeholder_kind)
                    {
                        ph.consumed();
                        let id = shapes.len() as u32 + 2;
                        let mut s = Shape::new(id, ShapeKind::Shape { text_box: true });
                        s.xfrm = transform(ph);
                        s.placeholder = Some(Placeholder {
                            kind,
                            index: id - 2,
                        });
                        shapes.push(s);
                    }
                }
                let layouts = &mut deck.masters[master].layouts;
                layout = Some(layouts.len());
                layout_ids.insert((master, name), layouts.len());
                layouts.push(Layout {
                    hide_master_shapes: false,
                    name: Some(
                        l.copied((STYLENS, "display-name"))
                            .unwrap_or(name)
                            .to_owned(),
                    ),
                    role: LayoutRole::Custom,
                    shapes,
                    background: None,
                });
            } else {
                reader
                    .rec
                    .dropped(Category::MastersLayouts, loc, Reason::UnreadableSource)?;
            }
        }
        reader.ids.clear();
        reader.next = 2;
        let style = n.copied((DRAWNS, "style-name")).unwrap_or("");
        let mut slide = Slide {
            master,
            layout,
            // ODF keeps the flag on the drawing-page style; older writers put
            // it on the page itself.
            hidden: styles
                .property(
                    "drawing-page",
                    style,
                    "drawing-page-properties",
                    PRESENTATIONNS,
                    "visibility",
                )
                .or_else(|| n.copied((PRESENTATIONNS, "visibility")))
                == Some("hidden"),
            hide_master_shapes: styles.property(
                "drawing-page",
                style,
                "drawing-page-properties",
                PRESENTATIONNS,
                "background-objects-visible",
            ) == Some("false"),
            background: reader.fill("drawing-page", style, "drawing-page-properties", loc)?,
            shapes: reader.shapes(n, ShapeContainer::Slide(i))?,
            transition: timing::transition(&styles, style, loc, reader.rec)?,
            ..Default::default()
        };
        slide.timing = timing::read(n, &reader.ids, i, target, reader.rec)?;
        if let Some(notes) = child(n, PRESENTATIONNS, "notes") {
            let mut b = TextBody::default();
            for drawing in notes.children().filter(Node::is_element) {
                if drawing.has_tag_name((DRAWNS, "frame"))
                    && drawing
                        .copied((PRESENTATIONNS, "class"))
                        .is_none_or(|s| s == "notes")
                    && let Some(t) = child(drawing, DRAWNS, "text-box")
                {
                    drawing.consumed();
                    if target == FileFormat::Pptx
                        && deck.notes_master.is_none()
                        && crate::shared::odf::verified::matches_notes_slot(drawing.raw)
                    {
                        for key in ["x", "y", "width", "height"] {
                            drawing.accept((SVGNS, key));
                        }
                    }
                    b.paragraphs.extend(text::read(t, &styles)?.paragraphs);
                    continue;
                }
                // The slide model has one notes text body. Retain text from
                // additional drawing objects in document order and report their layout.
                reader
                    .rec
                    .degraded(Category::SpeakerNotes, loc, Reason::NotRepresentable)?;
                for owner in drawing.descendants().filter(|n| {
                    n.children().any(|c| {
                        c.has_tag_name((TEXTNS, "p"))
                            || c.has_tag_name((TEXTNS, "h"))
                            || c.has_tag_name((TEXTNS, "list"))
                    })
                }) {
                    if owner.tag_name().namespace() != Some(TEXTNS) {
                        b.paragraphs.extend(text::read(owner, &styles)?.paragraphs);
                    }
                }
            }
            if !b.is_empty() {
                slide.notes = Some(b);
            }
        }
        for a in n
            .children()
            .filter(|n| n.has_tag_name((OFFICENS, "annotation")))
        {
            a.consumed();
            let text = a
                .children()
                .filter(|t| t.has_tag_name((TEXTNS, "p")))
                .map(|p| paragraph(p, &styles.expansion, FORMAT))
                .collect::<Result<Vec<_>>>()?
                .join("\n");
            slide.comments.push(Comment {
                author: child(a, DCNS, "creator")
                    .and_then(|n| n.text())
                    .unwrap_or("")
                    .to_owned(),
                text,
                initials: String::new(),
                date: None,
                x: length(a.copied((SVGNS, "x"))).unwrap_or(0),
                y: length(a.copied((SVGNS, "y"))).unwrap_or(0),
            });
        }
        footer::resolve(
            &mut slide,
            &deck.masters,
            n,
            &declarations,
            &styles,
            &mut reader.next,
            reader.rec,
        )?;
        deck.slides.push(slide);
    }
    for n in body
        .descendants()
        .filter(|n| n.has_tag_name((PRESENTATIONNS, "show")))
    {
        let mut slides = Vec::new();
        for name in n.copied((PRESENTATIONNS, "pages")).unwrap_or("").split(',') {
            if let Some(i) = pages.index(name) {
                slides.push(i);
            } else {
                reader.rec.degraded(
                    Category::SlideShows,
                    Location::Document,
                    Reason::UnreadableSource,
                )?;
            }
        }
        deck.custom_shows.push(CustomShow {
            name: n.copied((PRESENTATIONNS, "name")).unwrap_or("").to_owned(),
            slides,
        });
    }
    pages.bind(&mut deck, reader.rec)?;
    if target == FileFormat::Ppt && !names.is_empty() {
        reader.rec.degraded(
            Category::SlideShows,
            Location::Document,
            Reason::NotYetSupported,
        )?;
    }
    content.finish("content.xml", FORMAT, Some(&styles), reader.rec)?;
    if let Some(d) = &common {
        d.finish("styles.xml", FORMAT, Some(&styles), reader.rec)?;
    }
    let mut rendering = crate::shared::odf::verified::Rendering::new(FORMAT, target);
    rendering.part("content.xml", &content);
    if let Some(d) = &common {
        rendering.part("styles.xml", d);
    }
    crate::shared::odf::read::auxiliary(
        &pkg,
        FORMAT,
        target,
        reader.rec,
        &mut rendering,
        |_, _| Ok(()),
    )?;
    if rendering.fixed_canvas() {
        // Impress stores the distance between the inclusive edges of an
        // object. The DrawingML import path counts the last 1/100 mm in the
        // extent. Only adjust a verified untransformed page with no groups.
        for shape in deck.slides.iter_mut().flat_map(|s| &mut s.shapes) {
            if let Some(bounds) = &mut shape.xfrm {
                bounds.cx += 360;
                bounds.cy += 360;
            }
        }
    }
    rendering.finish(reader.rec)?;
    deck.images = reader.images;
    super::super::pptx::count(&deck, reader.rec);
    let mut source = SourceDeck::from(deck);
    source.slide_names = names;
    Ok(source)
}

fn size(n: Node<'_, '_>, styles: &Styles<'_>) -> Option<(i64, i64)> {
    let page = styles.get("page-layout", n.copied((STYLENS, "page-layout-name"))?)?;
    let p = child(page, STYLENS, "page-layout-properties")?;
    Some((
        length(p.copied((FONS, "page-width")))?,
        length(p.copied((FONS, "page-height")))?,
    ))
}

fn header_footer(style: &str, styles: &Styles<'_>) -> Option<HeaderFooter> {
    let flag = |key| {
        styles
            .property(
                "drawing-page",
                style,
                "drawing-page-properties",
                PRESENTATIONNS,
                key,
            )
            .map(|s| s == "true")
    };
    let (header, footer, date, number) = (
        flag("display-header"),
        flag("display-footer"),
        flag("display-date-time"),
        flag("display-page-number"),
    );
    if [header, footer, date, number].iter().all(Option::is_none) {
        return None;
    }
    Some(HeaderFooter {
        header: header.unwrap_or(false),
        footer: footer.unwrap_or(false),
        date: date.unwrap_or(false),
        number: number.unwrap_or(false),
    })
}

struct Reader<'a, 's, 'o> {
    target: FileFormat,
    pkg: &'a litchi_odf_common::core::Package,
    styles: &'a Styles<'s>,
    rec: &'a mut Recorder<'o>,
    images: Vec<Image>,
    paths: HashMap<String, ImageRef>,
    ids: HashMap<String, u32>,
    next: u32,
    /// The layers the document does not display.
    hidden_layers: Vec<&'s str>,
}

/// The deepest nesting of groups and shape links read from a page.
const MAX_GROUP_DEPTH: u64 = 128;

struct Drawing<'a> {
    node: Node<'a, 'a>,
    href: Option<&'a str>,
    z: i64,
    depth: u64,
}

/// Gather this stacking context in paint order. Shape links do not start a new context.
fn drawings<'a>(parent: Node<'a, 'a>, depth: u64) -> Result<Vec<Drawing<'a>>> {
    let mut stack = vec![(parent.children(), None, depth)];
    let mut nodes = Vec::new();
    while let Some((children, href, depth)) = stack.last_mut() {
        let Some(n) = children.find(Node::is_element) else {
            stack.pop();
            continue;
        };
        let (href, depth) = (*href, *depth);
        if depth >= MAX_GROUP_DEPTH
            && (n.has_tag_name((DRAWNS, "a")) || n.has_tag_name((DRAWNS, "g")))
        {
            return Err(limit(
                FORMAT,
                litchi_odf_common::SemanticLimitKind::Depth,
                depth + 1,
                MAX_GROUP_DEPTH,
            ));
        }
        if n.has_tag_name((DRAWNS, "a")) {
            n.consumed();
            stack.push((
                n.children(),
                n.copied((XLINKNS, "href")).or(href),
                depth + 1,
            ));
        } else {
            let z = n
                .attribute((DRAWNS, "z-index"))
                .and_then(|s| s.parse().ok())
                .unwrap_or(nodes.len() as i64);
            nodes.push(Drawing {
                node: n,
                href,
                z,
                depth,
            });
        }
    }
    if !nodes.is_sorted_by_key(|item| item.z) {
        nodes.sort_by_key(|item| item.z);
    }
    Ok(nodes)
}

impl Reader<'_, '_, '_> {
    fn shapes(&mut self, parent: Node<'_, '_>, container: ShapeContainer) -> Result<Vec<Shape>> {
        // Build groups bottom up so the input depth does not consume the Rust stack.
        let mut pending = vec![(parent, 0)];
        let mut groups = Vec::new();
        while let Some((node, depth)) = pending.pop() {
            let items = drawings(node, depth)?;
            pending.extend(
                items
                    .iter()
                    .filter(|i| i.node.has_tag_name((DRAWNS, "g")))
                    .map(|i| (i.node, i.depth + 1)),
            );
            groups.push((node.id(), items));
        }
        let mut children = HashMap::new();
        while let Some((id, items)) = groups.pop() {
            let shapes = self.shape_layer(items, container, &mut children)?;
            if id == parent.id() {
                return Ok(shapes);
            }
            children.insert(id, shapes);
        }
        Ok(Vec::new())
    }
    fn shape_layer(
        &mut self,
        nodes: Vec<Drawing<'_>>,
        container: ShapeContainer,
        groups: &mut HashMap<roxmltree::NodeId, Vec<Shape>>,
    ) -> Result<Vec<Shape>> {
        let mut shapes = Vec::new();
        for Drawing { node: n, href, .. } in nodes {
            let loc = Location::Shape {
                container,
                index: shapes.len(),
            };
            if n.tag_name().namespace() != Some(DRAWNS) {
                if matches!(n.tag_name().namespace(), Some(DR3DNS | FORMNS)) {
                    self.rec
                        .dropped(Category::Shapes, loc, Reason::NotYetSupported)?;
                }
                continue;
            }
            if n.attribute((DRAWNS, "z-index"))
                .is_some_and(|s| s.parse::<i64>().is_err())
            {
                self.rec
                    .degraded(Category::Shapes, loc, Reason::UnreadableSource)?;
            }
            n.accept((DRAWNS, "z-index"));
            let id = self.next;
            self.next += 1;
            if let Some(key) = n.copied((XMLNS, "id")).or_else(|| n.copied((DRAWNS, "id"))) {
                self.ids.insert(key.to_owned(), id);
            }
            let x = match n.tag_name().name() {
                "line" | "connector" | "g" => None,
                _ => transform(n),
            };
            if matches!(n.tag_name().name(), "circle" | "ellipse")
                && (x.is_none() || n.copied((DRAWNS, "kind")).is_some_and(|k| k != "full"))
            {
                self.rec
                    .degraded(Category::Shapes, loc, Reason::NotRepresentable)?;
            }
            n.consumed();
            let mut image_fill = None;
            let mut body = None;
            let mut geom = None;
            let kind = match n.tag_name().name() {
                "g" => {
                    let children = groups
                        .remove(&n.id())
                        .expect("child groups were built first");
                    let mut bounds = None::<(i64, i64, i64, i64)>;
                    for x in children.iter().filter_map(|s| s.xfrm) {
                        let rect = (x.x, x.y, x.x.saturating_add(x.cx), x.y.saturating_add(x.cy));
                        bounds = Some(bounds.map_or(rect, |(a, b, c, d)| {
                            (a.min(rect.0), b.min(rect.1), c.max(rect.2), d.max(rect.3))
                        }));
                    }
                    let (a, b, c, d) = bounds.unwrap_or_default();
                    ShapeKind::Group {
                        children,
                        child: (a, b, c.saturating_sub(a), d.saturating_sub(b)),
                    }
                },
                "frame" => {
                    if let Some(t) = child(n, TABLENS, "table") {
                        ShapeKind::Table(self.table(t, loc, x)?)
                    } else if let Some(t) = child(n, DRAWNS, "text-box") {
                        body = Some(text::read(t, self.styles)?);
                        ShapeKind::Shape { text_box: true }
                    } else {
                        let (kind, caption, fill) = self.object(n, loc)?;
                        body = caption;
                        image_fill = fill;
                        kind
                    }
                },
                "rect" | "ellipse" | "circle" | "custom-shape" | "caption" | "polygon"
                | "polyline" | "path" => {
                    body = Some(text::read(n, self.styles)?);
                    geom = if let Some(g) = child(n, DRAWNS, "enhanced-geometry") {
                        let read = geometry::read(g);
                        if read.as_ref().is_some_and(|(_, loss)| *loss) {
                            self.rec
                                .degraded(Category::Shapes, loc, Reason::Approximated)?;
                        }
                        read.map(|(g, _)| g)
                    } else {
                        match n.tag_name().name() {
                            "rect" => Some(Preset::Rect),
                            "ellipse" | "circle" => Some(Preset::Ellipse),
                            _ => None,
                        }
                        .map(|preset| Geometry::Preset {
                            preset,
                            adjust: vec![],
                        })
                    };
                    if n.has_tag_name((DRAWNS, "rect"))
                        && let Some(raw) = n.copied((DRAWNS, "corner-radius"))
                    {
                        match (length(Some(raw)), x.map(|b| b.cx.min(b.cy))) {
                            (Some(0), _) => {},
                            (Some(radius), Some(side)) if radius > 0 && side > 0 => {
                                let adj = (i128::from(radius) * 100_000 + i128::from(side / 2))
                                    / i128::from(side);
                                if adj > 50_000 {
                                    self.rec.degraded(
                                        Category::Shapes,
                                        loc,
                                        Reason::Approximated,
                                    )?;
                                }
                                geom = Some(Geometry::Preset {
                                    preset: Preset::RoundRect,
                                    adjust: vec![("adj".to_owned(), adj.min(50_000) as i64)],
                                });
                            },
                            _ => self.rec.degraded(
                                Category::Shapes,
                                loc,
                                Reason::NotRepresentable,
                            )?,
                        }
                    }
                    if geom.is_none() {
                        self.rec
                            .degraded(Category::Shapes, loc, Reason::Approximated)?;
                    }
                    ShapeKind::Shape { text_box: false }
                },
                "line" | "connector" => {
                    body = Some(text::read(n, self.styles)?);
                    let connector_type = if n.has_tag_name((DRAWNS, "connector")) {
                        n.copied((DRAWNS, "type"))
                    } else {
                        None
                    };
                    let preset = match (n.tag_name().name(), connector_type) {
                        ("line", _) => Preset::Line,
                        (_, Some("line")) => Preset::StraightConnector1,
                        (_, Some("curve")) => Preset::CurvedConnector3,
                        (_, Some("lines")) => {
                            self.rec
                                .degraded(Category::Shapes, loc, Reason::Approximated)?;
                            Preset::BentConnector3
                        },
                        _ => Preset::BentConnector3,
                    };
                    geom = Some(Geometry::Preset {
                        preset,
                        adjust: vec![],
                    });
                    ShapeKind::Connector
                },
                "page-thumbnail" => ShapeKind::Shape { text_box: false },
                _ => {
                    self.rec
                        .dropped(Category::Shapes, loc, Reason::NotYetSupported)?;
                    continue;
                },
            };
            let mut s = Shape::new(id, kind);
            s.xfrm = x;
            s.geometry = geom;
            s.text = body.filter(|b| !b.paragraphs.is_empty());
            if let ShapeKind::Group {
                child: (a, b, w, h),
                ..
            } = s.kind
            {
                s.xfrm = Some(Xfrm {
                    x: a,
                    y: b,
                    cx: w,
                    cy: h,
                    ..Default::default()
                });
            }
            if matches!(s.kind, ShapeKind::Connector) {
                let coord = |k| {
                    n.map_attribute((SVGNS, k), |s| length(Some(s)))
                        .unwrap_or(0)
                };
                let (x, y, xx, yy) = (coord("x1"), coord("y1"), coord("x2"), coord("y2"));
                s.xfrm = Some(Xfrm {
                    x: x.min(xx),
                    y: y.min(yy),
                    cx: x.abs_diff(xx).min(i64::MAX as u64) as i64,
                    cy: y.abs_diff(yy).min(i64::MAX as u64) as i64,
                    flip_h: x > xx,
                    flip_v: y > yy,
                    ..Default::default()
                });
            }
            if let Some(g) = child(n, DRAWNS, "enhanced-geometry")
                && let Some(x) = &mut s.xfrm
            {
                x.flip_h ^= g.copied((DRAWNS, "mirror-horizontal")) == Some("true");
                x.flip_v ^= g.copied((DRAWNS, "mirror-vertical")) == Some("true");
            }
            if let Some(t) = n.attribute((DRAWNS, "transform")) {
                if let Some(x) = read_transform(t, s.xfrm.unwrap_or_default()) {
                    n.accept((DRAWNS, "transform"));
                    s.xfrm = Some(x);
                } else {
                    self.rec
                        .degraded(Category::Shapes, loc, Reason::Approximated)?;
                }
            }
            s.name = n.copied((DRAWNS, "name")).map(str::to_owned);
            if self.target == FileFormat::Ppt
                && s.name.as_ref().is_some_and(|name| !name.is_empty())
            {
                self.rec
                    .degraded(Category::Shapes, loc, Reason::NotYetSupported)?;
            }
            s.description = child(n, SVGNS, "desc")
                .and_then(|v| v.text())
                .map(str::to_owned);
            s.placeholder = n
                .map_attribute((PRESENTATIONNS, "class"), placeholder_kind)
                .map(|kind| Placeholder {
                    kind,
                    index: shapes.len() as u32,
                });
            s.hidden = n.copied((DRAWNS, "display")) == Some("none")
                || n.attribute((DRAWNS, "layer"))
                    .is_some_and(|l| self.hidden_layers.contains(&l));
            let (family, name) = if let Some(s) = n.copied((PRESENTATIONNS, "style-name")) {
                ("presentation", s)
            } else {
                ("graphic", n.copied((DRAWNS, "style-name")).unwrap_or(""))
            };
            s.fill = image_fill
                .or(self.fill(family, name, "graphic-properties", loc)?)
                .unwrap_or(Fill::Inherit);
            let prop = |ns, k| {
                self.styles
                    .property(family, name, "graphic-properties", ns, k)
            };
            s.line = match prop(DRAWNS, "stroke") {
                Some("none") => Line::None,
                Some(stroke) => {
                    if stroke != "solid" {
                        self.rec
                            .degraded(Category::Shapes, loc, Reason::Approximated)?;
                    }
                    Line::Solid {
                        color: rgb(prop(SVGNS, "stroke-color"))
                            .unwrap_or(Color::Rgb(litchi_core::RGBColor::new(0, 0, 0))),
                        width: length(prop(SVGNS, "stroke-width")),
                        dash: Dash::Solid,
                        head: None,
                        tail: None,
                    }
                },
                None => Line::Inherit,
            };
            // A missing Impress drawing style can supply a visible outline
            // and fill. Inheriting the PowerPoint theme may erase the shape.
            if matches!(self.target, FileFormat::Ppt | FileFormat::Pptx)
                && matches!(
                    s.kind,
                    ShapeKind::Shape { text_box: false } | ShapeKind::Connector
                )
                && (matches!(s.line, Line::Inherit)
                    || (!matches!(s.kind, ShapeKind::Connector) && matches!(s.fill, Fill::Inherit)))
            {
                self.rec
                    .degraded(Category::Shapes, loc, Reason::Approximated)?;
            }
            if let Some(t) = &mut s.text {
                let pads = [
                    "padding-left",
                    "padding-top",
                    "padding-right",
                    "padding-bottom",
                ]
                .map(|key| length(prop(FONS, key).or_else(|| prop(FONS, "padding"))));
                if pads.iter().any(Option::is_some) {
                    t.props.insets = Some(pads.map(Option::unwrap_or_default));
                }
                t.props.anchor = match prop(DRAWNS, "textarea-vertical-align") {
                    Some("top") => Some(Anchor::Top),
                    Some("middle") => Some(Anchor::Middle),
                    Some("bottom") => Some(Anchor::Bottom),
                    _ => None,
                };
                t.props.wrap = prop(FONS, "wrap-option").map(|s| s == "wrap");
            }
            if s.xfrm.is_none()
                && s.placeholder.is_none()
                && s.text.as_ref().is_some_and(|t| !t.is_empty())
            {
                self.rec
                    .degraded(Category::Shapes, loc, Reason::Approximated)?;
                s.xfrm = Some(Xfrm {
                    cx: 3_600_000,
                    cy: 720_000,
                    ..Default::default()
                });
            }
            if let Some(href) = href {
                s.click = Some(Link::Url(href.to_owned()));
            }
            shapes.push(s);
        }
        Ok(shapes)
    }

    fn object(
        &mut self,
        n: Node<'_, '_>,
        loc: Location,
    ) -> Result<(ShapeKind, Option<TextBody>, Option<Fill>)> {
        let object = n
            .children()
            .find(|c| c.has_tag_name((DRAWNS, "object")) || c.has_tag_name((DRAWNS, "object-ole")));
        let image = child(n, DRAWNS, "image");
        let mut category = Category::EmbeddedObjects;
        if let Some(obj) = object {
            let href = obj.copied((XLINKNS, "href")).unwrap_or("");
            let path = href
                .strip_prefix("./")
                .unwrap_or(href)
                .trim_end_matches('/');
            if !path.is_empty()
                && !path.starts_with('/')
                && !path.contains([':', '#', '\\'])
                && !path.split('/').any(|s| s == "..")
            {
                let dir = format!("{path}/");
                if self
                    .pkg
                    .package()
                    .package()
                    .map_err(|e| Error::read(FORMAT, e))?
                    .manifest()
                    .get_media_type(&dir)
                    == Some("application/vnd.oasis.opendocument.chart")
                {
                    category = Category::Charts;
                    let member = format!("{dir}content.xml");
                    if self
                        .pkg
                        .package()
                        .has_file(&member)
                        .map_err(|e| Error::read(FORMAT, e))?
                    {
                        let bytes = self
                            .pkg
                            .package()
                            .get_file(&member)
                            .map_err(|e| Error::read(FORMAT, e))?;
                        if let Ok(xml) = std::str::from_utf8(&bytes)
                            && let Some(spec) = chart::read(xml, &self.styles.expansion, self.rec)?
                        {
                            self.rec
                                .degraded(Category::Charts, loc, Reason::Approximated)?;
                            obj.consumed();
                            return Ok((ShapeKind::Chart(Box::new(spec)), None, None));
                        }
                    }
                }
            }
        }
        let preview = image.map(|pic| self.image(pic, loc)).transpose()?.flatten();
        if object.is_some() {
            if preview.is_some() {
                self.rec.degraded(category, loc, Reason::Approximated)?;
            } else {
                self.rec.dropped(category, loc, Reason::NotYetSupported)?;
            }
        } else if image.is_none() {
            self.rec
                .dropped(Category::Shapes, loc, Reason::NotYetSupported)?;
        }
        let caption = image
            .map(|pic| text::read(pic, self.styles))
            .transpose()?
            .filter(|b| !b.is_empty());
        Ok(match (preview, caption) {
            (Some(image), None) => (
                ShapeKind::Picture {
                    image,
                    crop: Crop::default(),
                },
                None,
                None,
            ),
            (image, caption) => (
                ShapeKind::Shape { text_box: true },
                caption,
                image.map(Fill::Picture),
            ),
        })
    }
    fn image(&mut self, n: Node<'_, '_>, loc: Location) -> Result<Option<ImageRef>> {
        let path = n
            .copied((XLINKNS, "href"))
            .unwrap_or("")
            .strip_prefix("./")
            .unwrap_or_else(|| n.copied((XLINKNS, "href")).unwrap_or(""));
        if let Some(&i) = self.paths.get(path) {
            return Ok(Some(i));
        }
        if path.is_empty()
            || path.contains([':', '#', '\\'])
            || path.starts_with('/')
            || path.split('/').any(|v| v == "..")
            || !self
                .pkg
                .package()
                .has_file(path)
                .map_err(|e| Error::read(FORMAT, e))?
        {
            self.rec
                .dropped(Category::Images, loc, Reason::NotRepresentable)?;
            return Ok(None);
        }
        let bytes = self
            .pkg
            .package()
            .get_file(path)
            .map_err(|e| Error::read(FORMAT, e))?;
        let kind = PictureFormat::sniff(&bytes);
        if kind == PictureFormat::Other {
            self.rec
                .dropped(Category::Images, loc, Reason::NotRepresentable)?;
            return Ok(None);
        }
        let i = ImageRef(self.images.len());
        self.images.push(Image { bytes, kind });
        self.paths.insert(path.to_owned(), i);
        Ok(Some(i))
    }

    fn fill(
        &mut self,
        fam: &str,
        style: &str,
        element: &str,
        loc: Location,
    ) -> Result<Option<Fill>> {
        let p = |ns, key| self.styles.property(fam, style, element, ns, key);
        Ok(match p(DRAWNS, "fill") {
            Some("none") => Some(Fill::None),
            Some("solid") => rgb(p(DRAWNS, "fill-color")).map(|color| Fill::Solid {
                color,
                alpha: percent(p(DRAWNS, "opacity")).unwrap_or(100_000),
            }),
            Some("bitmap") => {
                if let Some(n) =
                    p(DRAWNS, "fill-image-name").and_then(|s| self.styles.get("fill-image", s))
                {
                    self.image(n, loc)?.map(Fill::Picture)
                } else {
                    self.rec
                        .dropped(Category::Images, loc, Reason::UnreadableSource)?;
                    None
                }
            },
            Some("gradient") => {
                if let Some(g) =
                    p(DRAWNS, "fill-gradient-name").and_then(|s| self.styles.get("gradient", s))
                    && let (Some(a), Some(b)) = (
                        rgb(g.copied((DRAWNS, "start-color"))),
                        rgb(g.copied((DRAWNS, "end-color"))),
                    )
                {
                    if g.copied((DRAWNS, "style")) != Some("linear")
                        || g.children().any(|n| n.is_element())
                    {
                        self.rec
                            .degraded(Category::Backgrounds, loc, Reason::Approximated)?;
                    }
                    let degrees = match g.copied((DRAWNS, "angle")) {
                        None => 0.,
                        Some(v) => match v
                            .parse::<f64>()
                            .ok()
                            .filter(|a| a.is_finite())
                            .map(|a| a / 10.)
                            .or_else(|| {
                                v.parse::<litchi_odf_common::value::Angle>()
                                    .ok()
                                    .map(|a| a.degrees())
                                    .filter(|a| a.is_finite())
                            }) {
                            Some(a) => a.rem_euclid(360.),
                            None => {
                                self.rec.degraded(
                                    Category::Backgrounds,
                                    loc,
                                    Reason::UnreadableSource,
                                )?;
                                0.
                            },
                        },
                    };
                    Some(Fill::Gradient {
                        stops: vec![(0, a), (100_000, b)],
                        angle: ((90. - degrees) * 60_000.).round() as i32,
                    })
                } else {
                    self.rec
                        .dropped(Category::Backgrounds, loc, Reason::UnreadableSource)?;
                    None
                }
            },
            Some(_) => {
                self.rec.dropped(
                    if fam == "drawing-page" {
                        Category::Backgrounds
                    } else {
                        Category::Shapes
                    },
                    loc,
                    Reason::NotYetSupported,
                )?;
                None
            },
            None => None,
        })
    }

    fn table(&mut self, n: Node<'_, '_>, loc: Location, x: Option<Xfrm>) -> Result<Table> {
        let mut table = Table::default();
        let dimension = |node: Node<'_, '_>, family, key| {
            length(self.styles.property(
                family,
                node.copied((TABLENS, "style-name")).unwrap_or(""),
                &format!("{family}-properties"),
                STYLENS,
                key,
            ))
            .unwrap_or(0)
        };
        let members = |tag: &'static str| {
            n.descendants().filter(move |member| {
                member.has_tag_name((TABLENS, tag))
                    && member.ancestors().skip(1).take_while(|a| *a != n).all(|a| {
                        a.tag_name().namespace() == Some(TABLENS)
                            && matches!(
                                a.tag_name().name(),
                                "table-rows"
                                    | "table-header-rows"
                                    | "table-row-group"
                                    | "table-columns"
                                    | "table-header-columns"
                                    | "table-column-group"
                            )
                    })
            })
        };
        for tag in [
            "table-header-rows",
            "table-row-group",
            "table-header-columns",
            "table-column-group",
        ] {
            if members(tag).next().is_some() {
                self.rec
                    .degraded(Category::Tables, loc, Reason::NotRepresentable)?;
                break;
            }
        }
        for col in members("table-column") {
            col.consumed();
            let repeat = repeat(col, "number-columns-repeated")?;
            let columns = table.columns.len().saturating_add(repeat);
            if columns > 1_048_576 {
                return Err(table_limit(columns));
            }
            self.styles
                .expansion
                .charge((repeat * size_of::<i64>()) as u64, FORMAT)?;
            table.columns.extend(std::iter::repeat_n(
                dimension(col, "table-column", "column-width"),
                repeat,
            ));
        }
        let mut total = 0usize;
        for row in members("table-row") {
            row.consumed();
            let repeats = repeat(row, "number-rows-repeated")?;
            let h = dimension(row, "table-row", "row-height");
            let mut cells = Vec::new();
            for c in row.children().filter(|n| {
                n.has_tag_name((TABLENS, "table-cell"))
                    || n.has_tag_name((TABLENS, "covered-table-cell"))
            }) {
                c.consumed();
                if c.attribute((OFFICENS, "value-type")) == Some("string") {
                    c.accept((OFFICENS, "value-type"));
                }
                let cols = repeat(c, "number-columns-repeated")?;
                total = total.saturating_add(repeats.saturating_mul(cols));
                if total > 1_048_576 {
                    return Err(table_limit(total));
                }
                let covered = c.has_tag_name((TABLENS, "covered-table-cell"));
                let span = |k| {
                    if covered {
                        0
                    } else {
                        c.map_attribute((TABLENS, k), |v| v.parse().ok())
                            .unwrap_or(1)
                    }
                };
                let style = c.copied((TABLENS, "style-name")).unwrap_or("");
                let p = |k| {
                    self.styles
                        .property("table-cell", style, "table-cell-properties", FONS, k)
                };
                let fill = rgb(p("background-color")).map(|color| Fill::Solid {
                    color,
                    alpha: 100_000,
                });
                let mut borders: [Option<Line>; 4] = Default::default();
                for (i, key) in ["border-left", "border-top", "border-right", "border-bottom"]
                    .into_iter()
                    .enumerate()
                {
                    let Some(value) = p(key).or_else(|| p("border")) else {
                        continue;
                    };
                    if value == "none" {
                        continue;
                    }
                    let mut parts = value.split_whitespace();
                    let width = length(parts.next());
                    let dash = match parts.next() {
                        Some("none" | "hidden") => continue,
                        Some("solid") => Dash::Solid,
                        Some("dotted") => Dash::Dot,
                        Some("dashed") => Dash::Dash,
                        _ => {
                            self.rec
                                .degraded(Category::Tables, loc, Reason::Approximated)?;
                            Dash::Solid
                        },
                    };
                    if self.target == FileFormat::Ppt || width.is_none() {
                        self.rec
                            .degraded(Category::Tables, loc, Reason::Approximated)?;
                    }
                    if let Some(color) = rgb(parts.next()) {
                        borders[i] = Some(Line::Solid {
                            color,
                            width,
                            dash,
                            head: None,
                            tail: None,
                        });
                    } else {
                        self.rec
                            .degraded(Category::Tables, loc, Reason::NotRepresentable)?;
                    }
                }
                let text = text::read(c, self.styles)?;
                let copies = repeats * cols - 1;
                if copies != 0 {
                    let bytes = size_of::<Cell>() + text::heap_bytes(&text);
                    self.styles.expansion.charge(
                        (bytes as u64).saturating_mul(copies as u64),
                        FileFormat::Odp,
                    )?;
                }
                cells.extend(std::iter::repeat_n(
                    Cell {
                        text,
                        grid_span: span("number-columns-spanned"),
                        row_span: span("number-rows-spanned"),
                        fill,
                        borders,
                    },
                    cols,
                ));
            }
            if table.rows.len().saturating_add(repeats) > 1_048_576 {
                return Err(table_limit(table.rows.len().saturating_add(repeats)));
            }
            table.rows.extend(std::iter::repeat_n((h, cells), repeats));
        }
        let cols = table.rows.iter().map(|(_, r)| r.len()).max().unwrap_or(0);
        if cols > table.columns.len() {
            self.styles.expansion.charge(
                ((cols - table.columns.len()) * size_of::<i64>()) as u64,
                FORMAT,
            )?;
            table.columns.resize(cols, 0);
        }
        // ODF uses the same covered-cell tag to continue a merge horizontally
        // or vertically. DrawingML needs the direction on each covered cell.
        let mut vertical = vec![(0usize, 0usize); cols];
        for (r, (_, cells)) in table.rows.iter_mut().enumerate() {
            let mut right = 0usize;
            for (c, cell) in cells.iter_mut().enumerate() {
                if cell.grid_span == 0 && cell.row_span == 0 {
                    let (end, origin) = vertical[c];
                    if r < end {
                        cell.grid_span = u32::from(c == origin);
                    } else if c < right {
                        cell.row_span = 1;
                    } else {
                        self.rec
                            .degraded(Category::Tables, loc, Reason::UnreadableSource)?;
                        cell.grid_span = 1;
                        cell.row_span = 1;
                    }
                } else {
                    right = c.saturating_add(cell.grid_span as usize).min(cols);
                    if cell.row_span > 1 {
                        if cell.grid_span > 1 {
                            // A rectangular merge needs both continuation
                            // directions on the interior DrawingML cells.
                            self.rec
                                .degraded(Category::Tables, loc, Reason::NotRepresentable)?;
                        }
                        vertical[c..right].fill((r.saturating_add(cell.row_span as usize), c));
                    }
                }
            }
        }
        if let Some(x) = x {
            let w = i64::try_from(table.columns.len())
                .ok()
                .and_then(|n| x.cx.checked_div(n))
                .unwrap_or(0);
            let h = i64::try_from(table.rows.len())
                .ok()
                .and_then(|n| x.cy.checked_div(n))
                .unwrap_or(0);
            for width in &mut table.columns {
                if *width == 0 {
                    *width = w;
                }
            }
            for (height, _) in &mut table.rows {
                if *height == 0 {
                    *height = h;
                }
            }
        }
        if table.rows.is_empty() || table.columns.is_empty() {
            self.rec
                .degraded(Category::Tables, loc, Reason::UnreadableSource)?;
        }
        Ok(table)
    }
}

fn read_transform(s: &str, mut x: Xfrm) -> Option<Xfrm> {
    let mut theta = 0.;
    let mut tx = x.x as f64;
    let mut ty = x.y as f64;
    let commands = s.trim().strip_suffix(')')?;
    for cmd in commands.split(')') {
        let (k, v) = cmd.trim().split_once('(')?;
        let mut vs = v
            .split(|c: char| c == ',' || c.is_whitespace())
            .filter(|s| !s.is_empty());
        match k.trim() {
            "rotate" => {
                let angle = vs.next()?.parse::<f64>().ok()?;
                let (sin, cos) = angle.sin_cos();
                (tx, ty) = (cos * tx + sin * ty, -sin * tx + cos * ty);
                theta += angle;
            },
            "translate" => {
                tx += length(vs.next())? as f64;
                if let Some(y) = vs.next() {
                    ty += length(Some(y))? as f64;
                }
            },
            _ => return None,
        }
        if vs.next().is_some() {
            return None;
        }
    }
    if !theta.is_finite() || !tx.is_finite() || !ty.is_finite() {
        return None;
    }
    theta %= std::f64::consts::TAU;
    let (cx, cy) = (x.cx as f64 / 2., x.cy as f64 / 2.);
    x.x = (tx - cx + cx * theta.cos() + cy * theta.sin()).round() as i64;
    x.y = (ty - cy - cx * theta.sin() + cy * theta.cos()).round() as i64;
    x.rotation = (-theta.to_degrees() * 60000.).round() as i32;
    Some(x)
}

pub(super) fn rgb(s: Option<&str>) -> Option<Color> {
    let s = s?;
    s.is_ascii()
        .then(|| litchi_core::RGBColor::from_hex(s).ok())
        .flatten()
        .map(Color::Rgb)
}
fn percent(s: Option<&str>) -> Option<u32> {
    let n = s?.strip_suffix('%')?.parse::<f64>().ok()?;
    Some((n.clamp(0., 100.) * 1000.).round() as u32)
}

fn table_limit(n: usize) -> Error {
    Error::read(
        FORMAT,
        litchi_odf_common::Error::Limit {
            kind: litchi_odf_common::LimitKind::Semantic(
                litchi_odf_common::SemanticLimitKind::CachedCells,
            ),
            observed: n as u64,
            maximum: 1_048_576,
        },
    )
}
fn repeat(n: Node<'_, '_>, key: &str) -> Result<usize> {
    let count = n
        .map_attribute((TABLENS, key), |s| s.parse().ok())
        .unwrap_or(1usize);
    if count > 1_048_576 {
        return Err(table_limit(count));
    }
    Ok(count.max(1))
}
