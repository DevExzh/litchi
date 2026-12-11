//! Serialize a deck, its master pages and its referenced images into an ODP.

use super::*;
use crate::shared::odf::{
    meta::meta_xml,
    names::{AutoStyles as Registry, Names},
    package::{self, Kind, StylesXml},
    xml::escaped,
};
use crate::{
    Category, Error, FileFormat, Location, Reason, Result, ShapeContainer, report::Recorder,
};
use std::fmt::Write as _;

pub(super) struct AutoStyles {
    names: Names,
    entries: Registry<(String, String)>,
}
impl AutoStyles {
    fn new() -> Self {
        Self {
            names: Names::new(),
            entries: Registry::new("S"),
        }
    }
    pub(super) fn style(&mut self, family: &str, content: String) -> String {
        self.entries
            .name(&(family.to_owned(), content), &mut self.names)
            .to_owned()
    }
    pub(super) fn list(&mut self, content: String) -> String {
        self.style("list", content)
    }
    fn xml(&self) -> String {
        let mut out = String::new();
        for ((family, content), name) in self.entries.iter() {
            if family == "list" {
                let _ = write!(
                    out,
                    r#"<text:list-style style:name="{name}">{content}</text:list-style>"#
                );
            } else {
                let _ = write!(
                    out,
                    r#"<style:style style:name="{name}" style:family="{family}">{content}</style:style>"#
                );
            }
        }
        out
    }
}

pub(in crate::slide) fn write(source: SourceDeck, rec: &mut Recorder<'_>) -> Result<Vec<u8>> {
    let deck = source.deck;
    audit::deck(&deck, rec)?;
    if source.document_summary.is_some() || source.thumbnail.is_some() {
        rec.degraded(
            Category::Metadata,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    if deck.handout_master.is_some() {
        rec.dropped(
            Category::Handouts,
            Location::Document,
            Reason::NotYetSupported,
        )?;
    }
    let opts = rec.options();
    let bytes = package::write(Kind::Presentation, opts, |pkg| {
        let mut paths = Vec::with_capacity(deck.images.len());
        for (index, image) in deck.images.iter().enumerate() {
            let picture = crate::shared::image::prepare(
                &image.bytes,
                super::super::pptx::image_kind(image.kind),
                FileFormat::Odp,
                Location::Image { index },
                rec,
            )?;
            paths.push(
                if let Some(pic) = picture
                    && let Some((ext, mime)) = super::super::pptx::picture_format(pic.kind).part()
                {
                    let path = format!("Pictures/image{index}.{ext}");
                    pkg.add_media(&path, &pic.bytes, mime)?;
                    Some(path)
                } else {
                    None
                },
            );
        }
        let mut renderer = Renderer {
            pkg,
            rec,
            paths,
            chart: 0,
            next_shape: 0,
            animation_targets: None,
            fills: String::new(),
            gradients: 0,
            bitmap_fills: Default::default(),
            hidden_layer: false,
        };
        let mut master_styles = AutoStyles::new();
        let mut xml = StylesXml::default();
        page_layout(
            &mut xml.automatic_styles,
            "SlidePage",
            deck.width,
            deck.height,
        );
        let (w, h) = deck.notes_size.unwrap_or((7_776_000, 10_058_400));
        page_layout(&mut xml.automatic_styles, "NotesPage", w, h);
        let base = Master::default();
        for (i, m) in deck
            .masters
            .iter()
            .chain(deck.masters.is_empty().then_some(&base))
            .enumerate()
        {
            let loc = Location::Master { index: i };
            let style = renderer.page_style(
                &mut master_styles,
                m.background.as_ref(),
                None,
                false,
                false,
                m.header_footer,
                loc,
            )?;
            let _ = write!(
                xml.master_styles,
                r#"<style:master-page style:name="Master{i}" style:page-layout-name="SlidePage" draw:style-name="{style}">"#
            );
            renderer.shapes(
                &mut xml.master_styles,
                &m.shapes,
                ShapeContainer::Master(i),
                &mut master_styles,
                None,
            )?;
            if let Some(notes) = &deck.notes_master {
                xml.master_styles
                    .push_str(r#"<presentation:notes style:page-layout-name="NotesPage">"#);
                renderer.shapes(
                    &mut xml.master_styles,
                    &notes.shapes,
                    ShapeContainer::Master(i),
                    &mut master_styles,
                    None,
                )?;
                xml.master_styles.push_str("</presentation:notes>");
            }
            xml.master_styles.push_str("</style:master-page>");
            for (j, l) in m.layouts.iter().enumerate() {
                let _ = write!(
                    xml.styles,
                    r#"<style:presentation-page-layout style:name="Layout{i}_{j}""#
                );
                if let Some(name) = &l.name {
                    attr(&mut xml.styles, "style:display-name", name);
                }
                xml.styles.push('>');
                for s in &l.shapes {
                    if let Some(ph) = s.placeholder {
                        let _ = write!(
                            xml.styles,
                            r#"<presentation:placeholder presentation:object="{}"{}/>"#,
                            placeholder(ph.kind),
                            bounds(s.xfrm.unwrap_or_default())
                        );
                    } else {
                        renderer.rec.dropped(
                            Category::MastersLayouts,
                            Location::Layout { index: j },
                            Reason::NotRepresentable,
                        )?;
                    }
                }
                xml.styles.push_str("</style:presentation-page-layout>");
            }
        }
        xml.automatic_styles.push_str(&master_styles.xml());
        let mut body = String::new();
        let footers = footer::write(&deck, &mut body);
        let mut styles = AutoStyles::new();
        for (i, s) in deck.slides.iter().enumerate() {
            let loc = Location::Slide { slide: i };
            let master = deck.masters.get(s.master);
            let layout = s.layout.and_then(|j| master?.layouts.get(j));
            let page = renderer.page_style(
                &mut styles,
                s.background
                    .as_ref()
                    .or_else(|| layout?.background.as_ref()),
                s.transition,
                s.hide_master_shapes || layout.is_some_and(|l| l.hide_master_shapes),
                s.hidden,
                master.and_then(|m| m.header_footer),
                loc,
            )?;
            let _ = write!(
                body,
                r#"<draw:page draw:name="Slide{}" draw:master-page-name="Master{}" draw:style-name="{page}""#,
                i + 1,
                s.master.min(deck.masters.len().saturating_sub(1))
            );
            if let Some(j) = s.layout.filter(|_| layout.is_some()) {
                attr(
                    &mut body,
                    "presentation:presentation-page-layout-name",
                    &format!("Layout{}_{j}", s.master),
                );
            }
            body.push_str(&footers[i]);
            body.push('>');
            renderer.animation_targets = s.timing.as_ref().map(|_| Default::default());
            renderer.shapes(
                &mut body,
                &s.shapes,
                ShapeContainer::Slide(i),
                &mut styles,
                None,
            )?;
            if let (Some(seq), Some(targets)) = (&s.timing, &renderer.animation_targets) {
                timing::write(&mut body, seq, i, targets, renderer.rec)?;
            }
            if let Some(notes) = &s.notes {
                body.push_str(r#"<presentation:notes><draw:frame presentation:class="notes" svg:x="1cm" svg:y="2cm" svg:width="18cm" svg:height="12cm"><draw:text-box>"#);
                text::write(
                    &mut body,
                    notes,
                    &mut styles,
                    Location::NotesPage { slide: i },
                    renderer.rec,
                )?;
                body.push_str("</draw:text-box></draw:frame></presentation:notes>");
            }
            // Comments close the page, after its animations and notes.
            for c in &s.comments {
                let _ = write!(
                    body,
                    r#"<office:annotation svg:x="{}" svg:y="{}"><dc:creator>{}</dc:creator>"#,
                    emu_to_cm(c.x),
                    emu_to_cm(c.y),
                    escaped(&c.author)
                );
                if let Some((y, m, d, h, min, sec)) = c.date {
                    let _ = write!(
                        body,
                        "<dc:date>{y:04}-{m:02}-{d:02}T{h:02}:{min:02}:{sec:02}</dc:date>"
                    );
                }
                text::write(
                    &mut body,
                    &TextBody::plain(&c.text),
                    &mut styles,
                    loc,
                    renderer.rec,
                )?;
                body.push_str("</office:annotation>");
            }
            body.push_str("</draw:page>");
        }
        if !deck.custom_shows.is_empty() {
            body.push_str("<presentation:settings>");
            for show in &deck.custom_shows {
                let pages = show
                    .slides
                    .iter()
                    .map(|i| format!("Slide{}", i.saturating_add(1)))
                    .collect::<Vec<_>>()
                    .join(",");
                let _ = write!(
                    body,
                    r#"<presentation:show presentation:name="{}" presentation:pages="{pages}"/>"#,
                    escaped(&show.name)
                );
            }
            body.push_str("</presentation:settings>");
        }
        xml.styles.push_str(&renderer.fills);
        if renderer.hidden_layer {
            xml.master_styles.push_str(&format!(
                r#"<draw:layer-set><draw:layer draw:name="layout"/><draw:layer draw:name="background"/><draw:layer draw:name="backgroundobjects"/><draw:layer draw:name="controls"/><draw:layer draw:name="measurelines"/><draw:layer draw:name="{HIDDEN_LAYER}" draw:display="none"/></draw:layer-set>"#
            ));
        }
        for (path, part) in [
            ("styles.xml", xml.to_xml()),
            (
                "content.xml",
                package::content_xml(Kind::Presentation, "", &styles.xml(), &body),
            ),
        ] {
            add_xml(renderer.pkg, path, &part, opts)?;
        }
        if let Some(meta) = &deck.metadata {
            add_xml(renderer.pkg, "meta.xml", &meta_xml(meta), opts)?;
        }
        Ok(())
    })?;
    let err = |e| Error::write(FileFormat::Odp, e);
    let pkg = litchi_odp::Package::from_bytes_with_options(
        &bytes,
        crate::shared::odf::read::open_options(opts).map_err(err)?,
    )
    .map_err(err)?;
    let presentation = pkg.presentation().map_err(err)?;
    if presentation.slide_count().map_err(err)? != deck.slides.len() {
        return Err(Error::write(
            FileFormat::Odp,
            litchi_core::Error::InvalidFormat(
                "slide count changed when reopening the presentation".into(),
            ),
        ));
    }
    Ok(bytes)
}

fn add_xml(
    pkg: &mut package::Package<'_>,
    path: &str,
    xml: &str,
    opts: &crate::Options,
) -> Result<()> {
    let maximum = opts.reopen_limits.max_entry_bytes;
    if xml.len() as u64 > maximum {
        return Err(Error::LimitExceeded {
            limit: crate::LimitKind::EntryBytes,
            observed: xml.len() as u64,
            maximum,
        });
    }
    let limits = xml_minifier::audit::Limits::builder()
        .attributes(opts.limits.max_xml_attributes)
        .map_err(|e| Error::LimitExceeded {
            limit: crate::LimitKind::XmlAttributes,
            observed: e.requested() as u64,
            maximum: e.ceiling() as u64,
        })?
        .build();
    let _ = xml_minifier::audit::verify(xml.as_bytes(), limits).map_err(|e| match e {
        xml_minifier::audit::Error::Limit {
            resource: xml_minifier::audit::Resource::Attributes,
            limit,
            actual,
            ..
        } => Error::LimitExceeded {
            limit: crate::LimitKind::XmlAttributes,
            observed: actual as u64,
            maximum: limit as u64,
        },
        other => Error::write(
            FileFormat::Odp,
            litchi_core::Error::InvalidFormat(other.to_string()),
        ),
    })?;
    pkg.add_xml(path, xml.as_bytes())
}

fn page_layout(xml: &mut String, name: &str, width: i64, height: i64) {
    let _ = write!(
        xml,
        r#"<style:page-layout style:name="{name}"><style:page-layout-properties fo:page-width="{}" fo:page-height="{}" style:print-orientation="{}"/></style:page-layout>"#,
        emu_to_cm(width),
        emu_to_cm(height),
        if width >= height {
            "landscape"
        } else {
            "portrait"
        }
    );
}

struct Renderer<'a, 'b, 'o> {
    pkg: &'a mut package::Package<'b>,
    rec: &'a mut Recorder<'o>,
    paths: Vec<Option<String>>,
    chart: usize,
    next_shape: usize,
    animation_targets: Option<std::collections::HashMap<u32, Option<usize>>>,
    fills: String,
    gradients: usize,
    bitmap_fills: std::collections::BTreeSet<usize>,
    /// Whether a shape is hidden, so the hidden layer must be declared.
    hidden_layer: bool,
}

/// The layer hidden shapes are placed on.
pub(super) const HIDDEN_LAYER: &str = "hidden";

impl Renderer<'_, '_, '_> {
    fn fill(
        &mut self,
        out: &mut String,
        f: &Fill,
        loc: Location,
        category: Category,
    ) -> Result<()> {
        match f {
            Fill::Inherit => {},
            Fill::None => attr(out, "draw:fill", "none"),
            Fill::Solid { color, alpha } => {
                attr(out, "draw:fill", "solid");
                attr(out, "draw:fill-color", &color.rgb().to_string());
                if *alpha != 100_000 {
                    attr(
                        out,
                        "draw:opacity",
                        &format!("{}%", f64::from(*alpha) / 1000.),
                    );
                }
            },
            Fill::Gradient { stops, angle } => {
                if let (Some((start, a)), Some((end, b))) = (stops.first(), stops.last()) {
                    if stops.len() != 2 || *start != 0 || *end != 100_000 {
                        self.rec.degraded(category, loc, Reason::Approximated)?;
                    }
                    let name = format!("Gradient{}", self.gradients);
                    self.gradients += 1;
                    let _ = write!(
                        self.fills,
                        r#"<draw:gradient draw:name="{name}" draw:style="linear" draw:start-color="{}" draw:end-color="{}" draw:angle="{}deg"/>"#,
                        a.rgb(),
                        b.rgb(),
                        (90. - f64::from(*angle) / 60_000.).rem_euclid(360.)
                    );
                    attr(out, "draw:fill", "gradient");
                    attr(out, "draw:fill-gradient-name", &name);
                } else {
                    self.rec.dropped(category, loc, Reason::UnreadableSource)?;
                }
            },
            Fill::Pattern { background, .. } => {
                self.rec.degraded(category, loc, Reason::Approximated)?;
                attr(out, "draw:fill", "solid");
                attr(out, "draw:fill-color", &background.rgb().to_string());
            },
            Fill::Picture(ImageRef(i)) => {
                if let Some(path) = self.paths.get(*i).and_then(Option::as_ref) {
                    let name = format!("Bitmap{i}");
                    if self.bitmap_fills.insert(*i) {
                        let _ = write!(
                            self.fills,
                            r#"<draw:fill-image draw:name="{name}" xlink:href="{path}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>"#
                        );
                    }
                    attr(out, "draw:fill", "bitmap");
                    attr(out, "draw:fill-image-name", &name);
                    attr(out, "style:repeat", "stretch");
                } else {
                    self.rec.dropped(category, loc, Reason::UnreadableSource)?;
                }
            },
        }
        Ok(())
    }

    fn page_style(
        &mut self,
        styles: &mut AutoStyles,
        background: Option<&Fill>,
        transition: Option<Transition>,
        hide: bool,
        hidden: bool,
        hf: Option<HeaderFooter>,
        loc: Location,
    ) -> Result<String> {
        let mut p = String::new();
        if let Some(bg) = background {
            self.fill(&mut p, bg, loc, Category::Backgrounds)?;
        }
        if hide {
            attr(&mut p, "presentation:background-objects-visible", "false");
        }
        if hidden {
            attr(&mut p, "presentation:visibility", "hidden");
        }
        if let Some(hf) = hf {
            for (k, v) in [
                ("presentation:display-header", hf.header),
                ("presentation:display-footer", hf.footer),
                ("presentation:display-date-time", hf.date),
                ("presentation:display-page-number", hf.number),
            ] {
                attr(&mut p, k, if v { "true" } else { "false" });
            }
        }
        if let Some(t) = transition {
            timing::transition_attrs(&mut p, t, loc, self.rec)?;
        }
        Ok(styles.style(
            "drawing-page",
            format!("<style:drawing-page-properties{p}/>"),
        ))
    }

    fn shapes(
        &mut self,
        out: &mut String,
        shapes: &[Shape],
        container: ShapeContainer,
        styles: &mut AutoStyles,
        space: Option<(Xfrm, (i64, i64, i64, i64))>,
    ) -> Result<()> {
        for (index, s) in shapes.iter().enumerate() {
            let loc = Location::Shape { container, index };
            let mut x = s.xfrm.unwrap_or_default();
            if let Some((group, (ox, oy, w, h))) = space {
                let factor = |a: i64, b: i64| if b == 0 { 1. } else { a as f64 / b as f64 };
                let (sx, sy) = (factor(group.cx, w), factor(group.cy, h));
                x.x = (group.x as f64 + (x.x as f64 - ox as f64) * sx).round() as i64;
                x.y = (group.y as f64 + (x.y as f64 - oy as f64) * sy).round() as i64;
                x.cx = (x.cx as f64 * sx).round() as i64;
                x.cy = (x.cy as f64 * sy).round() as i64;
                place_in_group(&mut x, group);
            }
            let mut common = String::new();
            self.next_shape += 1;
            attr(&mut common, "xml:id", &format!("shape{}", self.next_shape));
            if let Some(targets) = &mut self.animation_targets {
                targets
                    .entry(s.id)
                    .and_modify(|entry| *entry = None)
                    .or_insert(Some(self.next_shape));
            }
            if let Some(name) = &s.name {
                attr(&mut common, "draw:name", name);
            }
            if let Some(ph) = s.placeholder {
                attr(&mut common, "presentation:class", placeholder(ph.kind));
                if s.text.as_ref().is_none_or(TextBody::is_empty) {
                    attr(&mut common, "presentation:placeholder", "true");
                }
            }
            let mut graphic = String::new();
            self.fill(&mut graphic, &s.fill, loc, Category::Shapes)?;
            match &s.line {
                Line::Inherit => {},
                Line::None => attr(&mut graphic, "draw:stroke", "none"),
                Line::Solid {
                    color,
                    width,
                    dash,
                    head,
                    tail,
                } => {
                    attr(&mut graphic, "draw:stroke", "solid");
                    attr(&mut graphic, "svg:stroke-color", &color.rgb().to_string());
                    if let Some(w) = width {
                        attr(&mut graphic, "svg:stroke-width", &emu_to_cm(*w));
                    }
                    if *dash != Dash::Solid || head.is_some() || tail.is_some() {
                        self.rec
                            .degraded(Category::Shapes, loc, Reason::Approximated)?;
                    }
                },
            }
            if let Some(t) = &s.text {
                if let Some(ins) = t.props.insets {
                    for (k, v) in [
                        "fo:padding-left",
                        "fo:padding-top",
                        "fo:padding-right",
                        "fo:padding-bottom",
                    ]
                    .into_iter()
                    .zip(ins)
                    {
                        attr(&mut graphic, k, &emu_to_cm(v));
                    }
                }
                if let Some(a) = t.props.anchor {
                    attr(
                        &mut graphic,
                        "draw:textarea-vertical-align",
                        match a {
                            Anchor::Top => "top",
                            Anchor::Middle => "middle",
                            Anchor::Bottom => "bottom",
                        },
                    );
                }
                if let Some(w) = t.props.wrap {
                    attr(
                        &mut graphic,
                        "fo:wrap-option",
                        if w { "wrap" } else { "no-wrap" },
                    );
                }
                if t.props.warp.is_some() || t.props.vertical {
                    self.rec
                        .degraded(Category::CharacterFormatting, loc, Reason::Approximated)?;
                }
            }
            if !graphic.is_empty() {
                let fam = if s.placeholder.is_some() {
                    "presentation"
                } else {
                    "graphic"
                };
                let name = styles.style(fam, format!("<style:graphic-properties{graphic}/>"));
                attr(
                    &mut common,
                    if s.placeholder.is_some() {
                        "presentation:style-name"
                    } else {
                        "draw:style-name"
                    },
                    &name,
                );
            }
            if s.hidden {
                // Shapes have no visibility of their own; a hidden layer holds them.
                attr(&mut common, "draw:layer", HIDDEN_LAYER);
                self.hidden_layer = true;
            }
            if s.equation.is_some() {
                self.rec
                    .dropped(Category::Equations, loc, Reason::NotYetSupported)?;
            }
            let link = match &s.click {
                Some(Link::Url(v)) => Some(v.clone()),
                Some(Link::Slide(i)) => Some(format!("#Slide{}", i + 1)),
                Some(_) => {
                    self.rec
                        .dropped(Category::Actions, loc, Reason::NotRepresentable)?;
                    None
                },
                None => None,
            };
            if let Some(h) = &link {
                out.push_str("<draw:a xlink:type=\"simple\"");
                attr(out, "xlink:href", h);
                out.push('>');
            }
            let area = if x.rotation == 0 {
                bounds(x)
            } else {
                let mut a = bounds(Xfrm { x: 0, y: 0, ..x });
                let radians = -(f64::from(x.rotation) / 60_000.).to_radians();
                let (cx, cy) = (x.cx as f64 / 2., x.cy as f64 / 2.);
                let (tx, ty) = (
                    x.x as f64 + cx - cx * radians.cos() - cy * radians.sin(),
                    x.y as f64 + cy + cx * radians.sin() - cy * radians.cos(),
                );
                attr(
                    &mut a,
                    "draw:transform",
                    &format!(
                        "rotate ({radians}) translate ({} {})",
                        emu_to_cm(tx.round() as i64),
                        emu_to_cm(ty.round() as i64)
                    ),
                );
                a
            };
            // Groups pass their flips to their children, custom shapes mirror
            // their geometry and lines swap their end points.
            let mirrored = match &s.kind {
                ShapeKind::Group { .. } | ShapeKind::Connector => true,
                ShapeKind::Shape { text_box: false } => {
                    s.placeholder.is_none() && s.geometry.is_some()
                },
                _ => false,
            };
            if (x.flip_h || x.flip_v) && !mirrored {
                self.rec
                    .degraded(Category::Shapes, loc, Reason::Approximated)?;
            }
            match &s.kind {
                ShapeKind::Group { children, child } => {
                    let _ = write!(out, "<draw:g{common}>");
                    self.shapes(out, children, container, styles, Some((x, *child)))?;
                    out.push_str("</draw:g>");
                },
                ShapeKind::Connector => {
                    if !matches!(
                        &s.geometry,
                        None | Some(Geometry::Preset {
                            preset: Preset::Line | Preset::StraightConnector1,
                            ..
                        })
                    ) {
                        // A line runs straight between two points.
                        self.rec
                            .degraded(Category::Shapes, loc, Reason::Approximated)?;
                    }
                    let [(x1, y1), (x2, y2)] = line_ends(x);
                    let _ = write!(
                        out,
                        r#"<draw:line{common} svg:x1="{}" svg:y1="{}" svg:x2="{}" svg:y2="{}">"#,
                        emu_to_cm(x1),
                        emu_to_cm(y1),
                        emu_to_cm(x2),
                        emu_to_cm(y2)
                    );
                    if let Some(t) = &s.text {
                        text::write(out, t, styles, loc, self.rec)?;
                    }
                    out.push_str("</draw:line>");
                },
                kind => {
                    let frame = matches!(
                        kind,
                        ShapeKind::Picture { .. }
                            | ShapeKind::Opaque { .. }
                            | ShapeKind::Chart(_)
                            | ShapeKind::Table(_)
                            | ShapeKind::Shape { text_box: true }
                    ) || s.placeholder.is_some();
                    let tag = if frame {
                        "draw:frame"
                    } else {
                        "draw:custom-shape"
                    };
                    let _ = write!(out, "<{tag}{common}{area}>");
                    // A custom shape opens with its description; a frame ends with it.
                    let desc = s
                        .description
                        .as_ref()
                        .map(|d| format!("<svg:desc>{}</svg:desc>", escaped(d)))
                        .unwrap_or_default();
                    if !frame {
                        out.push_str(&desc);
                    }
                    match kind {
                        ShapeKind::Picture { image, crop } => {
                            if *crop != Crop::default() {
                                self.rec
                                    .degraded(Category::Images, loc, Reason::Approximated)?;
                            }
                            if let Some(path) = self.paths.get(image.0).and_then(Option::as_ref) {
                                picture(out, path);
                            }
                        },
                        ShapeKind::Opaque { what, fallback, .. } => {
                            let cat = match what {
                                Opaque::Chart => Category::Charts,
                                Opaque::Diagram => Category::Diagrams,
                                Opaque::OleObject => Category::EmbeddedObjects,
                                Opaque::Media => Category::Media,
                                Opaque::Other => Category::Shapes,
                            };
                            if let Some(path) = fallback
                                .and_then(|i| self.paths.get(i.0))
                                .and_then(Option::as_ref)
                            {
                                self.rec.degraded(cat, loc, Reason::Approximated)?;
                                picture(out, path);
                            } else {
                                self.rec.dropped(cat, loc, Reason::NotYetSupported)?;
                            }
                        },
                        ShapeKind::Chart(spec) => {
                            if let Some(bytes) = super::super::chart_preview::render(
                                spec,
                                &self.rec.options().image_limits,
                            ) {
                                self.rec
                                    .degraded(Category::Charts, loc, Reason::Approximated)?;
                                let path = format!("Pictures/chart{}.emf", self.chart);
                                self.chart += 1;
                                self.pkg.add_media(&path, &bytes, "image/x-emf")?;
                                picture(out, &path);
                            } else {
                                self.rec
                                    .dropped(Category::Charts, loc, Reason::NotYetSupported)?;
                            }
                        },
                        ShapeKind::Table(t) => self.table(out, t, styles, loc)?,
                        ShapeKind::Shape { .. } => {
                            if frame {
                                out.push_str("<draw:text-box>");
                            }
                            if let Some(t) = &s.text {
                                text::write(out, t, styles, loc, self.rec)?;
                            }
                            if frame {
                                out.push_str("</draw:text-box>");
                            } else if let Some(g) = &s.geometry {
                                // The geometry follows the text of a custom shape.
                                let (xml, loss) = geometry::write(g, x.flip_h, x.flip_v);
                                out.push_str(&xml);
                                if loss {
                                    self.rec.degraded(
                                        Category::Shapes,
                                        loc,
                                        Reason::Approximated,
                                    )?;
                                }
                            }
                        },
                        _ => {},
                    }
                    if frame {
                        out.push_str(&desc);
                    }
                    let _ = write!(out, "</{tag}>");
                },
            }
            if link.is_some() {
                out.push_str("</draw:a>");
            }
        }
        Ok(())
    }

    fn table(
        &mut self,
        out: &mut String,
        t: &Table,
        styles: &mut AutoStyles,
        loc: Location,
    ) -> Result<()> {
        out.push_str("<table:table>");
        // Widths and heights must be positive; an empty one is left to the reader.
        for w in &t.columns {
            if *w > 0 {
                let name = styles.style(
                    "table-column",
                    format!(
                        r#"<style:table-column-properties style:column-width="{}"/>"#,
                        emu_to_cm(*w)
                    ),
                );
                let _ = write!(out, r#"<table:table-column table:style-name="{name}"/>"#);
            } else {
                out.push_str("<table:table-column/>");
            }
        }
        for (height, row) in &t.rows {
            if *height > 0 {
                let name = styles.style(
                    "table-row",
                    format!(
                        r#"<style:table-row-properties style:row-height="{}"/>"#,
                        emu_to_cm(*height)
                    ),
                );
                let _ = write!(out, r#"<table:table-row table:style-name="{name}">"#);
            } else {
                out.push_str("<table:table-row>");
            }
            for c in row {
                if c.grid_span == 0 || c.row_span == 0 {
                    out.push_str("<table:covered-table-cell/>");
                    continue;
                }
                out.push_str("<table:table-cell");
                if c.grid_span > 1 {
                    attr(
                        out,
                        "table:number-columns-spanned",
                        &c.grid_span.to_string(),
                    );
                }
                if c.row_span > 1 {
                    attr(out, "table:number-rows-spanned", &c.row_span.to_string());
                }
                let mut props = String::new();
                if let Some(Fill::Solid { color, .. }) = &c.fill {
                    attr(&mut props, "fo:background-color", &color.rgb().to_string());
                } else if c
                    .fill
                    .as_ref()
                    .is_some_and(|f| !matches!(f, Fill::Inherit | Fill::None))
                {
                    self.rec
                        .degraded(Category::Tables, loc, Reason::Approximated)?;
                }
                for (key, edge) in [
                    "fo:border-left",
                    "fo:border-top",
                    "fo:border-right",
                    "fo:border-bottom",
                ]
                .into_iter()
                .zip(&c.borders)
                {
                    if let Some(Line::Solid { color, width, .. }) = edge {
                        attr(
                            &mut props,
                            key,
                            &format!(
                                "{} solid {}",
                                emu_to_cm(width.unwrap_or(12_700)),
                                color.rgb()
                            ),
                        );
                    }
                }
                if !props.is_empty() {
                    let style = styles.style(
                        "table-cell",
                        format!("<style:table-cell-properties{props}/>"),
                    );
                    attr(out, "table:style-name", &style);
                }
                out.push('>');
                text::write(out, &c.text, styles, loc, self.rec)?;
                out.push_str("</table:table-cell>");
            }
            out.push_str("</table:table-row>");
        }
        out.push_str("</table:table>");
        Ok(())
    }
}

fn picture(out: &mut String, path: &str) {
    let _ = write!(
        out,
        r#"<draw:image xlink:href="{path}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>"#
    );
}

/// Applies the flips and rotation of the enclosing group, whose box is
/// `group`, to `x`, already scaled into that box. `OpenDocument` groups carry
/// no transform, so each member takes its place on the page.
fn place_in_group(x: &mut Xfrm, group: Xfrm) {
    if !group.flip_h && !group.flip_v && group.rotation == 0 {
        return;
    }
    let (gx, gy) = (
        group.x as f64 + group.cx as f64 / 2.,
        group.y as f64 + group.cy as f64 / 2.,
    );
    let (mut px, mut py) = (x.x as f64 + x.cx as f64 / 2., x.y as f64 + x.cy as f64 / 2.);
    let mut rotation = i64::from(x.rotation);
    if group.flip_h {
        px = 2. * gx - px;
        x.flip_h = !x.flip_h;
        rotation = -rotation;
    }
    if group.flip_v {
        py = 2. * gy - py;
        x.flip_v = !x.flip_v;
        rotation = -rotation;
    }
    if group.rotation != 0 {
        // Clockwise on a page whose y axis points down.
        let theta = (f64::from(group.rotation) / 60_000.).to_radians();
        let (dx, dy) = (px - gx, py - gy);
        px = gx + dx * theta.cos() - dy * theta.sin();
        py = gy + dx * theta.sin() + dy * theta.cos();
        rotation += i64::from(group.rotation);
    }
    x.rotation = rotation.rem_euclid(21_600_000) as i32;
    x.x = (px - x.cx as f64 / 2.).round() as i64;
    x.y = (py - x.cy as f64 / 2.).round() as i64;
}

/// The start and end of a line drawn from the top left to the bottom right
/// of its box, after the box's flips and rotation.
fn line_ends(x: Xfrm) -> [(i64, i64); 2] {
    let (w, h) = (x.cx as f64 / 2., x.cy as f64 / 2.);
    let (cx, cy) = (x.x as f64 + w, x.y as f64 + h);
    let theta = (f64::from(x.rotation) / 60_000.).to_radians();
    let end = |sx: f64, sy: f64| {
        let (dx, dy) = (
            if x.flip_h { -sx } else { sx } * w,
            if x.flip_v { -sy } else { sy } * h,
        );
        (
            (cx + dx * theta.cos() - dy * theta.sin()).round() as i64,
            (cy + dx * theta.sin() + dy * theta.cos()).round() as i64,
        )
    };
    [end(-1., -1.), end(1., 1.)]
}
