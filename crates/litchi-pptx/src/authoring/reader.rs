//! Reads a PPTX package into the authoring model.
//!
//! The part graph is walked through the package's OPC relationships;
//! every part is read as a bounded element tree. Placeholder geometry and
//! text formatting are resolved against the layout and master, so a
//! consumer without layouts sees what each slide shows.

use std::collections::{HashMap, HashSet};

use litchi_core::RGBColor;
use litchi_opc::{OpcPackage, PackURI};

use super::ClickSite;
use super::model::{
    Align, Anchor, Arrow, ArrowHead, ArrowSize, Autofit, BodyProps, Bullet, Cell, Color,
    ColorScheme, Comment, Container, Crop, CustomShow, Dash, Deck, Direction, Effect, FieldKind,
    Fill, Geometry, Image, ImageRef, Issue, Layout, LayoutRole, Line, Link, ListStyle, Location,
    Master, Numbering, Opaque, OpaquePayload, ParaProps, Paragraph, Path, PathCommand,
    PictureFormat, Placeholder, PlaceholderKind, Preset, Run, RunProps, SchemeSlot, Shape,
    ShapeKind, Slide, Spacing, Speed, Subject, Table, TextBody, Theme, Transition,
    TransitionEffect, Xfrm,
};
use super::tree::Element;
mod drawing_details;
mod navigation;
pub use navigation::DrawingActions;
mod media;
pub use media::read_slide_content_with_media;
mod table_style;
use crate::{Error, Result};

const REL_LAYOUT: &str = "/slideLayout";
const REL_THEME: &str = "/theme";
const REL_NOTES: &str = "/notesSlide";
const REL_COMMENTS: &str = "/comments";

fn read_error(message: impl Into<String>) -> Error {
    Error::Invalid(message.into())
}

/// Reads `package` into a [`Deck`]: slides with their shape trees, the
/// masters, layouts and themes they follow, notes, comments, transitions,
/// custom shows and document properties.
///
/// Placeholder geometry and text formatting are resolved against the
/// layout and master, so every shape states its position and its text the
/// formatting it shows. What the model does not hold is listed in
/// [`Deck::issues`].
///
/// # Errors
///
/// Returns an error when the presentation part cannot be read.
pub fn read(package: &crate::Package) -> Result<Deck> {
    read_deck(package, false, None, None)
}

/// Read slides with their masters and the contents of their selected layouts.
/// Unselected layouts retain their catalog positions as empty custom layouts.
/// Their XML and dependent drawings are skipped.
///
/// # Errors
///
/// Returns an error when the presentation part cannot be read.
pub fn read_slide_content(package: &crate::Package) -> Result<Deck> {
    read_deck(package, true, None, None)
}

/// Read slide actions with their source positions and conversion diagnostics.
///
/// # Errors
/// Returns an error when the presentation part cannot be read.
pub fn read_for_conversion(
    package: &crate::Package,
    media: &mut super::MediaAssets,
    actions: &mut DrawingActions,
) -> Result<Deck> {
    read_deck(package, true, Some(media), Some(actions))
}

fn read_deck(
    package: &crate::Package,
    used_layouts_only: bool,
    shared: Option<&mut super::MediaAssets>,
    actions: Option<&mut DrawingActions>,
) -> Result<Deck> {
    let opc = package.opc()?;
    let mut reader = Reader {
        opc,
        actions,
        issues: Vec::new(),
        images: HashMap::new(),
        media: media::SlideMedia {
            shared,
            ..Default::default()
        },
        deck_images: Vec::new(),
        theme: Theme::default(),
        slide_parts: Vec::new(),
        table_styles: None,
    };
    let mut deck = reader.deck(used_layouts_only)?;
    deck.images = std::mem::take(&mut reader.deck_images);
    deck.issues = std::mem::take(&mut reader.issues);
    deck.metadata = package.metadata().ok();
    Ok(deck)
}

/// A parsed part with its name.
struct Loaded {
    name: PackURI,
    root: Element,
}

/// The placeholders of a layout or master, for inheritance.
#[derive(Default, Clone)]
struct Inherited {
    /// (placeholder type token, idx) -> (xfrm, list style, body props).
    placeholders: Vec<(String, Option<u32>, Option<Xfrm>, ListStyle, BodyProps)>,
}

pub(crate) fn placeholder_family(token: &str) -> &str {
    match token {
        "ctrTitle" | "title" => "title",
        "subTitle" | "body" | "obj" | "" => "body",
        other => other,
    }
}

impl Inherited {
    fn find(
        &self,
        kind: &str,
        index: Option<u32>,
    ) -> Option<&(String, Option<u32>, Option<Xfrm>, ListStyle, BodyProps)> {
        self.placeholders
            .iter()
            .find(|entry| entry.0 == kind && index.is_some() && entry.1 == index)
            .or_else(|| self.placeholders.iter().find(|entry| entry.0 == kind))
            .or_else(|| {
                index.and_then(|index| {
                    self.placeholders.iter().find(|entry| {
                        entry.1 == Some(index)
                            && placeholder_family(&entry.0) == placeholder_family(kind)
                    })
                })
            })
            .or_else(|| {
                self.placeholders
                    .iter()
                    .find(|entry| placeholder_family(&entry.0) == placeholder_family(kind))
            })
    }
}

struct MasterContext {
    inherited: Inherited,
    title: ListStyle,
    body: ListStyle,
    other: ListStyle,
}

struct Reader<'p> {
    opc: &'p OpcPackage,
    actions: Option<&'p mut DrawingActions>,
    issues: Vec<Issue>,
    images: HashMap<String, Option<ImageRef>>,
    media: media::SlideMedia<'p>,
    deck_images: Vec<Image>,
    theme: Theme,
    slide_parts: Vec<String>,
    table_styles: Option<table_style::Styles>,
}

impl Reader<'_> {
    fn issue(&mut self, subject: Subject, effect: Effect, location: Location) {
        self.issues.push(Issue {
            subject,
            effect,
            location,
        });
    }

    fn attach_equations(shapes: &mut [Shape], equations: &[crate::shape::math::Equation]) {
        for equation in equations {
            let Some(id) = equation.shape_id() else {
                continue;
            };
            fn attach(shape: &mut Shape, id: u32, omml: &str) -> bool {
                if shape.id == id {
                    shape.equation = Some(omml.to_owned());
                    return true;
                }
                if let ShapeKind::Group { children, .. } = &mut shape.kind {
                    return children.iter_mut().any(|child| attach(child, id, omml));
                }
                false
            }
            let _ = shapes
                .iter_mut()
                .any(|shape| attach(shape, id, equation.omml()));
        }
    }

    fn load(&self, name: &PackURI) -> Option<Loaded> {
        let part = self.opc.get_part(name).ok()?;
        let root = Element::parse(part.blob()).ok()?;
        Some(Loaded {
            name: name.clone(),
            root,
        })
    }

    /// The parts `owner` relates to with a relationship type ending `suffix`.
    fn related(&self, owner: &PackURI, suffix: &str) -> Vec<PackURI> {
        let Ok(part) = self.opc.get_part(owner) else {
            return Vec::new();
        };
        let mut names: Vec<_> = part
            .rels()
            .iter()
            .filter(|rel| !rel.is_external() && rel.reltype().ends_with(suffix))
            .filter_map(|rel| rel.target_partname().ok())
            .collect();
        // The relationship map has no traversal order. In particular, both
        // legacy and modern comment parts can belong to the same slide.
        names.sort_unstable_by(|a, b| a.as_str().cmp(b.as_str()));
        names
    }

    fn target(&self, owner: &PackURI, id: &str) -> Option<(String, bool, String)> {
        let part = self.opc.get_part(owner).ok()?;
        let rel = part.rels().get(id)?;
        let target = if rel.is_external() {
            rel.target_ref().to_owned()
        } else {
            rel.target_partname().ok()?.as_str().to_owned()
        };
        Some((target, rel.is_external(), rel.reltype().to_owned()))
    }

    #[allow(clippy::too_many_lines, reason = "the presentation-level walk")]
    fn deck(&mut self, used_layouts_only: bool) -> Result<Deck> {
        let main = self
            .opc
            .main_document_part()
            .map_err(|error| read_error(error.to_string()))?;
        let main_name = main.partname().clone();
        let presentation = self
            .load(&main_name)
            .ok_or_else(|| read_error("presentation part is not well-formed"))?;
        let root = &presentation.root;
        let mut deck = Deck {
            width: root
                .child("sldSz")
                .and_then(|size| size.attr_i64("cx"))
                .unwrap_or(9_144_000),
            height: root
                .child("sldSz")
                .and_then(|size| size.attr_i64("cy"))
                .unwrap_or(6_858_000),
            notes_size: root
                .child("notesSz")
                .and_then(|size| Some((size.attr_i64("cx")?, size.attr_i64("cy")?))),
            first_slide_number: root
                .attr_i64("firstSlideNum")
                .and_then(|value| u32::try_from(value).ok())
                .unwrap_or(1),
            ..Deck::default()
        };

        // Slides in order.
        let slide_names: Vec<PackURI> = root
            .child("sldIdLst")
            .map(|list| {
                list.children_named("sldId")
                    .filter_map(|id| id.attr("r:id"))
                    .filter_map(|id| self.target(&main_name, id))
                    .filter(|(_, external, _)| !external)
                    .filter_map(|(target, ..)| PackURI::new(target).ok())
                    .collect()
            })
            .unwrap_or_default();
        self.slide_parts = slide_names
            .iter()
            .map(|name| name.as_str().to_owned())
            .collect();

        let slide_layouts: Vec<_> = slide_names
            .iter()
            .map(|slide| self.related(slide, REL_LAYOUT).into_iter().next())
            .collect();
        let used_layouts =
            used_layouts_only.then(|| slide_layouts.iter().flatten().collect::<HashSet<_>>());

        // Masters and layouts.
        let master_names: Vec<PackURI> = root
            .child("sldMasterIdLst")
            .map(|list| {
                list.children_named("sldMasterId")
                    .filter_map(|id| id.attr("r:id"))
                    .filter_map(|id| self.target(&main_name, id))
                    .filter_map(|(target, ..)| PackURI::new(target).ok())
                    .collect()
            })
            .unwrap_or_default();
        let mut layout_index: HashMap<String, (usize, usize, Inherited)> = HashMap::new();
        let mut contexts: Vec<MasterContext> = Vec::new();
        for (index, name) in master_names.iter().enumerate() {
            let Some(master) = self.load(name) else {
                self.issue(
                    Subject::MastersLayouts,
                    Effect::Unreadable,
                    Location::Master { index },
                );
                continue;
            };
            let theme = self
                .related(name, REL_THEME)
                .first()
                .and_then(|theme| self.load(theme))
                .map(|theme| theme_from(&theme.root))
                .unwrap_or_default();
            if index == 0 {
                deck.theme = theme.clone();
            }
            self.theme = theme.clone();
            let styles = master.root.child("txStyles");
            let title = styles
                .and_then(|s| s.child("titleStyle"))
                .map(|s| self.list_style(s))
                .unwrap_or_default();
            let body = styles
                .and_then(|s| s.child("bodyStyle"))
                .map(|s| self.list_style(s))
                .unwrap_or_default();
            let other = styles
                .and_then(|s| s.child("otherStyle"))
                .map(|s| self.list_style(s))
                .unwrap_or_default();
            let tree = master.root.path(&["cSld", "spTree"]);
            let inherited = tree.map(|tree| self.inherited(tree)).unwrap_or_default();
            let context = MasterContext {
                inherited,
                title,
                body,
                other,
            };
            let shapes = match tree {
                Some(tree) => {
                    self.tree(tree, &master.name, Container::Master(index), None, &context)?
                },
                None => Vec::new(),
            };
            let background = self.background(&master.root, &master.name);
            let mut converted = Master {
                header_footer: master
                    .root
                    .child("hf")
                    .map(|hf| super::model::HeaderFooter {
                        date: hf.attr_bool("dt").unwrap_or(true),
                        header: hf.attr_bool("hdr").unwrap_or(true),
                        footer: hf.attr_bool("ftr").unwrap_or(true),
                        number: hf.attr_bool("sldNum").unwrap_or(true),
                    }),
                theme,
                shapes,
                background,
                title_style: context.title.clone(),
                body_style: context.body.clone(),
                other_style: context.other.clone(),
                layouts: Vec::new(),
            };
            let layout_names: Vec<PackURI> = master
                .root
                .child("sldLayoutIdLst")
                .map(|list| {
                    list.children_named("sldLayoutId")
                        .filter_map(|id| id.attr("r:id"))
                        .filter_map(|id| self.target(name, id))
                        .filter_map(|(target, ..)| PackURI::new(target).ok())
                        .collect()
                })
                .unwrap_or_default();
            for (layout_number, layout_name) in layout_names.iter().enumerate() {
                if used_layouts
                    .as_ref()
                    .is_some_and(|used| !used.contains(layout_name))
                {
                    converted.layouts.push(Layout {
                        name: None,
                        role: LayoutRole::Custom,
                        hide_master_shapes: false,
                        shapes: Vec::new(),
                        background: None,
                    });
                    continue;
                }
                let Some(layout) = self.load(layout_name) else {
                    continue;
                };
                let tree = layout.root.path(&["cSld", "spTree"]);
                let mut inherited = tree.map(|tree| self.inherited(tree)).unwrap_or_default();
                complete(&mut inherited, &context.inherited);
                let shapes = match tree {
                    Some(tree) => self.tree(
                        tree,
                        &layout.name,
                        Container::Layout(layout_number),
                        Some(&context.inherited),
                        &context,
                    )?,
                    None => Vec::new(),
                };
                let role = role_from(layout.root.attr("type").unwrap_or("cust"));
                let background = self.background(&layout.root, &layout.name);
                converted.layouts.push(Layout {
                    hide_master_shapes: layout.root.attr_bool("showMasterSp") == Some(false),
                    name: layout
                        .root
                        .child("cSld")
                        .and_then(|c| c.attr("name"))
                        .map(str::to_owned),
                    role,
                    shapes,
                    background,
                });
                layout_index.insert(
                    layout_name.as_str().to_owned(),
                    (deck.masters.len(), converted.layouts.len() - 1, inherited),
                );
            }
            deck.masters.push(converted);
            contexts.push(context);
        }
        if deck.masters.is_empty() {
            deck.masters.push(Master::default());
            contexts.push(MasterContext {
                inherited: Inherited::default(),
                title: ListStyle::default(),
                body: ListStyle::default(),
                other: ListStyle::default(),
            });
        }

        let authors = self.comment_authors(&main_name);
        let mut retained = Vec::with_capacity(slide_names.len());
        for (index, name) in slide_names.iter().enumerate() {
            let Some(slide) = self.load(name) else {
                self.issue(
                    Subject::Text,
                    Effect::Unreadable,
                    Location::Slide { slide: index },
                );
                continue;
            };
            retained.push(index);
            let output = deck.slides.len();
            self.media.read_slide(self.opc, name, output, &slide.root);
            let (master, layout, mut inherited) = slide_layouts[index]
                .as_ref()
                .and_then(|layout| layout_index.get(layout.as_str()))
                .map(|(master, layout, inherited)| (*master, Some(*layout), inherited.clone()))
                .unwrap_or_else(|| (0, (!used_layouts_only).then_some(0), Inherited::default()));
            let context = &contexts[master.min(contexts.len() - 1)];
            self.theme = deck.masters[master.min(deck.masters.len() - 1)]
                .theme
                .clone();
            // The slide inherits from its layout, then its master.
            inherited
                .placeholders
                .extend(context.inherited.placeholders.iter().cloned());
            let mut shapes = match slide.root.path(&["cSld", "spTree"]) {
                Some(tree) => self.tree(
                    tree,
                    name,
                    Container::Slide(output),
                    Some(&inherited),
                    context,
                )?,
                None => Vec::new(),
            };
            let equations = self
                .opc
                .get_part(name)
                .ok()
                .filter(|part| contains(part.blob(), b"/office/drawing/2010/main"))
                .and_then(|part| crate::shape::math::equations(part.blob()).ok())
                .unwrap_or_default();
            Self::attach_equations(&mut shapes, &equations);
            let background = self.background(&slide.root, name);
            let notes = self.notes(name);
            let transition = match slide.root.child("transition") {
                Some(element) => self.transition(element, index)?,
                None => None,
            };
            if self
                .opc
                .get_part(name)
                .is_ok_and(|part| contains(part.blob(), b"</p:transition></mc:Choice>"))
            {
                // A PowerPoint 2010+ effect; its fallback effect was read.
                self.issue(
                    Subject::Transitions,
                    Effect::Approximated,
                    Location::Slide { slide: index },
                );
            }
            let timing = if slide
                .root
                .child("timing")
                .is_some_and(|timing| !empty_timing(timing))
            {
                // The animation owner validates the complete timing tree,
                // including target identifiers and typed build lists. Keep
                // a valid sequence in the authoring model so a write can
                // preserve or regenerate the timing XML.
                let parsed = self
                    .opc
                    .get_part(name)
                    .ok()
                    .and_then(|part| {
                        crate::animations::Sequence::parse_slide_xml(
                            part.blob(),
                            crate::animations::Limits::from_source(self.opc.read_limits()),
                        )
                        .ok()
                    })
                    .filter(|sequence| !sequence.is_empty());
                if parsed.is_none() {
                    self.issue(
                        Subject::Animations,
                        Effect::NotRead,
                        Location::Slide { slide: index },
                    );
                }
                parsed
            } else {
                None
            };
            let comments = self.comments(name, &authors, index)?;
            if equations.is_empty()
                && self
                    .opc
                    .get_part(name)
                    .is_ok_and(|part| contains(part.blob(), b"<a14:m"))
            {
                // Office Math keeps only its fallback picture.
                self.issue(
                    Subject::Equations,
                    Effect::PreviewOnly,
                    Location::Slide { slide: index },
                );
            }
            deck.slides.push(Slide {
                hide_master_shapes: slide.root.attr_bool("showMasterSp") == Some(false),
                hidden: slide.root.attr_bool("show") == Some(false),
                master,
                layout,
                shapes,
                background,
                notes,
                transition,
                timing,
                comments,
            });
        }

        if let Some(list) = root.child("custShowLst") {
            for show in list.children_named("custShow") {
                let slides = show
                    .child("sldLst")
                    .map(|list| {
                        list.children_named("sld")
                            .filter_map(|sld| sld.attr("r:id"))
                            .filter_map(|id| self.target(&main_name, id))
                            .filter_map(|(target, ..)| {
                                self.slide_parts.iter().position(|name| *name == target)
                            })
                            .collect()
                    })
                    .unwrap_or_default();
                deck.custom_shows.push(CustomShow {
                    name: show.attr("name").unwrap_or_default().to_owned(),
                    slides,
                });
            }
        }
        self.remap_slides(&mut deck, retained);
        if !self.related(&main_name, "/handoutMaster").is_empty() {
            self.issue(
                Subject::Handouts,
                Effect::NotRepresentable,
                Location::Document,
            );
        }
        if root.child("embeddedFontLst").is_some() {
            self.issue(Subject::Fonts, Effect::NotRead, Location::Document);
        }
        if !self.related(&main_name, "/vbaProject").is_empty() {
            self.issue(Subject::Macros, Effect::NotRead, Location::Document);
        }
        Ok(deck)
    }

    fn comment_authors(&self, main: &PackURI) -> HashMap<String, (String, String)> {
        let mut authors = HashMap::new();
        for name in self.related(main, "/commentAuthors") {
            if let Some(list) = self.load(&name) {
                for author in list.root.children_named("cmAuthor") {
                    authors.insert(
                        author.attr("id").unwrap_or_default().to_owned(),
                        (
                            author.attr("name").unwrap_or_default().to_owned(),
                            author.attr("initials").unwrap_or_default().to_owned(),
                        ),
                    );
                }
            }
        }
        for name in self.related(main, "/authors") {
            if let Some(list) = self.load(&name) {
                for author in list.root.children_named("author") {
                    authors.insert(
                        author.attr("id").unwrap_or_default().to_owned(),
                        (
                            author.attr("name").unwrap_or_default().to_owned(),
                            author.attr("initials").unwrap_or_default().to_owned(),
                        ),
                    );
                }
            }
        }
        authors
    }

    fn comments(
        &mut self,
        slide: &PackURI,
        authors: &HashMap<String, (String, String)>,
        index: usize,
    ) -> Result<Vec<Comment>> {
        let mut comments = Vec::new();
        for name in self.related(slide, REL_COMMENTS) {
            let Some(list) = self.load(&name) else {
                continue;
            };
            let modern = list.root.prefix != "p";
            for comment in list.root.children_named("cm") {
                let author = comment
                    .attr("authorId")
                    .and_then(|id| authors.get(id))
                    .cloned()
                    .unwrap_or_default();
                let text = if modern {
                    comment
                        .child("txBody")
                        .map(|body| self.body(body, None, None, None).text())
                        .unwrap_or_default()
                } else {
                    comment
                        .child("text")
                        .map(|text| text.text.clone())
                        .unwrap_or_default()
                };
                let (x, y) = comment
                    .child("pos")
                    .map(|pos| {
                        (
                            pos.attr_i64("x").unwrap_or(0) * 3175 / 2,
                            pos.attr_i64("y").unwrap_or(0) * 3175 / 2,
                        )
                    })
                    .unwrap_or((0, 0));
                let date = comment
                    .attr("dt")
                    .or_else(|| comment.attr("created"))
                    .and_then(parse_date);
                comments.push(Comment {
                    author: author.0,
                    initials: author.1,
                    text,
                    x,
                    y,
                    date,
                });
                if modern {
                    // Threads, replies and status have no legacy equivalent.
                    self.issue(
                        Subject::Comments,
                        Effect::Approximated,
                        Location::Slide { slide: index },
                    );
                    if comment.child("replyLst").is_some() {
                        self.issue(
                            Subject::Comments,
                            Effect::NotRepresentable,
                            Location::Slide { slide: index },
                        );
                    }
                }
            }
        }
        Ok(comments)
    }

    fn notes(&mut self, slide: &PackURI) -> Option<TextBody> {
        let name = self.related(slide, REL_NOTES).into_iter().next()?;
        let notes = self.load(&name)?;
        let tree = notes.root.path(&["cSld", "spTree"])?;
        for shape in tree.children_named("sp") {
            let ph = shape.path(&["nvSpPr", "nvPr", "ph"]);
            if ph.and_then(|ph| ph.attr("type")) == Some("body") {
                let body = self.body(shape.child("txBody")?, None, None, None);
                return (!body.is_empty()).then_some(body);
            }
        }
        None
    }

    fn background(&mut self, root: &Element, owner: &PackURI) -> Option<Fill> {
        let bg = root.path(&["cSld", "bg"])?;
        let fill = if let Some(properties) = bg.child("bgPr") {
            self.fill_of(properties, owner)
        } else {
            let reference = bg.child("bgRef")?;
            self.color_of(reference).map(|color| Fill::Solid {
                color,
                alpha: 100_000,
            })
        };
        let fill = fill?;
        Some(fill)
    }

    fn inherited(&self, tree: &Element) -> Inherited {
        let mut inherited = Inherited::default();
        for shape in tree.children.iter().filter(|shape| shape.is("sp")) {
            let Some(ph) = shape.path(&["nvSpPr", "nvPr", "ph"]) else {
                continue;
            };
            let kind = ph.attr("type").unwrap_or("obj").to_owned();
            let index = ph.attr_i64("idx").and_then(|idx| u32::try_from(idx).ok());
            let xfrm = shape.path(&["spPr", "xfrm"]).and_then(xfrm_of);
            let style = shape
                .path(&["txBody", "lstStyle"])
                .map(|style| self.list_style(style))
                .unwrap_or_default();
            let body = shape
                .path(&["txBody", "bodyPr"])
                .map(body_props_of)
                .unwrap_or_default();
            inherited
                .placeholders
                .push((kind, index, xfrm, style, body));
        }
        inherited
    }

    fn tree(
        &mut self,
        tree: &Element,
        owner: &PackURI,
        container: Container,
        inherited: Option<&Inherited>,
        context: &MasterContext,
    ) -> Result<Vec<Shape>> {
        let mut shapes = Vec::new();
        for (index, element) in tree.children.iter().enumerate() {
            let location = Location::Shape { container, index };
            if let Some(shape) = self.shape(element, owner, location, inherited, context, 0)? {
                shapes.push(shape);
            }
        }
        Ok(shapes)
    }

    #[allow(
        clippy::too_many_lines,
        reason = "one dispatch over the PresentationML shape elements"
    )]
    fn shape(
        &mut self,
        element: &Element,
        owner: &PackURI,
        location: Location,
        inherited: Option<&Inherited>,
        context: &MasterContext,
        depth: usize,
    ) -> Result<Option<Shape>> {
        if depth > 32 {
            self.issue(Subject::Shapes, Effect::Unreadable, location);
            return Ok(None);
        }
        let nv = element
            .children
            .iter()
            .find(|child| child.name.starts_with("nv"));
        let c_nv_pr = nv.and_then(|nv| nv.child("cNvPr"));
        let id = c_nv_pr
            .and_then(|c| c.attr_i64("id"))
            .and_then(|id| u32::try_from(id).ok())
            .unwrap_or(0);
        let ph = nv.and_then(|nv| nv.path(&["nvPr", "ph"]));
        let ph_type = ph.map(|ph| ph.attr("type").unwrap_or("obj").to_owned());
        let ph_index = ph
            .and_then(|ph| ph.attr_i64("idx"))
            .and_then(|idx| u32::try_from(idx).ok());
        let from = match (&ph_type, inherited) {
            (Some(kind), Some(inherited)) => inherited.find(kind, ph_index).cloned(),
            _ => None,
        };
        let site = match location {
            Location::Shape {
                container: Container::Slide(index),
                ..
            } => Some(ClickSite::shape(index, id)),
            _ => None,
        };
        let mut shape = match element.name.as_str() {
            "sp" => Shape::new(
                id,
                ShapeKind::Shape {
                    text_box: nv
                        .and_then(|nv| nv.child("cNvSpPr"))
                        .and_then(|c| c.attr_bool("txBox"))
                        == Some(true),
                },
            ),
            "cxnSp" => Shape::new(id, ShapeKind::Connector),
            "pic" => {
                let blip = element
                    .path(&["blipFill", "blip"])
                    .and_then(|blip| blip.attr("r:embed").or_else(|| blip.attr("r:link")));
                let image = match blip {
                    Some(id) => self.image(owner, id, location)?,
                    None => None,
                };
                let is_media = nv.and_then(|nv| nv.child("nvPr")).is_some_and(|nv_pr| {
                    nv_pr.child("videoFile").is_some()
                        || nv_pr.child("audioFile").is_some()
                        || nv_pr.child("wavAudioFile").is_some()
                        || nv_pr.descendant("media").is_some()
                });
                let media_payload = if is_media {
                    nv.and_then(|n| n.child("nvPr")).and_then(|n| {
                        self.media
                            .payload(self.opc, owner, n, id, c_nv_pr, location)
                    })
                } else {
                    None
                };
                if is_media && media_payload.is_none() {
                    self.issue(Subject::Media, Effect::NotRead, location);
                }
                let crop =
                    element
                        .path(&["blipFill", "srcRect"])
                        .map_or_else(Crop::default, |rect| Crop {
                            left: rect.attr_i64("l").unwrap_or(0) as i32,
                            top: rect.attr_i64("t").unwrap_or(0) as i32,
                            right: rect.attr_i64("r").unwrap_or(0) as i32,
                            bottom: rect.attr_i64("b").unwrap_or(0) as i32,
                        });
                if is_media {
                    Shape::new(
                        id,
                        ShapeKind::Opaque {
                            what: Opaque::Media,
                            fallback: image,
                            payload: media_payload,
                        },
                    )
                } else {
                    match image {
                        Some(image) => Shape::new(id, ShapeKind::Picture { image, crop }),
                        None => {
                            if let Some(props) = c_nv_pr {
                                self.click_details(props, None, location, site);
                            }
                            return Ok(None);
                        },
                    }
                }
            },
            "grpSp" => {
                let mut children = Vec::new();
                for (child_index, child) in element.children.iter().enumerate() {
                    let child_location = match location {
                        Location::Shape { container, .. } => Location::Shape {
                            container,
                            index: child_index,
                        },
                        other => other,
                    };
                    if let Some(converted) =
                        self.shape(child, owner, child_location, None, context, depth + 1)?
                    {
                        children.push(converted);
                    }
                }
                let xfrm = element.path(&["grpSpPr", "xfrm"]);
                let child = xfrm
                    .map(|xfrm| {
                        let offset = xfrm.child("chOff");
                        let extent = xfrm.child("chExt");
                        (
                            offset.and_then(|o| o.attr_i64("x")).unwrap_or(0),
                            offset.and_then(|o| o.attr_i64("y")).unwrap_or(0),
                            extent.and_then(|e| e.attr_i64("cx")).unwrap_or(0),
                            extent.and_then(|e| e.attr_i64("cy")).unwrap_or(0),
                        )
                    })
                    .unwrap_or((0, 0, 0, 0));
                let mut group = Shape::new(id, ShapeKind::Group { children, child });
                group.xfrm = xfrm.and_then(xfrm_of);
                group
            },
            "graphicFrame" => {
                let Some(frame) = self.graphic_frame(element, owner, location, id, context)? else {
                    return Ok(None);
                };
                frame
            },
            "contentPart" => {
                self.issue(Subject::Ink, Effect::NotRead, location);
                return Ok(None);
            },
            "nvGrpSpPr" | "grpSpPr" | "extLst" => return Ok(None),
            _ => {
                self.issue(Subject::Other, Effect::NotRead, location);
                return Ok(None);
            },
        };
        shape.name = c_nv_pr.and_then(|c| c.attr("name")).map(str::to_owned);
        shape.description = c_nv_pr.and_then(|c| c.attr("descr")).map(str::to_owned);
        shape.hidden = c_nv_pr.and_then(|c| c.attr_bool("hidden")) == Some(true);
        shape.click = c_nv_pr
            .and_then(|c| c.child("hlinkClick"))
            .and_then(|link| self.link(link, owner));
        if self.media.shared.is_some() {
            self.drawing_effects(element, location);
        }
        if let Some(props) = c_nv_pr {
            self.click_details(props, shape.click.as_ref(), location, site);
        }
        if matches!(element.name.as_str(), "grpSp" | "graphicFrame") {
            return Ok(Some(shape));
        }
        let properties = element.child("spPr");
        shape.xfrm = properties
            .and_then(|p| p.child("xfrm"))
            .and_then(xfrm_of)
            .or_else(|| from.as_ref().and_then(|entry| entry.2));
        shape.geometry = properties.and_then(|p| self.geometry(p, location));
        if let Some(properties) = properties {
            shape.fill = self.fill_of(properties, owner).unwrap_or(Fill::Inherit);
            shape.line = properties
                .child("ln")
                .map_or(Line::Inherit, |line| self.line_of(line));
        }
        if matches!(shape.fill, Fill::Inherit) || matches!(shape.line, Line::Inherit) {
            if let Some(style) = element.child("style") {
                if matches!(shape.fill, Fill::Inherit) {
                    if let Some(color) = style
                        .child("fillRef")
                        .filter(|r| r.attr_i64("idx").unwrap_or(0) > 0)
                        .and_then(|r| self.color_of(r))
                    {
                        shape.fill = Fill::Solid {
                            color,
                            alpha: 100_000,
                        };
                    }
                }
                if matches!(shape.line, Line::Inherit) {
                    if let Some(color) = style
                        .child("lnRef")
                        .filter(|r| r.attr_i64("idx").unwrap_or(0) > 0)
                        .and_then(|r| self.color_of(r))
                    {
                        shape.line = Line::Solid {
                            color,
                            width: Some(12_700),
                            dash: Dash::Solid,
                            head: None,
                            tail: None,
                        };
                    }
                }
            }
        }
        if let Some(kind) = &ph_type {
            shape.placeholder = Some(Placeholder {
                kind: placeholder_kind(kind, ph.and_then(|ph| ph.attr("orient")) == Some("vert")),
                index: ph_index.unwrap_or(0),
            });
        }
        if let Some(body) = element.child("txBody") {
            let level_style = self.effective_style(ph_type.as_deref(), from.as_ref(), context);
            let mut text = self.body(
                body,
                Some(&level_style),
                Some(owner),
                Some((location, site)),
            );
            if body
                .child("bodyPr")
                .is_some_and(|b| b.attributes.is_empty() && b.children.is_empty())
            {
                if let Some(entry) = &from {
                    text.props = entry.4;
                }
            }
            shape.text = Some(text);
        }
        Ok(Some(shape))
    }

    /// The list style text in a shape inherits: the master text style for
    /// its placeholder family, overlaid with the layout placeholder's.
    fn effective_style(
        &self,
        ph_type: Option<&str>,
        from: Option<&(String, Option<u32>, Option<Xfrm>, ListStyle, BodyProps)>,
        context: &MasterContext,
    ) -> ListStyle {
        let mut base = match ph_type {
            Some("title" | "ctrTitle") => context.title.clone(),
            Some("body" | "obj" | "subTitle") => context.body.clone(),
            Some(_) => context.other.clone(),
            None => context.other.clone(),
        };
        if let Some(entry) = from {
            overlay(&mut base, &entry.3);
        }
        base
    }

    fn graphic_frame(
        &mut self,
        element: &Element,
        owner: &PackURI,
        location: Location,
        id: u32,
        context: &MasterContext,
    ) -> Result<Option<Shape>> {
        let _ = context;
        let xfrm = element.child("xfrm").and_then(xfrm_of);
        let Some(data) = element.path(&["graphic", "graphicData"]) else {
            return Ok(None);
        };
        let uri = data.attr("uri").unwrap_or_default();
        if let Some(table) = data.child("tbl") {
            let mut converted = Table::default();
            if let Some(grid) = table.child("tblGrid") {
                converted.columns = grid
                    .children_named("gridCol")
                    .map(|col| col.attr_i64("w").unwrap_or(0))
                    .collect();
            }
            for row in table.children_named("tr") {
                let mut cells = Vec::new();
                for cell in row.children_named("tc") {
                    let properties = cell.child("tcPr");
                    let borders = ["lnL", "lnT", "lnR", "lnB"].map(|side| {
                        properties
                            .and_then(|p| p.child(side))
                            .map(|line| self.line_of(line))
                    });
                    cells.push(Cell {
                        text: cell
                            .child("txBody")
                            .map(|body| {
                                let site = match location {
                                    Location::Shape {
                                        container: Container::Slide(slide),
                                        ..
                                    } => Some(ClickSite {
                                        cell: Some((converted.rows.len(), cells.len())),
                                        ..ClickSite::shape(slide, id)
                                    }),
                                    _ => None,
                                };
                                self.body(body, None, Some(owner), Some((location, site)))
                            })
                            .unwrap_or_default(),
                        fill: properties.and_then(|p| self.fill_of(p, owner)),
                        grid_span: if cell.attr_bool("hMerge") == Some(true) {
                            0
                        } else {
                            cell.attr_i64("gridSpan")
                                .and_then(|v| u32::try_from(v).ok())
                                .unwrap_or(1)
                        },
                        row_span: if cell.attr_bool("vMerge") == Some(true) {
                            0
                        } else {
                            cell.attr_i64("rowSpan")
                                .and_then(|v| u32::try_from(v).ok())
                                .unwrap_or(1)
                        },
                        borders,
                    });
                }
                converted.rows.push((row.attr_i64("h").unwrap_or(0), cells));
            }
            if let Some(props) = table.child("tblPr") {
                self.apply_table_style(props, owner, &mut converted, location);
            }
            let mut shape = Shape::new(id, ShapeKind::Table(converted));
            shape.xfrm = xfrm;
            return Ok(Some(shape));
        }
        if let Some(chart) = data.child("chart")
            && let Some((target, false, kind)) =
                chart.attr("r:id").and_then(|id| self.target(owner, id))
            && (kind.ends_with("/chart") || kind.ends_with("/chartEx"))
            && let Some(part) = PackURI::new(target)
                .ok()
                .and_then(|name| self.opc.get_part(&name).ok())
            && let Ok(spec) = read_chart(part.blob())
        {
            let mut shape = Shape::new(id, ShapeKind::Chart(Box::new(spec)));
            shape.xfrm = xfrm;
            return Ok(Some(shape));
        }
        let what = if uri.ends_with("/chart") || uri.contains("chartex") {
            Opaque::Chart
        } else if uri.ends_with("/diagram") {
            Opaque::Diagram
        } else if uri.ends_with("/ole") || uri.contains("/oleObject") {
            Opaque::OleObject
        } else {
            Opaque::Other
        };
        // An OLE object carries its preview picture.
        let fallback = match data.descendant("pic") {
            Some(picture) => match picture
                .path(&["blipFill", "blip"])
                .and_then(|blip| blip.attr("r:embed"))
            {
                Some(rel) => self.image(owner, rel, location)?,
                None => None,
            },
            None => None,
        };
        if what == Opaque::Diagram {
            if let Some(shapes) = self.diagram_drawing(owner, data, location, context)? {
                self.issue(Subject::Diagrams, Effect::Flattened, location);
                let mut group = Shape::new(
                    id,
                    ShapeKind::Group {
                        children: shapes,
                        child: xfrm.map_or((0, 0, 0, 0), |x| (0, 0, x.cx, x.cy)),
                    },
                );
                group.xfrm = xfrm;
                return Ok(Some(group));
            }
        }
        let subject = match what {
            Opaque::Chart => Subject::Charts,
            Opaque::Diagram => Subject::Diagrams,
            Opaque::OleObject => Subject::EmbeddedObjects,
            Opaque::Media => Subject::Media,
            Opaque::Other => Subject::Other,
        };
        let payload = if what == Opaque::OleObject {
            data.descendant("oleObj")
                .and_then(|object| object.attr("r:id"))
                .and_then(|relationship| self.target(owner, relationship))
                .filter(|(_, external, ..)| !external)
                .and_then(|(target, ..)| PackURI::new(target).ok())
                .and_then(|part_name| self.opc.get_part(&part_name).ok())
                .map(|part| OpaquePayload {
                    content_type: part.content_type().to_owned(),
                    bytes: part.blob().to_vec(),
                    media_kind: None,
                    target: None,
                })
        } else {
            None
        };
        if payload.is_none() {
            let effect = if fallback.is_some() {
                Effect::PreviewOnly
            } else {
                Effect::NotRead
            };
            self.issue(subject, effect, location);
        }
        let mut shape = Shape::new(
            id,
            ShapeKind::Opaque {
                what,
                fallback,
                payload,
            },
        );
        if let Some(ole) = data.descendant("oleObj") {
            shape.ole_program = ole.attr("progId").map(str::to_owned);
            shape.ole_icon = ole.attr_bool("showAsIcon").unwrap_or(false);
        }
        shape.xfrm = xfrm;
        Ok(Some(shape))
    }

    /// The drawing fallback PowerPoint saves beside a SmartArt diagram.
    fn diagram_drawing(
        &mut self,
        owner: &PackURI,
        data: &Element,
        location: Location,
        context: &MasterContext,
    ) -> Result<Option<Vec<Shape>>> {
        let Some(ids) = data.child("relIds") else {
            return Ok(None);
        };
        let Some(data_part) = ids
            .attr("r:dm")
            .and_then(|id| self.target(owner, id))
            .and_then(|(t, ..)| PackURI::new(t).ok())
        else {
            return Ok(None);
        };
        let drawing = self
            .related(&data_part, "/diagramDrawing")
            .into_iter()
            .next()
            .or_else(|| self.related(owner, "/diagramDrawing").into_iter().next());
        let Some(drawing) = drawing.and_then(|name| self.load(&name)) else {
            return Ok(None);
        };
        let Some(tree) = drawing.root.child("spTree") else {
            return Ok(None);
        };
        let mut shapes = Vec::new();
        for element in &tree.children {
            if let Some(shape) = self.shape(element, &drawing.name, location, None, context, 1)? {
                shapes.push(shape);
            }
        }
        Ok(Some(shapes))
    }

    fn image(&mut self, owner: &PackURI, id: &str, location: Location) -> Result<Option<ImageRef>> {
        let Some((target, external, _)) = self.target(owner, id) else {
            self.issue(Subject::Images, Effect::Unreadable, location);
            return Ok(None);
        };
        if external {
            self.issue(Subject::Images, Effect::NotRead, location);
            return Ok(None);
        }
        if let Some(known) = self.images.get(&target) {
            return Ok(*known);
        }
        let bytes = PackURI::new(target.clone())
            .ok()
            .and_then(|name| self.opc.get_part(&name).ok())
            .map(|part| part.blob().to_vec());
        let result = match bytes {
            Some(bytes) if !bytes.is_empty() => {
                let mut kind = PictureFormat::sniff(&bytes);
                if kind == PictureFormat::Other && target.to_ascii_lowercase().ends_with(".pct") {
                    kind = PictureFormat::Pict;
                }
                self.deck_images.push(Image { bytes, kind });
                Some(ImageRef(self.deck_images.len() - 1))
            },
            _ => {
                self.issue(Subject::Images, Effect::Unreadable, location);
                None
            },
        };
        self.images.insert(target, result);
        Ok(result)
    }

    fn link(&self, element: &Element, owner: &PackURI) -> Option<Link> {
        let action = element.attr("action").unwrap_or_default();
        if let Some(jump) = action.strip_prefix("ppaction://hlinkshowjump?jump=") {
            return Some(match jump {
                "nextslide" => Link::NextSlide,
                "previousslide" => Link::PreviousSlide,
                "firstslide" => Link::FirstSlide,
                "lastslide" | "lastslideviewed" => Link::LastSlide,
                "endshow" => Link::EndShow,
                _ => return None,
            });
        }
        let id = element.attr("r:id").filter(|id| !id.is_empty())?;
        let (target, external, _) = self.target(owner, id)?;
        if external {
            return Some(Link::Url(target));
        }
        if action.starts_with("ppaction://hlinksldjump") || action.is_empty() {
            return self
                .slide_parts
                .iter()
                .position(|name| *name == target)
                .map(Link::Slide);
        }
        None
    }

    fn geometry(&mut self, properties: &Element, location: Location) -> Option<Geometry> {
        if let Some(preset) = properties.child("prstGeom") {
            let token = preset.attr("prst").unwrap_or("rect");
            let Some(preset_value) = token.parse::<Preset>().ok() else {
                self.issue(Subject::Shapes, Effect::Approximated, location);
                return Some(Geometry::Preset {
                    preset: Preset::Rect,
                    adjust: Vec::new(),
                });
            };
            let adjust = preset
                .child("avLst")
                .map(|list| {
                    list.children_named("gd")
                        .filter_map(|gd| {
                            let value =
                                gd.attr("fmla")?.strip_prefix("val ")?.trim().parse().ok()?;
                            Some((gd.attr("name")?.to_owned(), value))
                        })
                        .collect()
                })
                .unwrap_or_default();
            return Some(Geometry::Preset {
                preset: preset_value,
                adjust,
            });
        }
        let custom = properties.child("custGeom")?;
        let mut paths = Vec::new();
        for path in custom.child("pathLst")?.children_named("path") {
            let width = path.attr_i64("w").unwrap_or(0);
            let height = path.attr_i64("h").unwrap_or(0);
            let point = |element: &Element| -> (i64, i64) {
                (coordinate(element.attr("x")), coordinate(element.attr("y")))
            };
            let mut commands = Vec::new();
            let mut current = (0i64, 0i64);
            for command in &path.children {
                match command.name.as_str() {
                    "moveTo" => {
                        if let Some(pt) = command.child("pt") {
                            current = point(pt);
                            commands.push(PathCommand::MoveTo(current.0, current.1));
                        }
                    },
                    "lnTo" => {
                        if let Some(pt) = command.child("pt") {
                            current = point(pt);
                            commands.push(PathCommand::LineTo(current.0, current.1));
                        }
                    },
                    "cubicBezTo" => {
                        let points: Vec<_> = command.children_named("pt").map(point).collect();
                        if points.len() == 3 {
                            current = points[2];
                            commands.push(PathCommand::CubicTo([points[0], points[1], points[2]]));
                        }
                    },
                    "quadBezTo" => {
                        let points: Vec<_> = command.children_named("pt").map(point).collect();
                        if points.len() == 2 {
                            // Elevate the quadratic to a cubic.
                            let c1 = (
                                current.0 + 2 * (points[0].0 - current.0) / 3,
                                current.1 + 2 * (points[0].1 - current.1) / 3,
                            );
                            let c2 = (
                                points[1].0 + 2 * (points[0].0 - points[1].0) / 3,
                                points[1].1 + 2 * (points[0].1 - points[1].1) / 3,
                            );
                            current = points[1];
                            commands.push(PathCommand::CubicTo([c1, c2, points[1]]));
                        }
                    },
                    "close" => commands.push(PathCommand::Close),
                    _ => {
                        self.issue(Subject::Shapes, Effect::Approximated, location);
                    },
                }
            }
            if !commands.is_empty() {
                if !matches!(commands.first(), Some(PathCommand::MoveTo(..))) {
                    commands.insert(0, PathCommand::MoveTo(0, 0));
                }
                paths.push(Path {
                    width,
                    height,
                    commands,
                    filled: path.attr("fill") != Some("none"),
                    stroked: path.attr_bool("stroke") != Some(false),
                });
            }
        }
        (!paths.is_empty()).then_some(Geometry::Custom(paths))
    }

    fn fill_of(&mut self, properties: &Element, owner: &PackURI) -> Option<Fill> {
        for child in &properties.children {
            match child.name.as_str() {
                "noFill" => return Some(Fill::None),
                "solidFill" => {
                    let (color, alpha) = self.color_with_alpha(child)?;
                    return Some(Fill::Solid { color, alpha });
                },
                "gradFill" => {
                    let stops: Vec<(u32, Color)> = child
                        .child("gsLst")
                        .map(|list| {
                            list.children_named("gs")
                                .filter_map(|gs| {
                                    Some((
                                        gs.attr_i64("pos").unwrap_or(0).clamp(0, 100_000) as u32,
                                        self.color_of(gs)?,
                                    ))
                                })
                                .collect()
                        })
                        .unwrap_or_default();
                    if stops.is_empty() {
                        return None;
                    }
                    let angle = child
                        .child("lin")
                        .and_then(|lin| lin.attr_i64("ang"))
                        .unwrap_or(0) as i32;
                    return Some(Fill::Gradient { stops, angle });
                },
                "pattFill" => {
                    let foreground = child
                        .child("fgClr")
                        .and_then(|c| self.color_of(c))
                        .unwrap_or(Color::Rgb(RGBColor::new(0, 0, 0)));
                    let background = child
                        .child("bgClr")
                        .and_then(|c| self.color_of(c))
                        .unwrap_or(Color::Rgb(RGBColor::new(0xFF, 0xFF, 0xFF)));
                    return Some(Fill::Pattern {
                        foreground,
                        background,
                    });
                },
                "blipFill" => {
                    let id = child.child("blip").and_then(|blip| blip.attr("r:embed"))?;
                    let image = self.image(owner, id, Location::Document).ok().flatten()?;
                    return Some(Fill::Picture(image));
                },
                "grpFill" => return Some(Fill::Inherit),
                _ => {},
            }
        }
        None
    }

    fn line_of(&mut self, line: &Element) -> Line {
        if line.child("noFill").is_some() {
            return Line::None;
        }
        let color = line
            .child("solidFill")
            .and_then(|fill| self.color_of(fill))
            .or_else(|| {
                line.child("gradFill")
                    .and_then(|g| g.descendant("gs"))
                    .and_then(|gs| self.color_of(gs))
            });
        let width = line.attr_i64("w");
        let Some(color) = color else {
            return if width.is_some() {
                Line::Solid {
                    color: Color::Rgb(RGBColor::new(0, 0, 0)),
                    width,
                    dash: Dash::Solid,
                    head: None,
                    tail: None,
                }
            } else {
                Line::Inherit
            };
        };
        let dash = match line.child("prstDash").and_then(|d| d.attr("val")) {
            Some("dot") => Dash::Dot,
            Some("dash") => Dash::Dash,
            Some("lgDash") => Dash::LongDash,
            Some("dashDot") => Dash::DashDot,
            Some("lgDashDot") => Dash::LongDashDot,
            Some("lgDashDotDot") => Dash::LongDashDotDot,
            Some("sysDash") => Dash::SystemDash,
            Some("sysDot") => Dash::SystemDot,
            Some("sysDashDot") => Dash::SystemDashDot,
            Some("sysDashDotDot") => Dash::SystemDashDotDot,
            _ => Dash::Solid,
        };
        let arrow = |name: &str| {
            let end = line.child(name)?;
            let kind = match end.attr("type")? {
                "triangle" => Arrow::Triangle,
                "stealth" => Arrow::Stealth,
                "diamond" => Arrow::Diamond,
                "oval" => Arrow::Oval,
                "arrow" => Arrow::Open,
                _ => return None,
            };
            let size = |value: Option<&str>| match value {
                Some("sm") => ArrowSize::Small,
                Some("lg") => ArrowSize::Large,
                _ => ArrowSize::Medium,
            };
            Some(ArrowHead {
                kind,
                width: size(end.attr("w")),
                length: size(end.attr("len")),
            })
        };
        Line::Solid {
            color,
            width,
            dash,
            head: arrow("headEnd"),
            tail: arrow("tailEnd"),
        }
    }

    fn color_with_alpha(&self, holder: &Element) -> Option<(Color, u32)> {
        let element = holder.children.iter().find(|c| {
            matches!(
                c.name.as_str(),
                "srgbClr" | "schemeClr" | "sysClr" | "prstClr" | "scrgbClr" | "hslClr"
            )
        })?;
        let alpha = element
            .child("alpha")
            .and_then(|a| a.attr_i64("val"))
            .map_or(100_000, |v| v.clamp(0, 100_000) as u32);
        Some((self.color_element(element)?, alpha))
    }

    fn color_of(&self, holder: &Element) -> Option<Color> {
        self.color_with_alpha(holder).map(|(color, _)| color)
    }

    fn color_element(&self, element: &Element) -> Option<Color> {
        let base = match element.name.as_str() {
            "srgbClr" => Color::Rgb(parse_hex(element.attr("val")?)?),
            "sysClr" => Color::Rgb(parse_hex(element.attr("lastClr").unwrap_or("000000"))?),
            "prstClr" => Color::Rgb(match element.attr("val")? {
                "white" => RGBColor::new(0xFF, 0xFF, 0xFF),
                "red" => RGBColor::new(0xFF, 0, 0),
                "green" => RGBColor::new(0, 0x80, 0),
                "blue" => RGBColor::new(0, 0, 0xFF),
                "yellow" => RGBColor::new(0xFF, 0xFF, 0),
                "gray" => RGBColor::new(0x80, 0x80, 0x80),
                _ => RGBColor::new(0, 0, 0),
            }),
            "schemeClr" => {
                let slot = match element.attr("val")? {
                    "tx1" | "dk1" => SchemeSlot::Dark1,
                    "bg1" | "lt1" => SchemeSlot::Light1,
                    "tx2" | "dk2" => SchemeSlot::Dark2,
                    "bg2" | "lt2" => SchemeSlot::Light2,
                    "accent1" => SchemeSlot::Accent(0),
                    "accent2" => SchemeSlot::Accent(1),
                    "accent3" => SchemeSlot::Accent(2),
                    "accent4" => SchemeSlot::Accent(3),
                    "accent5" => SchemeSlot::Accent(4),
                    "accent6" => SchemeSlot::Accent(5),
                    "hlink" => SchemeSlot::Hyperlink,
                    "folHlink" => SchemeSlot::FollowedHyperlink,
                    _ => SchemeSlot::Dark1,
                };
                Color::Scheme(slot, self.theme.colors.get(slot))
            },
            _ => return None,
        };
        // Luminance modulation and offset turn a theme color into a
        // concrete one.
        let modulate = element.child("lumMod").and_then(|m| m.attr_i64("val"));
        let offset = element.child("lumOff").and_then(|m| m.attr_i64("val"));
        let tint = element.child("tint").and_then(|m| m.attr_i64("val"));
        let shade = element.child("shade").and_then(|m| m.attr_i64("val"));
        if modulate.is_none() && offset.is_none() && tint.is_none() && shade.is_none() {
            return Some(base);
        }
        let mut rgb = base.rgb();
        if modulate.is_some() || offset.is_some() {
            rgb = luminance(rgb, modulate.unwrap_or(100_000), offset.unwrap_or(0));
        }
        if let Some(shade) = shade {
            let scale = |c: u8| {
                (f64::from(c) * shade as f64 / 100_000.0)
                    .round()
                    .clamp(0.0, 255.0) as u8
            };
            rgb = RGBColor::new(scale(rgb.r), scale(rgb.g), scale(rgb.b));
        }
        if let Some(tint) = tint {
            let scale = |c: u8| {
                (255.0 - (255.0 - f64::from(c)) * tint as f64 / 100_000.0)
                    .round()
                    .clamp(0.0, 255.0) as u8
            };
            rgb = RGBColor::new(scale(rgb.r), scale(rgb.g), scale(rgb.b));
        }
        Some(Color::Rgb(rgb))
    }

    fn list_style(&self, element: &Element) -> ListStyle {
        let mut style = ListStyle::default();
        for level in 1..=9 {
            let name = format!("lvl{level}pPr");
            match element.child(&name) {
                Some(properties) => {
                    let para = self.para_props(properties);
                    let run = properties
                        .child("defRPr")
                        .map(|r| self.run_props(r, None))
                        .unwrap_or_default();
                    style.levels.push((para, run));
                },
                None => style
                    .levels
                    .push((ParaProps::default(), RunProps::default())),
            }
        }
        style
    }

    fn para_props(&self, element: &Element) -> ParaProps {
        let spacing = |name: &str| {
            let holder = element.child(name)?;
            if let Some(pct) = holder.child("spcPct") {
                return Some(Spacing::Percent(
                    pct.attr_i64("val")?.clamp(0, 13_200_000) as u32
                ));
            }
            holder.child("spcPts").and_then(|pts| {
                Some(Spacing::Points(
                    pts.attr_i64("val")?.clamp(0, 158_400) as u32
                ))
            })
        };
        let mut bullet = Bullet::Inherit;
        let color = element.child("buClr").and_then(|c| self.color_of(c));
        let size = element
            .child("buSzPct")
            .and_then(|s| s.attr_i64("val"))
            .map(|v| v.clamp(25_000, 400_000) as u32);
        let font = element
            .child("buFont")
            .and_then(|f| f.attr("typeface"))
            .map(str::to_owned);
        if element.child("buNone").is_some() {
            bullet = Bullet::None;
        } else if let Some(character) = element
            .child("buChar")
            .and_then(|c| c.attr("char"))
            .and_then(|c| c.chars().next())
        {
            bullet = Bullet::Char {
                character,
                font,
                size,
                color,
            };
        } else if let Some(number) = element.child("buAutoNum") {
            let scheme = match number.attr("type").unwrap_or_default() {
                "arabicParenR" => Numbering::ArabicParenRight,
                "romanUcPeriod" => Numbering::RomanUpperPeriod,
                "romanLcPeriod" => Numbering::RomanLowerPeriod,
                "alphaUcPeriod" => Numbering::AlphaUpperPeriod,
                "alphaLcPeriod" => Numbering::AlphaLowerPeriod,
                "alphaLcParenR" => Numbering::AlphaLowerParenRight,
                _ => Numbering::ArabicPeriod,
            };
            bullet = Bullet::Number {
                scheme,
                start_at: number
                    .attr_i64("startAt")
                    .and_then(|v| u16::try_from(v).ok())
                    .unwrap_or(1),
            };
        }
        ParaProps {
            level: element
                .attr_i64("lvl")
                .and_then(|v| u8::try_from(v).ok())
                .unwrap_or(0)
                .min(8),
            align: element.attr("algn").and_then(|a| match a {
                "l" => Some(Align::Left),
                "ctr" => Some(Align::Center),
                "r" => Some(Align::Right),
                "just" | "justLow" | "thaiDist" => Some(Align::Justify),
                "dist" => Some(Align::Distributed),
                _ => None,
            }),
            margin_left: element.attr_i64("marL"),
            indent: element.attr_i64("indent"),
            line_spacing: spacing("lnSpc"),
            space_before: spacing("spcBef"),
            space_after: spacing("spcAft"),
            bullet,
            right_to_left: element.attr_bool("rtl"),
        }
    }

    fn run_props(&self, element: &Element, owner: Option<&PackURI>) -> RunProps {
        let font = |name: &str| {
            element
                .child(name)
                .and_then(|f| f.attr("typeface"))
                .filter(|f| !f.is_empty())
                .map(|typeface| self.theme_font(typeface))
        };
        RunProps {
            bold: element.attr_bool("b"),
            italic: element.attr_bool("i"),
            underline: element.attr("u").map(|u| u != "none"),
            strike: element.attr("strike").map(|s| s != "noStrike"),
            size: element.attr_i64("sz").and_then(|s| u32::try_from(s).ok()),
            color: element.child("solidFill").and_then(|f| self.color_of(f)),
            latin: font("latin"),
            east_asian: font("ea"),
            complex: font("cs"),
            symbol: font("sym"),
            baseline: element.attr_i64("baseline").map(|b| b as i32),
            link: owner.and_then(|owner| {
                element
                    .child("hlinkClick")
                    .and_then(|link| self.link(link, owner))
            }),
        }
    }

    fn theme_font(&self, typeface: &str) -> String {
        match typeface {
            "+mj-lt" => self
                .theme
                .major_latin
                .clone()
                .unwrap_or_else(|| "Calibri".to_owned()),
            "+mn-lt" => self
                .theme
                .minor_latin
                .clone()
                .unwrap_or_else(|| "Calibri".to_owned()),
            "+mj-ea" => self.theme.major_east_asian.clone().unwrap_or_default(),
            "+mn-ea" => self.theme.minor_east_asian.clone().unwrap_or_default(),
            other => other.to_owned(),
        }
    }

    /// A text body; `style` supplies inherited per-level formatting that
    /// fills what runs and paragraphs leave unstated.
    fn body(
        &mut self,
        element: &Element,
        style: Option<&ListStyle>,
        owner: Option<&PackURI>,
        target: Option<(Location, Option<ClickSite>)>,
    ) -> TextBody {
        let mut body = TextBody {
            props: element
                .child("bodyPr")
                .map(body_props_of)
                .unwrap_or_default(),
            paragraphs: Vec::new(),
        };
        let mut local = style.cloned().unwrap_or_default();
        if let Some(list) = element.child("lstStyle") {
            overlay(&mut local, &self.list_style(list));
        }
        for paragraph in element.children_named("p") {
            let mut props = paragraph
                .child("pPr")
                .map(|p| self.para_props(p))
                .unwrap_or_default();
            let (level_para, level_run) = local
                .levels
                .get(usize::from(props.level))
                .cloned()
                .unwrap_or_default();
            fill_para(&mut props, &level_para);
            let mut runs = Vec::new();
            for run in &paragraph.children {
                let (line_break, field) = match run.name.as_str() {
                    "r" => (false, None),
                    "br" => (true, None),
                    "fld" => (false, field_kind(run.attr("type").unwrap_or_default())),
                    _ => continue,
                };
                let local_props = run.child("rPr");
                let mut run_props = local_props
                    .map(|r| self.run_props(r, owner))
                    .unwrap_or_default();
                if let Some((location, site)) = target
                    && let Some(props) = local_props
                {
                    self.click_details(
                        props,
                        run_props.link.as_ref(),
                        location,
                        site.map(|site| ClickSite {
                            run: Some((body.paragraphs.len(), runs.len())),
                            ..site
                        }),
                    );
                }
                fill_run(&mut run_props, &level_run);
                runs.push(Run {
                    text: run.child("t").map(|t| t.text.clone()).unwrap_or_default(),
                    props: run_props,
                    line_break,
                    field,
                });
            }
            let end_props = paragraph.child("endParaRPr").map(|r| {
                let mut props = self.run_props(r, None);
                fill_run(&mut props, &level_run);
                props
            });
            body.paragraphs.push(Paragraph {
                props,
                runs,
                end_props,
            });
        }
        body
    }

    fn transition(&mut self, element: &Element, slide: usize) -> Result<Option<Transition>> {
        let speed = match element.attr("spd") {
            Some("slow") => Speed::Slow,
            Some("med") => Speed::Medium,
            _ => Speed::Fast,
        };
        let on_click = element.attr_bool("advClick") != Some(false);
        let after_ms = element
            .attr_i64("advTm")
            .and_then(|v| u32::try_from(v).ok());
        let effect_element = element
            .children
            .iter()
            .find(|c| !matches!(c.name.as_str(), "sndAc" | "extLst"));
        let direction = effect_element
            .and_then(|e| e.attr("dir"))
            .and_then(|dir| match dir {
                "l" => Some(Direction::Left),
                "r" => Some(Direction::Right),
                "u" => Some(Direction::Up),
                "d" => Some(Direction::Down),
                "lu" => Some(Direction::LeftUp),
                "ru" => Some(Direction::RightUp),
                "ld" => Some(Direction::LeftDown),
                "rd" => Some(Direction::RightDown),
                "horz" => Some(Direction::Horizontal),
                "vert" => Some(Direction::Vertical),
                "in" => Some(Direction::In),
                "out" => Some(Direction::Out),
                _ => None,
            });
        let mut exact = true;
        let effect = match effect_element.map(|e| e.name.as_str()) {
            None => TransitionEffect::None,
            Some(name) => match name {
                "fade" => TransitionEffect::Fade,
                "cut" => TransitionEffect::Cut,
                "push" => TransitionEffect::Push,
                "wipe" => TransitionEffect::Wipe,
                "split" => TransitionEffect::Split,
                "pull" => TransitionEffect::Pull,
                "cover" => TransitionEffect::Cover,
                "randomBar" => TransitionEffect::RandomBar,
                "circle" => TransitionEffect::Circle,
                "dissolve" => TransitionEffect::Dissolve,
                "checker" => TransitionEffect::Checker,
                "blinds" => TransitionEffect::Blinds,
                "strips" => TransitionEffect::Strips,
                "zoom" => TransitionEffect::Zoom,
                "random" => TransitionEffect::Random,
                "diamond" => TransitionEffect::Diamond,
                "plus" => TransitionEffect::Plus,
                "wedge" => TransitionEffect::Wedge,
                "wheel" => TransitionEffect::Wheel,
                "newsflash" => TransitionEffect::Newsflash,
                _ => {
                    exact = false;
                    TransitionEffect::Fade
                },
            },
        };
        if exact {
        } else {
            self.issue(
                Subject::Transitions,
                Effect::Approximated,
                Location::Slide { slide },
            );
        }
        Ok(Some(Transition {
            effect,
            direction,
            speed,
            on_click,
            after_ms,
        }))
    }
}

/// Fills what layout placeholders leave unstated from the master's.
fn complete(layout: &mut Inherited, master: &Inherited) {
    for entry in &mut layout.placeholders {
        let Some(base) = master.find(&entry.0, entry.1) else {
            continue;
        };
        if entry.2.is_none() {
            entry.2 = base.2;
        }
        let mut style = base.3.clone();
        overlay(&mut style, &entry.3);
        entry.3 = style;
        if entry.4 == BodyProps::default() {
            entry.4 = base.4;
        }
    }
}

fn read_chart(xml: &[u8]) -> litchi_drawingml::Result<super::chart::Spec> {
    let limits = litchi_drawingml::chart::Limits::DEFAULT;
    if litchi_drawingml::chart::chartex::is_chartex(xml) {
        return super::chart::read(xml, &limits).map(|parsed| parsed.spec);
    }
    let model = litchi_drawingml::chart::reader::read(xml, &limits)?;
    super::chart::Spec::of(&model)
}

/// PowerPoint writes a timing root even on slides with no effects or builds.
fn empty_timing(timing: &Element) -> bool {
    let [list] = timing.children.as_slice() else {
        return timing.children.is_empty();
    };
    let [parallel] = list.children.as_slice() else {
        return false;
    };
    let [root] = parallel.children.as_slice() else {
        return false;
    };
    list.name == "tnLst"
        && parallel.name == "par"
        && root.name == "cTn"
        && root.attr("nodeType") == Some("tmRoot")
        && root.attr("presetID").is_none()
        && root.children.is_empty()
}

fn contains(haystack: &[u8], needle: &[u8]) -> bool {
    memchr::memmem::find(haystack, needle).is_some()
}

fn coordinate(value: Option<&str>) -> i64 {
    value.and_then(|v| v.trim().parse().ok()).unwrap_or(0)
}

fn xfrm_of(element: &Element) -> Option<Xfrm> {
    let offset = element.child("off")?;
    let extent = element.child("ext")?;
    Some(Xfrm {
        x: offset.attr_i64("x")?,
        y: offset.attr_i64("y")?,
        cx: extent.attr_i64("cx")?,
        cy: extent.attr_i64("cy")?,
        rotation: element.attr_i64("rot").unwrap_or(0) as i32,
        flip_h: element.attr_bool("flipH") == Some(true),
        flip_v: element.attr_bool("flipV") == Some(true),
    })
}

fn body_props_of(element: &Element) -> BodyProps {
    let inset = |name: &str| element.attr_i64(name);
    let insets = (inset("lIns").is_some()
        || inset("tIns").is_some()
        || inset("rIns").is_some()
        || inset("bIns").is_some())
    .then(|| {
        [
            inset("lIns").unwrap_or(91_440),
            inset("tIns").unwrap_or(45_720),
            inset("rIns").unwrap_or(91_440),
            inset("bIns").unwrap_or(45_720),
        ]
    });
    BodyProps {
        warp: element.child("prstTxWarp").and_then(|warp| {
            let preset = warp.attr("prst")?.parse().ok()?;
            let mut adjustments = [None; 2];
            for guide in warp
                .child("avLst")
                .into_iter()
                .flat_map(|a| a.children_named("gd"))
            {
                let index = match guide.attr("name") {
                    Some("adj" | "adj1") => 0,
                    Some("adj2") => 1,
                    _ => continue,
                };
                adjustments[index] = guide
                    .attr("fmla")
                    .and_then(|f| f.strip_prefix("val "))
                    .and_then(|v| v.parse().ok());
            }
            Some(super::model::TextWarp {
                preset,
                adjustments,
            })
        }),
        anchor: element.attr("anchor").map(|a| match a {
            "ctr" => Anchor::Middle,
            "b" => Anchor::Bottom,
            _ => Anchor::Top,
        }),
        insets,
        wrap: element.attr("wrap").map(|w| w != "none"),
        autofit: if element.child("spAutoFit").is_some() {
            Some(Autofit::Shape)
        } else if element.child("normAutofit").is_some() {
            Some(Autofit::Normal)
        } else if element.child("noAutofit").is_some() {
            Some(Autofit::None)
        } else {
            None
        },
        vertical: matches!(
            element.attr("vert"),
            Some("vert" | "eaVert" | "vert270" | "wordArtVert")
        ),
    }
}

fn field_kind(kind: &str) -> Option<FieldKind> {
    if kind == "slidenum" {
        Some(FieldKind::SlideNumber)
    } else if kind.starts_with("datetime") {
        Some(FieldKind::DateTime)
    } else {
        None
    }
}

fn fill_para(target: &mut ParaProps, from: &ParaProps) {
    if target.align.is_none() {
        target.align = from.align;
    }
    if target.margin_left.is_none() {
        target.margin_left = from.margin_left;
    }
    if target.indent.is_none() {
        target.indent = from.indent;
    }
    if target.line_spacing.is_none() {
        target.line_spacing = from.line_spacing;
    }
    if target.space_before.is_none() {
        target.space_before = from.space_before;
    }
    if target.space_after.is_none() {
        target.space_after = from.space_after;
    }
    if matches!(target.bullet, Bullet::Inherit) {
        target.bullet = from.bullet.clone();
    }
}

fn fill_run(target: &mut RunProps, from: &RunProps) {
    if target.bold.is_none() {
        target.bold = from.bold;
    }
    if target.italic.is_none() {
        target.italic = from.italic;
    }
    if target.underline.is_none() {
        target.underline = from.underline;
    }
    if target.size.is_none() {
        target.size = from.size;
    }
    if target.color.is_none() {
        target.color = from.color;
    }
    if target.latin.is_none() {
        target.latin = from.latin.clone();
    }
    if target.east_asian.is_none() {
        target.east_asian = from.east_asian.clone();
    }
}

/// Overlays the stated values of `top` onto `base`.
fn overlay(base: &mut ListStyle, top: &ListStyle) {
    while base.levels.len() < top.levels.len() {
        base.levels
            .push((ParaProps::default(), RunProps::default()));
    }
    for (index, (para, run)) in top.levels.iter().enumerate() {
        let (base_para, base_run) = &mut base.levels[index];
        let mut merged_para = para.clone();
        fill_para(&mut merged_para, base_para);
        *base_para = merged_para;
        let mut merged_run = run.clone();
        fill_run(&mut merged_run, base_run);
        *base_run = merged_run;
    }
}

fn luminance(rgb: RGBColor, modulate: i64, offset: i64) -> RGBColor {
    adjust_hsl(
        rgb,
        [1., 1., modulate as f64 / 100_000.],
        [0., 0., offset as f64 / 100_000.],
    )
}

/// Apply scale and offset to hue (turns), saturation and lightness, in that order.
#[must_use]
pub fn adjust_hsl(rgb: RGBColor, scale: [f64; 3], offset: [f64; 3]) -> RGBColor {
    let (r, g, b) = (
        f64::from(rgb.r) / 255.0,
        f64::from(rgb.g) / 255.0,
        f64::from(rgb.b) / 255.0,
    );
    let max = r.max(g).max(b);
    let min = r.min(g).min(b);
    let mut lightness = (max + min) / 2.0;
    let delta = max - min;
    let (hue, saturation) = if delta == 0.0 {
        (0.0, 0.0)
    } else {
        let saturation = if lightness > 0.5 {
            delta / (2.0 - max - min)
        } else {
            delta / (max + min)
        };
        let hue = if max == r {
            ((g - b) / delta).rem_euclid(6.0)
        } else if max == g {
            (b - r) / delta + 2.0
        } else {
            (r - g) / delta + 4.0
        };
        (hue / 6.0, saturation)
    };
    let hue = hue * scale[0] + offset[0];
    let saturation = (saturation * scale[1] + offset[1]).clamp(0.0, 1.0);
    lightness = (lightness * scale[2] + offset[2]).clamp(0.0, 1.0);
    let convert = |p: f64, q: f64, mut t: f64| {
        t = t.rem_euclid(1.0);
        if t < 1.0 / 6.0 {
            p + (q - p) * 6.0 * t
        } else if t < 0.5 {
            q
        } else if t < 2.0 / 3.0 {
            p + (q - p) * (2.0 / 3.0 - t) * 6.0
        } else {
            p
        }
    };
    let (r, g, b) = if saturation == 0.0 {
        (lightness, lightness, lightness)
    } else {
        let q = if lightness < 0.5 {
            lightness * (1.0 + saturation)
        } else {
            lightness + saturation - lightness * saturation
        };
        let p = 2.0 * lightness - q;
        (
            convert(p, q, hue + 1.0 / 3.0),
            convert(p, q, hue),
            convert(p, q, hue - 1.0 / 3.0),
        )
    };
    let byte = |v: f64| (v * 255.0).round().clamp(0.0, 255.0) as u8;
    RGBColor::new(byte(r), byte(g), byte(b))
}

fn parse_date(text: &str) -> Option<(u16, u16, u16, u16, u16, u16)> {
    let digits = |range: std::ops::Range<usize>| text.get(range)?.parse::<u16>().ok();
    Some((
        digits(0..4)?,
        digits(5..7)?,
        digits(8..10)?,
        digits(11..13).unwrap_or(0),
        digits(14..16).unwrap_or(0),
        digits(17..19).unwrap_or(0),
    ))
}

fn theme_from(root: &Element) -> Theme {
    let elements = root.child("themeElements");
    let scheme = elements.and_then(|e| e.child("clrScheme"));
    let color = |name: &str, default: RGBColor| {
        scheme
            .and_then(|s| s.child(name))
            .and_then(|slot| {
                slot.child("srgbClr")
                    .and_then(|c| c.attr("val"))
                    .or_else(|| slot.child("sysClr").and_then(|c| c.attr("lastClr")))
            })
            .and_then(parse_hex)
            .unwrap_or(default)
    };
    let defaults = ColorScheme::OFFICE;
    let colors = ColorScheme {
        dark1: color("dk1", defaults.dark1),
        light1: color("lt1", defaults.light1),
        dark2: color("dk2", defaults.dark2),
        light2: color("lt2", defaults.light2),
        accent: [
            color("accent1", defaults.accent[0]),
            color("accent2", defaults.accent[1]),
            color("accent3", defaults.accent[2]),
            color("accent4", defaults.accent[3]),
            color("accent5", defaults.accent[4]),
            color("accent6", defaults.accent[5]),
        ],
        hyperlink: color("hlink", defaults.hyperlink),
        followed_hyperlink: color("folHlink", defaults.followed_hyperlink),
    };
    let fonts = elements.and_then(|e| e.child("fontScheme"));
    let font = |group: &str, script: &str| {
        fonts
            .and_then(|f| f.child(group))
            .and_then(|g| g.child(script))
            .and_then(|f| f.attr("typeface"))
            .filter(|t| !t.is_empty())
            .map(str::to_owned)
    };
    Theme {
        name: root.attr("name").map(str::to_owned),
        colors,
        major_latin: font("majorFont", "latin"),
        minor_latin: font("minorFont", "latin"),
        major_east_asian: font("majorFont", "ea"),
        minor_east_asian: font("minorFont", "ea"),
    }
}

fn role_from(kind: &str) -> LayoutRole {
    match kind {
        "title" => LayoutRole::Title,
        "obj" | "tx" => LayoutRole::TitleAndContent,
        "secHead" => LayoutRole::SectionHeader,
        "twoObj" | "twoColTx" => LayoutRole::TwoContent,
        "twoTxTwoObj" => LayoutRole::Comparison,
        "titleOnly" => LayoutRole::TitleOnly,
        "blank" => LayoutRole::Blank,
        "objTx" => LayoutRole::ContentWithCaption,
        "picTx" => LayoutRole::PictureWithCaption,
        "vertTitleAndTx" | "vertTx" => LayoutRole::VerticalTitleAndText,
        _ => LayoutRole::Custom,
    }
}

fn placeholder_kind(token: &str, vertical: bool) -> PlaceholderKind {
    match (token, vertical) {
        ("title", true) => PlaceholderKind::VerticalTitle,
        ("body", true) => PlaceholderKind::VerticalBody,
        ("obj", true) => PlaceholderKind::VerticalObject,
        ("title", false) => PlaceholderKind::Title,
        ("ctrTitle", _) => PlaceholderKind::CenterTitle,
        ("subTitle", _) => PlaceholderKind::SubTitle,
        ("body", false) => PlaceholderKind::Body,
        ("chart", _) => PlaceholderKind::Chart,
        ("tbl", _) => PlaceholderKind::Table,
        ("clipArt", _) => PlaceholderKind::ClipArt,
        ("dgm", _) => PlaceholderKind::Diagram,
        ("media", _) => PlaceholderKind::Media,
        ("pic", _) => PlaceholderKind::Picture,
        ("dt", _) => PlaceholderKind::Date,
        ("ftr", _) => PlaceholderKind::Footer,
        ("sldNum", _) => PlaceholderKind::SlideNumber,
        ("hdr", _) => PlaceholderKind::Header,
        ("sldImg", _) => PlaceholderKind::SlideImage,
        _ => PlaceholderKind::Object,
    }
}

/// Parses `RRGGBB` or `AARRGGBB`, ignoring the alpha byte.
fn parse_hex(hex: &str) -> Option<RGBColor> {
    let rgb = match hex.len() {
        6 => hex,
        8 => hex.get(2..)?,
        _ => return None,
    };
    let value = u32::from_str_radix(rgb, 16).ok()?;
    Some(RGBColor::new(
        (value >> 16) as u8,
        (value >> 8) as u8,
        value as u8,
    ))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn luminance_modulation_darkens_and_lightens() {
        let blue = RGBColor::new(0x4F, 0x81, 0xBD);
        let darker = luminance(blue, 75_000, 0);
        assert!(darker.b < blue.b);
        let white = luminance(RGBColor::new(0, 0, 0), 100_000, 100_000);
        assert_eq!(white, RGBColor::new(0xFF, 0xFF, 0xFF));
    }

    #[test]
    fn dates_parse_from_iso_text() {
        assert_eq!(
            parse_date("2024-03-05T06:07:08.000"),
            Some((2024, 3, 5, 6, 7, 8))
        );
        assert_eq!(parse_date("bad"), None);
    }
}
