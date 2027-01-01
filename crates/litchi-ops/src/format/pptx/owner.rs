//! Per-slide reads shared by the eager and source-backed PPTX owners.
//!
//! The adapter deliberately keeps this layer small.  It asks the leaf for a
//! detached scene or related-part snapshot and lets the node layer retain the
//! result.  No source slide or borrowed eager slide escapes this module.

use litchi_core::{Metadata, Position};
use litchi_pptx::master_layout::SlideLayoutKind;
use litchi_pptx::presentation::{modern_comments, related};
use litchi_pptx::shape::owned::Scene;

use super::{Pptx, PptxOwner};
use crate::Result;
use crate::error::Error;
use crate::pptx;

mod picture;

type RelatedScene = (Scene, litchi_opc::PackURI);

/// Master and layout reads kept per handle: the layout counts
/// and the strict scenes of masters and layouts. A query from the root
/// visits every master and layout, and the source-backed leaf re-reads the
/// presentation part and the related part for each of them, which cost
/// about a third of a full query on a 500-slide deck. A handle's content
/// never changes (a changed source fails the handle's freshness fence, and a
/// write returns a new handle with its own cache), so the values stay valid;
/// a failed read is not kept.
#[derive(Default)]
pub(super) struct Related {
    animations: std::sync::Mutex<Option<(usize, std::sync::Arc<Vec<pptx::animations::Playback>>)>>,
    pub(super) effective: super::effective::Cache,
    pub(super) media: std::sync::Mutex<Option<Box<super::media::Recent>>>,
    layout_counts: std::sync::Mutex<Vec<(usize, usize)>>,
    masters: std::sync::Mutex<Vec<(usize, RelatedScene)>>,
    layouts: std::sync::Mutex<Vec<((usize, usize), RelatedScene)>>,
}

/// The value cached under `key` in `cache`, else `read()`'s, kept when it
/// is present.
fn cached<K: PartialEq + Copy, V: Clone>(
    cache: &std::sync::Mutex<Vec<(K, V)>>,
    key: K,
    read: impl FnOnce() -> Result<Option<V>>,
) -> Result<Option<V>> {
    if let Ok(entries) = cache.lock()
        && let Some((_, value)) = entries.iter().find(|(at, _)| *at == key)
    {
        return Ok(Some(value.clone()));
    }
    let value = read()?;
    if let (Some(value), Ok(mut entries)) = (&value, cache.lock())
        && !entries.iter().any(|(at, _)| *at == key)
    {
        entries.push((key, value.clone()));
    }
    Ok(value)
}

/// Read the original slide part before the shape scene selects compatibility
/// branches using its own set of supported drawing namespaces.
fn read_transition(xml: &[u8]) -> Result<Option<litchi_pptx::transition::Transition>> {
    if memchr::memmem::find(xml, b"transition").is_none() {
        return Ok(None);
    }
    Ok(litchi_pptx::transition::read(xml, Default::default())?)
}

pub(super) fn transition_name(transition: &litchi_pptx::transition::Transition) -> Option<String> {
    use litchi_pptx::transition::{Kind, Shape};
    Some(
        match transition.kind() {
            Kind::None => return None,
            Kind::Cut { .. } => "cut",
            Kind::Fade { .. } => "fade",
            Kind::Push(_) => "push",
            Kind::Wipe(_) => "wipe",
            Kind::Split { .. } => "split",
            Kind::Uncover(_) => "pull",
            Kind::Cover(_) => "cover",
            Kind::Dissolve => "dissolve",
            Kind::Blinds(_) => "blinds",
            Kind::Checker(_) => "checker",
            Kind::RandomBars(_) => "randomBar",
            Kind::Shape(Shape::Circle) => "circle",
            Kind::Shape(Shape::Diamond) => "diamond",
            Kind::Shape(Shape::Plus) => "plus",
            Kind::Wedge => "wedge",
            Kind::Zoom(_) => "zoom",
            Kind::Random => "random",
            Kind::Wheel(_) => "wheel",
            Kind::Newsflash => "newsflash",
            Kind::Ripple(_) => "ripple",
            Kind::Conveyor(_) => "conveyor",
            Kind::Doors(_) => "doors",
            Kind::Ferris(_) => "ferris",
            Kind::Flash => "flash",
            Kind::Flip(_) => "flip",
            Kind::FlyThrough(_) => "flythrough",
            Kind::Gallery(_) => "gallery",
            Kind::Glitter(_) => "glitter",
            Kind::Honeycomb => "honeycomb",
            Kind::Pan(_) => "pan",
            Kind::Prism(_) => "prism",
            Kind::Reveal(_) => "reveal",
            Kind::Shred(_) => "shred",
            Kind::Switch(_) => "switch",
            Kind::Vortex(_) => "vortex",
            Kind::Warp(_) => "warp",
            Kind::WheelReverse(_) => "wheelReverse",
            Kind::Window(_) => "window",
            Kind::Morph(_) => "morph",
            Kind::Preset(preset) => preset.name().unwrap_or("prstTrans"),
            Kind::Strips(_) => "strips",
            Kind::Comb(_) => "comb",
            Kind::Raw(raw) => {
                let mut reader = quick_xml::Reader::from_str(raw.xml());
                return match reader.read_event().ok()? {
                    quick_xml::events::Event::Start(tag) | quick_xml::events::Event::Empty(tag) => {
                        std::str::from_utf8(tag.local_name().as_ref())
                            .ok()
                            .map(str::to_owned)
                    },
                    _ => None,
                };
            },
            _ => return None,
        }
        .to_owned(),
    )
}

/// The values a slide node exposes from the presentation and its layout.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct SlideFacts {
    /// `p:cSld@name`, when the slide has one.
    pub(crate) name: Option<String>,
    /// The visual effect selected from the slide transition.
    pub(crate) transition: Option<litchi_pptx::transition::Transition>,
    /// `p:sld@show="0"`.
    pub(crate) hidden: bool,
    /// The layout's `p:cSld@name`, when it has one.
    pub(crate) layout: Option<String>,
    /// The layout's `p:sldLayout@type` token, when it has one.
    pub(crate) layout_type: Option<String>,
}

impl Pptx {
    /// Bracket a source-backed read with freshness and execution fences.
    /// When a source changes while the read is in flight, that typed source
    /// error wins over the read's own result.
    pub(super) fn finish<T>(&self, read: impl FnOnce() -> Result<T>) -> Result<T> {
        self.check_owner()?;
        let result = read();
        self.check_owner()?;
        result
    }
}

impl Pptx {
    /// Acquire a slide from the effective native revision, including Parts
    /// restored by inverse replay after reopening.
    pub(super) fn revised_slide(&self, position: usize) -> Result<Option<pptx::source::Slide>> {
        let Some(revision) = &self.0.revision else {
            return Ok(None);
        };
        let presentation = revision.presentation()?;
        if position >= presentation.slide_count()? {
            return Ok(None);
        }
        Ok(Some(presentation.slide(position)?))
    }

    pub(super) fn animation_effects(
        &self,
        position: usize,
    ) -> Result<std::sync::Arc<Vec<pptx::animations::Playback>>> {
        self.finish(|| {
            if let Ok(cache) = self.0.related.animations.lock()
                && let Some((index, effects)) = &*cache
                && *index == position
            {
                return Ok(effects.clone());
            }
            let sequence = if let Some(slide) = self.revised_slide(position)? {
                slide.animations()?
            } else {
                let parse = |xml: &[u8]| {
                    if memchr::memmem::find(xml, b"timing").is_none() {
                        Ok(pptx::animations::Sequence::new())
                    } else {
                        pptx::animations::Sequence::parse_slide_xml(
                            xml,
                            pptx::animations::Limits::from_source(self.0.ooxml_limits),
                        )
                    }
                };
                match &self.0.owner {
                    PptxOwner::Source(presentation) => {
                        let slide = presentation.slide(position).ok_or_else(|| {
                            Error::new(crate::Code::PathNotFound, "animation slide is missing")
                        })?;
                        let part = presentation
                            .source_backed_package()
                            .part(related::raw::slide_part_uri(&slide))?
                            .data()?;
                        parse(part.as_bytes())?
                    },
                    PptxOwner::Eager(package) => {
                        let part =
                            super::eager_slide_part(self, package, position)?.ok_or_else(|| {
                                Error::new(crate::Code::PathNotFound, "animation slide is missing")
                            })?;
                        parse(part.part.blob())?
                    },
                }
            };
            let effects = std::sync::Arc::new(sequence.into_playback());
            if let Ok(mut cache) = self.0.related.animations.lock() {
                *cache = Some((position, effects.clone()));
            }
            Ok(effects)
        })
    }

    pub(super) fn section_items(&self) -> Result<Vec<super::node::Item>> {
        use pptx::presentation_properties::metadata::sections::{Limits, List};
        self.finish(|| {
            let list = if let Some(revision) = &self.0.revision {
                revision.presentation()?.sections()?
            } else {
                let limits = Limits::from_source_limits(self.0.ooxml_limits);
                match &self.0.owner {
                    PptxOwner::Source(pres) => List::from_xml(
                        pres.source_backed_package()
                            .main_document_part()?
                            .data()?
                            .as_bytes(),
                        limits,
                    )?,
                    PptxOwner::Eager(package) => {
                        List::from_xml(package.opc()?.main_document_part()?.blob(), limits)?
                    },
                }
            };
            Ok(list
                .sections()
                .iter()
                .enumerate()
                .map(|(i, s)| {
                    super::node::Item::Section(Box::new(super::node::SectionItem {
                        index: i as u32,
                        name: s.name.clone(),
                        id: s.id.clone(),
                        count: s.slide_ids.len(),
                    }))
                })
                .collect())
        })
    }

    /// The number of slides in the validated presentation catalog.
    pub(super) fn slides_in_catalog(&self) -> Result<usize> {
        self.slide_count()
    }

    // Inspect only slide relationships. Neither the notes XML nor its
    // dependencies are needed to report a page omitted from the dump.
    pub(super) fn slide_relationships(
        &self,
        position: usize,
    ) -> Option<&litchi_opc::Relationships> {
        match &self.0.owner {
            PptxOwner::Eager(package) => Some(
                super::eager_slide_part(self, package, position)
                    .ok()??
                    .part
                    .rels(),
            ),
            PptxOwner::Source(presentation) => {
                let index = match &self.0.revision {
                    Some(revision) => revision
                        .source_position(Position::new(position))
                        .ok()?
                        .get(),
                    None => position,
                };
                let slide = presentation.slide(index)?;
                let package = presentation.source_backed_package();
                Some(
                    package
                        .part(related::raw::slide_part_uri(&slide))
                        .ok()?
                        .rels(),
                )
            },
        }
    }

    #[cfg(feature = "markdown")]
    pub(crate) fn markdown_images(
        &self,
        position: usize,
        book: &mut crate::markdown::workbook::Book<'_>,
    ) -> Result<()> {
        use crate::markdown::workbook::Parts;
        use litchi_opc::constants::relationship_type::{IMAGE, STRICT_IMAGE};

        let Some((parts, rels, source)) = (|| match &self.0.owner {
            PptxOwner::Eager(package) => {
                let slide = super::eager_slide_part(self, package, position).ok()??;
                Some((Parts::Eager(slide.opc), slide.part.rels(), None))
            },
            PptxOwner::Source(presentation) => {
                let index = match &self.0.revision {
                    Some(revision) => revision
                        .source_position(Position::new(position))
                        .ok()?
                        .get(),
                    None => position,
                };
                let slide = presentation.slide(index)?;
                let package = presentation.source_backed_package();
                let part = package.part(related::raw::slide_part_uri(&slide)).ok()?;
                Some((Parts::Source(package), part.rels(), Some(part)))
            },
        })() else {
            return Ok(());
        };
        if !rels
            .iter()
            .any(|r| matches!(r.reltype(), IMAGE | STRICT_IMAGE))
        {
            return Ok(());
        }
        let Ok(Some(scene)) = self.slide_scene(position) else {
            return Ok(());
        };
        for shape in scene.views() {
            let chart = matches!(shape, litchi_pptx::shape::Shape::Chart(_));
            if !chart && !matches!(shape, litchi_pptx::shape::Shape::Picture(_)) {
                continue;
            }
            let id = (|| {
                let payload = litchi_pptx::shape::raw::payload(shape).ok()??;
                let id = payload.relationship_id().ok()?;
                if !chart {
                    return Some(id.into_owned());
                }
                // Office stores a picture beside a waterfall, treemap or
                // similar chart.
                let find = |xml: &[u8]| {
                    litchi_drawingml::chart::chartex::frame::preview(xml, &id)
                        .map(|p| p.relationship)
                };
                match &source {
                    Some(part) => find(part.data().ok()?.as_bytes()),
                    None => {
                        let PptxOwner::Eager(package) = &self.0.owner else {
                            return None;
                        };
                        let slide = super::eager_slide_part(self, package, position).ok()??;
                        find(slide.part.blob())
                    },
                }
            })();
            if chart && id.is_none() {
                continue;
            }
            let part = (|| {
                let id = id?;
                let rel = rels.get(&id)?;
                if rel.is_external() || !matches!(rel.reltype(), IMAGE | STRICT_IMAGE) {
                    return None;
                }
                Some((parts, rel.target_partname().ok()?))
            })();
            let alt = shape.common().description().ok().flatten();
            book.opc_picture(part, alt.as_deref().unwrap_or_default())?;
        }
        Ok(())
    }

    /// The detached shape scene of the selected slide, or `None` past the
    /// catalog end. Source parser and scene reservations remain governed by
    /// the native source/execution limits; the facade snapshot ceiling is
    /// reserved for the retained native patch wire proof.
    pub(super) fn slide_scene(&self, position: usize) -> Result<Option<Scene>> {
        self.finish(|| {
            if let Some(revision) = &self.0.revision {
                return self.finish(|| {
                    let presentation = revision.presentation()?;
                    if position >= presentation.slide_count()? {
                        return Ok(None);
                    }
                    strict_scene(presentation.slide(position)?.scene()?).map(Some)
                });
            }
            match &self.0.owner {
                PptxOwner::Source(presentation) => {
                    self.check_owner()?;
                    let Some(slide) = presentation.slide(position) else {
                        return Ok(None);
                    };
                    strict_scene(slide.scene()?).map(Some)
                },
                PptxOwner::Eager(package) => {
                    let Some(part) = super::eager_slide_part(self, package, position)? else {
                        return Ok(None);
                    };
                    let payload = part.payload.clone();
                    // A cached scene was read from this very payload, so the
                    // part is read as a slide only on a miss.
                    if let Some(scene) = payload.as_ref().and_then(|key| self.0.scenes.get(key)) {
                        return Ok(Some(scene));
                    }
                    let scene = strict_scene(part.slide()?.scene()?)?;
                    if let Some(payload) = payload {
                        self.0.scenes.insert(payload, scene.clone());
                    }
                    Ok(Some(scene))
                },
            }
        })
    }

    /// All slide text for one selected slide, or `None` past the catalog end.
    pub(super) fn slide_text(&self, position: usize) -> Result<Option<String>> {
        Ok(self.slide(position)?.map(|slide| slide.into_parts().text))
    }

    /// The number of slide masters in the owner catalog.
    pub(super) fn masters_in_catalog(&self) -> Result<usize> {
        self.finish(|| {
            if let Some(&count) = self.0.masters.get() {
                return Ok(count);
            }
            let count = match &self.0.owner {
                PptxOwner::Source(presentation) => {
                    self.check_owner()?;
                    presentation.masters()?.len()
                },
                PptxOwner::Eager(package) => package.presentation()?.slide_masters()?.len(),
            };
            Ok(*self.0.masters.get_or_init(|| count))
        })
    }

    /// The number of layouts owned by one slide master.
    pub(super) fn layouts_in_catalog(&self, master: usize) -> Result<usize> {
        self.finish(|| {
            cached(&self.0.related.layout_counts, master, || {
                self.read_layouts_in_catalog(master).map(Some)
            })
            .map(Option::unwrap_or_default)
        })
    }

    fn read_layouts_in_catalog(&self, master: usize) -> Result<usize> {
        self.finish(|| match &self.0.owner {
            PptxOwner::Source(presentation) => {
                self.check_owner()?;
                Ok(presentation
                    .layouts(Position::new(master))?
                    .map_or(0, |layouts| layouts.len()))
            },
            PptxOwner::Eager(package) => {
                let presentation = package.presentation()?;
                let Some(master) = presentation.slide_masters()?.into_iter().nth(master) else {
                    return Ok(0);
                };
                Ok(master.layouts()?.len())
            },
        })
    }

    /// The detached shape scene of one slide master.
    pub(super) fn master_scene(&self, position: usize) -> Result<Option<Scene>> {
        self.finish(|| {
            cached(&self.0.related.masters, position, || {
                self.read_master_scene(position)
            })
            .map(|entry| entry.map(|(scene, _)| scene))
        })
    }

    fn read_master_scene(&self, position: usize) -> Result<Option<RelatedScene>> {
        self.finish(|| match &self.0.owner {
            PptxOwner::Source(presentation) => {
                self.check_owner()?;
                let Some(master) = presentation.master(Position::new(position))? else {
                    return Ok(None);
                };
                Ok(Some((
                    strict_scene(master.scene().clone())?,
                    related::raw::part_uri(&master).clone(),
                )))
            },
            PptxOwner::Eager(package) => {
                let presentation = package.presentation()?;
                let Some(master) = presentation.slide_masters()?.into_iter().nth(position) else {
                    return Ok(None);
                };
                Ok(Some((
                    strict_scene(master.scene()?)?,
                    master.part().part().partname().clone(),
                )))
            },
        })
    }

    /// The name and preservation switch of one slide master.
    pub(super) fn master_facts(&self, position: usize) -> Result<Option<super::node::MasterFacts>> {
        self.finish(|| match &self.0.owner {
            PptxOwner::Source(presentation) => {
                self.check_owner()?;
                let Some(master) = presentation.master(Position::new(position))? else {
                    return Ok(None);
                };
                Ok(Some(super::node::MasterFacts {
                    name: master.name().map(str::to_owned),
                    preserved: master.is_preserved(),
                    flags: pptx::authoring::HeaderFooter::from_master_xml(related::raw::data(
                        &master,
                    ))?,
                }))
            },
            PptxOwner::Eager(package) => {
                let presentation = package.presentation()?;
                let Some(master) = presentation.slide_masters()?.into_iter().nth(position) else {
                    return Ok(None);
                };
                Ok(Some(super::node::MasterFacts {
                    name: master.part().authored_name()?,
                    preserved: master.is_preserved()?,
                    flags: pptx::authoring::HeaderFooter::from_master_xml(
                        master.part().part().blob(),
                    )?,
                }))
            },
        })
    }

    /// The detached shape scene of one layout owned by one master.
    pub(super) fn layout_scene(
        &self,
        master_position: usize,
        layout_position: usize,
    ) -> Result<Option<Scene>> {
        self.finish(|| {
            cached(
                &self.0.related.layouts,
                (master_position, layout_position),
                || self.read_layout_scene(master_position, layout_position),
            )
            .map(|entry| entry.map(|(scene, _)| scene))
        })
    }

    fn read_layout_scene(
        &self,
        master_position: usize,
        layout_position: usize,
    ) -> Result<Option<RelatedScene>> {
        self.finish(|| match &self.0.owner {
            PptxOwner::Source(presentation) => {
                self.check_owner()?;
                let Some(layout) = presentation.layout(
                    Position::new(master_position),
                    Position::new(layout_position),
                )?
                else {
                    return Ok(None);
                };
                Ok(Some((
                    strict_scene(layout.scene().clone())?,
                    related::raw::part_uri(&layout).clone(),
                )))
            },
            PptxOwner::Eager(package) => {
                let presentation = package.presentation()?;
                let Some(master) = presentation
                    .slide_masters()?
                    .into_iter()
                    .nth(master_position)
                else {
                    return Ok(None);
                };
                let Some(layout) = master.layouts()?.into_iter().nth(layout_position) else {
                    return Ok(None);
                };
                Ok(Some((
                    strict_scene(layout.scene()?)?,
                    layout.part().part().partname().clone(),
                )))
            },
        })
    }

    /// The authored name and typed kind of one layout.
    pub(super) fn layout_facts(
        &self,
        master_position: usize,
        layout_position: usize,
    ) -> Result<Option<super::node::LayoutFacts>> {
        self.finish(|| match &self.0.owner {
            PptxOwner::Source(presentation) => {
                self.check_owner()?;
                let Some(layout) = presentation.layout(
                    Position::new(master_position),
                    Position::new(layout_position),
                )?
                else {
                    return Ok(None);
                };
                Ok(Some(super::node::LayoutFacts {
                    name: layout.name().map(str::to_owned),
                    kind: layout.kind(),
                    flags: pptx::authoring::HeaderFooter::from_master_xml(related::raw::data(
                        &layout,
                    ))?,
                }))
            },
            PptxOwner::Eager(package) => {
                let presentation = package.presentation()?;
                let Some(master) = presentation
                    .slide_masters()?
                    .into_iter()
                    .nth(master_position)
                else {
                    return Ok(None);
                };
                let Some(layout) = master.layouts()?.into_iter().nth(layout_position) else {
                    return Ok(None);
                };
                let kind = layout
                    .kind()?
                    .map(|token| {
                        SlideLayoutKind::from_token(&token).ok_or_else(|| {
                            Error::from(pptx::Error::Invalid(
                                "slide layout has an unsupported type token".into(),
                            ))
                        })
                    })
                    .transpose()?;
                Ok(Some(super::node::LayoutFacts {
                    name: layout.part().authored_name()?,
                    flags: pptx::authoring::HeaderFooter::from_master_xml(
                        layout.part().part().blob(),
                    )?,
                    kind,
                }))
            },
        })
    }

    /// The detached semantic facts needed by a slide node.
    pub(super) fn slide_facts(&self, position: usize) -> Result<Option<SlideFacts>> {
        self.finish(|| match &self.0.owner {
            PptxOwner::Source(presentation) => {
                self.check_owner()?;
                if self.0.revision.is_some() {
                    let Some(slide) = self.revised_slide(position)? else {
                        return Ok(None);
                    };
                    let transition = slide.transition()?;
                    let name = slide.authored_name()?;
                    let hidden = slide.is_hidden()?;
                    let (layout, layout_type) = match slide.layout()? {
                        Some(layout) => (
                            layout.name().map(str::to_owned),
                            layout.kind().map(|kind| kind.as_str().to_owned()),
                        ),
                        None => (None, None),
                    };
                    return Ok(Some(SlideFacts {
                        transition,
                        name,
                        hidden,
                        layout,
                        layout_type,
                    }));
                }
                let Some(slide) = presentation.slide(position) else {
                    return Ok(None);
                };
                let part = presentation
                    .source_backed_package()
                    .part(related::raw::slide_part_uri(&slide))?
                    .data()?;
                let transition = read_transition(part.as_bytes())?;
                let name = slide.authored_name()?;
                let hidden = slide.is_hidden()?;
                let (layout, layout_type) = match slide.layout()? {
                    Some(layout) => (
                        layout.name().map(str::to_owned),
                        layout.kind().map(|kind| kind.as_str().to_owned()),
                    ),
                    None => (None, None),
                };
                Ok(Some(SlideFacts {
                    transition,
                    name,
                    hidden,
                    layout,
                    layout_type,
                }))
            },
            PptxOwner::Eager(package) => {
                let Some(slide) = super::eager_slide(self, package, position)? else {
                    return Ok(None);
                };
                let transition = read_transition(slide.part().part().blob())?;
                let name = slide.part().authored_name()?;
                let hidden = slide.is_hidden()?;
                let (layout, layout_type) = match slide.layout()? {
                    Some(layout) => (layout.part().authored_name()?, layout.kind()?),
                    None => (None, None),
                };
                Ok(Some(SlideFacts {
                    transition,
                    name,
                    hidden,
                    layout,
                    layout_type,
                }))
            },
        })
    }

    /// The speaker-notes text of the selected slide, when the notes part has
    /// a primary text body.
    pub(super) fn slide_notes(&self, position: usize) -> Result<Option<String>> {
        self.finish(|| match &self.0.owner {
            PptxOwner::Source(presentation) => {
                self.check_owner()?;
                if self.0.revision.is_some() {
                    let Some(slide) = self.revised_slide(position)? else {
                        return Ok(None);
                    };
                    return Ok(slide
                        .notes()?
                        .and_then(|notes| notes.text().map(str::to_owned)));
                }
                let Some(slide) = presentation.slide(position) else {
                    return Ok(None);
                };
                Ok(slide
                    .notes()?
                    .and_then(|notes| notes.text().map(str::to_owned)))
            },
            PptxOwner::Eager(package) => {
                let Some(slide) = super::eager_slide(self, package, position)? else {
                    return Ok(None);
                };
                Ok(slide
                    .notes()?
                    .and_then(|notes| notes.text().map(str::to_owned)))
            },
        })
    }

    /// The notes page of the selected slide as the navigator sees it:
    /// its shape scene, and whether it has notes text, which
    /// [`Self::slide_notes`] requires before `/slide[N]/notes` resolves —
    /// read once.
    pub(super) fn slide_notes_view(&self, position: usize) -> Result<Option<(bool, Scene)>> {
        let view = |notes: Option<related::Notes>| {
            notes.map(|notes| (notes.text().is_some(), notes.scene().clone()))
        };
        self.finish(|| match &self.0.owner {
            PptxOwner::Source(presentation) => {
                self.check_owner()?;
                if self.0.revision.is_some() {
                    let Some(slide) = self.revised_slide(position)? else {
                        return Ok(None);
                    };
                    return Ok(view(slide.notes()?));
                }
                let Some(slide) = presentation.slide(position) else {
                    return Ok(None);
                };
                Ok(view(slide.notes()?))
            },
            PptxOwner::Eager(package) => {
                let Some(slide) = super::eager_slide(self, package, position)? else {
                    return Ok(None);
                };
                Ok(view(slide.notes()?))
            },
        })
    }

    /// The shape scene of the selected slide's notes page, when it has one
    /// (find reads its shapes' text bodies).
    pub(super) fn slide_notes_scene(&self, position: usize) -> Result<Option<Scene>> {
        self.finish(|| match &self.0.owner {
            PptxOwner::Source(presentation) => {
                self.check_owner()?;
                if self.0.revision.is_some() {
                    let Some(slide) = self.revised_slide(position)? else {
                        return Ok(None);
                    };
                    return Ok(slide.notes()?.map(|notes| notes.scene().clone()));
                }
                let Some(slide) = presentation.slide(position) else {
                    return Ok(None);
                };
                Ok(slide.notes()?.map(|notes| notes.scene().clone()))
            },
            PptxOwner::Eager(package) => {
                let Some(slide) = super::eager_slide(self, package, position)? else {
                    return Ok(None);
                };
                Ok(slide.notes()?.map(|notes| notes.scene().clone()))
            },
        })
    }

    /// The chart-space XML a slide relates through `relationship_id` (a
    /// chart frame's payload), or `None` when the slide has no such chart.
    /// Only that chart part is read.
    pub(super) fn slide_chart_xml(
        &self,
        position: usize,
        relationship_id: &str,
    ) -> Result<Option<Vec<u8>>> {
        self.finish(|| {
            if self.0.revision.is_some() {
                return self
                    .revised_slide(position)?
                    .map(|slide| slide.chart_xml(relationship_id))
                    .transpose()
                    .map(Option::flatten)
                    .map_err(Error::from);
            }
            match &self.0.owner {
                PptxOwner::Source(presentation) => {
                    self.check_owner()?;
                    let Some(slide) = presentation.slide(position) else {
                        return Ok(None);
                    };
                    Ok(slide.chart_xml(relationship_id)?)
                },
                PptxOwner::Eager(package) => {
                    let Some(slide) = super::eager_slide(self, package, position)? else {
                        return Ok(None);
                    };
                    Ok(slide.chart_xml(relationship_id)?.map(<[u8]>::to_vec))
                },
            }
        })
    }

    /// The data-model XML a slide relates through `relationship_id` (a
    /// SmartArt frame's `r:dm`), or `None` when the slide has no such
    /// diagram. Only that data part is read.
    pub(super) fn slide_diagram_xml(
        &self,
        position: usize,
        relationship_id: &str,
    ) -> Result<Option<Vec<u8>>> {
        self.finish(|| {
            if self.0.revision.is_some() {
                return self
                    .revised_slide(position)?
                    .map(|slide| slide.diagram_xml(relationship_id))
                    .transpose()
                    .map(Option::flatten)
                    .map_err(Error::from);
            }
            match &self.0.owner {
                PptxOwner::Source(presentation) => {
                    self.check_owner()?;
                    let Some(slide) = presentation.slide(position) else {
                        return Ok(None);
                    };
                    Ok(slide.diagram_xml(relationship_id)?)
                },
                PptxOwner::Eager(package) => {
                    let Some(slide) = super::eager_slide(self, package, position)? else {
                        return Ok(None);
                    };
                    Ok(slide.diagram_xml(relationship_id)?.map(<[u8]>::to_vec))
                },
            }
        })
    }

    /// The detached legacy-comments snapshot of the selected slide.
    pub(super) fn slide_comments(&self, position: usize) -> Result<Option<related::Comments>> {
        self.finish(|| match &self.0.owner {
            PptxOwner::Source(presentation) => {
                self.check_owner()?;
                if self.0.revision.is_some() {
                    return self
                        .revised_slide(position)?
                        .map(|slide| slide.comments())
                        .transpose()
                        .map(Option::flatten)
                        .map_err(Error::from);
                }
                let Some(slide) = presentation.slide(position) else {
                    return Ok(None);
                };
                Ok(slide.comments()?)
            },
            PptxOwner::Eager(package) => {
                let Some(slide) = super::eager_slide(self, package, position)? else {
                    return Ok(None);
                };
                Ok(slide.comment_snapshot()?)
            },
        })
    }

    /// The detached modern-comments snapshot of the selected slide.
    pub(super) fn slide_modern_comments(
        &self,
        position: usize,
    ) -> Result<Option<modern_comments::List>> {
        self.finish(|| match &self.0.owner {
            PptxOwner::Source(presentation) => {
                self.check_owner()?;
                if self.0.revision.is_some() {
                    return self
                        .revised_slide(position)?
                        .map(|slide| slide.modern_comments())
                        .transpose()
                        .map(Option::flatten)
                        .map_err(Error::from);
                }
                let Some(slide) = presentation.slide(position) else {
                    return Ok(None);
                };
                Ok(slide.modern_comments()?)
            },
            PptxOwner::Eager(package) => {
                let Some(slide) = super::eager_slide(self, package, position)? else {
                    return Ok(None);
                };
                Ok(slide.modern_comments()?)
            },
        })
    }

    /// Borrow the cached core-properties metadata after enforcing the source
    /// freshness fence.
    pub(super) fn cached_metadata(&self) -> Result<Option<&Metadata>> {
        self.finish(|| {
            self.check_owner()?;
            if self.0.metadata.get().is_none() {
                let presentation = match &self.0.owner {
                    PptxOwner::Source(presentation) => presentation,
                    PptxOwner::Eager(package) => {
                        // An edit can take over a file whose properties
                        // nobody has read yet.
                        let metadata = Self::package_metadata(package.opc()?)?;
                        let metadata = self.0.metadata.get_or_init(|| metadata);
                        return Ok(metadata.as_ref());
                    },
                };
                let metadata = presentation
                    .properties_with_tolerance(&mut pptx::ToleranceReport::default())?
                    .unwrap_or_default();
                let mut metadata = metadata;
                if let Some(app) = self.application() {
                    app.project_into(&mut metadata);
                }
                let metadata = Some(metadata).filter(Metadata::has_data);
                let _ = self.0.metadata.set(metadata);
            }
            Ok(self.0.metadata.get().and_then(Option::as_ref))
        })
    }
}

/// The scene of a slide, master or layout, refused when its shape XML
/// needed a repair. A graphic frame of an unmodeled kind (such as a
/// `com:legacyDrawing` compatibility frame), an `mc:AlternateContent` shape
/// or an unknown shape element stays in the scene as an opaque shape: it
/// has no node of its own, the views pass over it as they pass over the
/// other graphic frames they do not describe, and edits elsewhere on the
/// slide keep its XML.
fn strict_scene(scene: Scene) -> Result<Scene> {
    if !scene.tolerance_report().is_clean() {
        Err(Error::from(pptx::Error::Invalid(
            "slide scene requires strict shape XML".into(),
        )))
    } else {
        Ok(scene)
    }
}

impl super::node::Node<'_> {
    /// The value that restores a slide's transition, and whether it keeps
    /// every detail. `None` means the slide has no visual effect.
    pub(crate) fn replay_transition(&self) -> Result<Option<(Option<String>, bool)>> {
        let super::node::Item::Slide(slide) = self.item() else {
            return Ok(None);
        };
        let Some(transition) = slide.facts(self.file())?.transition.as_ref() else {
            return Ok(None);
        };
        let Some(name) = transition_name(transition) else {
            return Ok((transition.preserved_len() != 0).then_some((None, false)));
        };
        use super::write::transition;
        Ok(Some(match transition::shorthand(transition) {
            Some(text) => (Some(text), transition.preserved_len() == 0),
            None => (transition::parse(&name).is_ok().then_some(name), false),
        }))
    }

    pub(crate) fn has_notes_page(&self) -> bool {
        use litchi_opc::constants::relationship_type::{NOTES_SLIDE, STRICT_NOTES_SLIDE};
        self.slide()
            .and_then(|index| self.file().slide_relationships(index))
            .is_some_and(|rels| {
                rels.iter()
                    .any(|r| matches!(r.reltype(), NOTES_SLIDE | STRICT_NOTES_SLIDE))
            })
    }
}
