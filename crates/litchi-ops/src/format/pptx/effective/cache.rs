//! Text inheritance across the immutable OPC graph. Each edge has a fixed
//! type and depth, even if a broken package points back to its own part.

use super::super::{Pptx, PptxOwner, eager_slide_part, node::TreeItem};
use super::Map;
use litchi_core::Position;
use litchi_drawingml::theme::{Theme, codec};
use litchi_ooxml_common::properties::app;
use litchi_opc::{
    PackURI, Relationships,
    constants::{content_type as ct, relationship_type as rt},
};
use litchi_pptx::{opened::TextStyles, presentation, shape::owned};
use std::sync::{Arc, Mutex, OnceLock};

#[derive(Default)]
pub(in crate::format::pptx) struct Cache {
    parts: OnceLock<Box<Mutex<Parts>>>,
    app: OnceLock<Option<Box<app::Props>>>,
    root: OnceLock<Option<PackURI>>,
    named: OnceLock<Option<Arc<Named>>>,
}

type Named = (Theme, Option<String>);
type Parent = (PackURI, Arc<TextStyles>, Option<PackURI>);

#[derive(Default)]
struct Parts {
    defaults: Option<TextStyles>,
    slides: Vec<Option<(Option<PackURI>, Option<Map>)>>,
    layouts: Vec<Parent>,
    masters: Vec<Parent>,
    themes: Vec<(PackURI, Option<Arc<Named>>)>,
}

fn target(rels: &Relationships, relation: &str) -> Option<PackURI> {
    const STRICT: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
    let kind = relation.rsplit('/').next()?;
    rels.iter()
        .find(|r| {
            !r.is_external()
                && (r.reltype() == relation || r.reltype().strip_prefix(STRICT) == Some(kind))
        })?
        .target_partname()
        .ok()
}

impl Pptx {
    fn layout_uri(&self, slide: u32) -> Option<PackURI> {
        let position = slide as usize;
        let rels = match &self.0.owner {
            PptxOwner::Source(p) => {
                let index = match &self.0.revision {
                    Some(r) => r.source_position(Position::new(position)).ok()?.get(),
                    None => position,
                };
                let slide = p.slide(index)?;
                p.source_backed_package()
                    .part(presentation::related::raw::slide_part_uri(&slide))
                    .ok()?
                    .rels()
            },
            PptxOwner::Eager(p) => eager_slide_part(self, p, position).ok()??.part.rels(),
        };
        target(rels, rt::SLIDE_LAYOUT)
    }

    fn root_theme_uri(&self) -> Option<&PackURI> {
        self.0
            .related
            .effective
            .root
            .get_or_init(|| match &self.0.owner {
                PptxOwner::Source(p) => p.presentation_theme_uri().ok()?,
                PptxOwner::Eager(p) => {
                    litchi_pptx::shape::theme::presentation_theme(p.opc().ok()?).ok()?
                },
            })
            .as_ref()
    }

    fn defaults(&self) -> Option<TextStyles> {
        let xml = match &self.0.owner {
            PptxOwner::Source(p) => presentation::raw::data(p),
            PptxOwner::Eager(p) => p.opc().ok()?.main_document_part().ok()?.blob(),
        };
        TextStyles::read(xml).ok()
    }

    fn read_style_part(
        &self,
        uri: &PackURI,
        content_type: &str,
        read: &mut dyn FnMut(&[u8], &Relationships),
    ) {
        match &self.0.owner {
            PptxOwner::Source(p) => {
                if let Ok(part) = p.source_backed_package().part(uri)
                    && part.content_type() == content_type
                    && let Ok(data) = part.data()
                {
                    read(data.as_bytes(), part.rels());
                }
            },
            PptxOwner::Eager(p) => {
                if let Ok(opc) = p.opc()
                    && let Some(meta) = opc.part_metadata(uri)
                    && meta.content_type() == content_type
                    && let Ok(part) = opc.get_part(uri)
                {
                    read(part.blob(), part.rels());
                }
            },
        }
    }

    pub(in crate::format::pptx) fn application(&self) -> Option<&app::Props> {
        self.0
            .related
            .effective
            .app
            .get_or_init(|| match &self.0.owner {
                PptxOwner::Source(p) => app::read_source_backed(p.source_backed_package())
                    .ok()?
                    .map(Box::new),
                PptxOwner::Eager(p) => p.app_props().ok()?.map(Box::new),
            })
            .as_deref()
    }

    pub(in crate::format::pptx) fn named_theme(&self) -> Option<&Named> {
        self.0
            .related
            .effective
            .named
            .get_or_init(|| {
                let mut parts = self
                    .0
                    .related
                    .effective
                    .parts
                    .get_or_init(Default::default)
                    .lock()
                    .ok()?;
                parts.theme(self, self.root_theme_uri()?)
            })
            .as_deref()
    }
}

fn parent(
    file: &Pptx,
    entries: &mut Vec<Parent>,
    uri: &PackURI,
    kind: &str,
    relation: &str,
) -> (Arc<TextStyles>, Option<PackURI>) {
    if let Some((_, style, next)) = entries.iter().find(|entry| &entry.0 == uri) {
        return (Arc::clone(style), next.clone());
    }
    let mut value = None;
    file.read_style_part(uri, kind, &mut |xml, rels| {
        value = Some((
            Arc::new(TextStyles::read(xml).unwrap_or_default()),
            target(rels, relation),
        ));
    });
    let (style, next) = value.unwrap_or_default();
    entries.push((uri.clone(), Arc::clone(&style), next.clone()));
    (style, next)
}

impl Parts {
    fn theme(&mut self, file: &Pptx, uri: &PackURI) -> Option<Arc<Named>> {
        if let Some((_, theme)) = self.themes.iter().find(|entry| &entry.0 == uri) {
            return theme.clone();
        }
        let mut theme = None;
        file.read_style_part(uri, ct::OFC_THEME, &mut |xml, _| {
            theme = codec::read_document_with_format_scheme(xml, codec::Limits::DEFAULT)
                .ok()
                .map(Arc::new);
        });
        self.themes.push((uri.clone(), theme.clone()));
        theme
    }
}

pub(super) struct Context<'a> {
    pub defaults: &'a TextStyles,
    pub layout: Arc<TextStyles>,
    pub master: Arc<TextStyles>,
    pub colors: Option<Map>,
    pub theme: Option<Arc<Named>>,
}

pub(super) fn with_styles(file: &Pptx, tree: &TreeItem, read: &mut dyn FnMut(Context<'_>)) {
    let Some(slide) = tree.container.slide() else {
        return;
    };
    let Ok(mut parts) = file
        .0
        .related
        .effective
        .parts
        .get_or_init(Default::default)
        .lock()
    else {
        return;
    };
    let position = slide as usize;
    if parts.slides.len() <= position {
        parts.slides.resize_with(position + 1, || None);
    }
    let (layout_uri, map) = parts.slides[position]
        .get_or_insert_with(|| {
            let scene = tree.handle.scene();
            let xml = owned::raw::xml(&scene);
            let map = if memchr::memmem::find(xml, b"overrideClrMapping").is_some() {
                TextStyles::read(xml).ok().and_then(|s| s.colors)
            } else {
                None
            };
            (file.layout_uri(slide), map)
        })
        .clone();
    let (layout, master_uri) = layout_uri
        .map(|uri| {
            parent(
                file,
                &mut parts.layouts,
                &uri,
                ct::PML_SLIDE_LAYOUT,
                rt::SLIDE_MASTER,
            )
        })
        .unwrap_or_default();
    let (master, theme_uri) = master_uri
        .map(|uri| {
            parent(
                file,
                &mut parts.masters,
                &uri,
                ct::PML_SLIDE_MASTER,
                rt::THEME,
            )
        })
        .unwrap_or_default();
    let colors = map.or(layout.colors).or(master.colors);
    let theme = theme_uri
        .as_ref()
        .or_else(|| file.root_theme_uri())
        .and_then(|uri| parts.theme(file, uri));
    let defaults = parts
        .defaults
        .get_or_insert_with(|| file.defaults().unwrap_or_default());
    read(Context {
        layout,
        master,
        defaults,
        colors,
        theme,
    })
}
