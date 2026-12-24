//! Text inheritance across the immutable OPC graph. Each edge has a fixed
//! type and depth, even if a broken package points back to its own part.

use super::super::{Pptx, PptxOwner, eager_slide_part, node::TreeItem};
use super::Map;
use litchi_core::Position;
use litchi_drawingml::theme::{FontSet, Override, Palette, Theme, codec};
use litchi_ooxml_common::properties::app;
use litchi_opc::{
    PackURI, Relationships,
    constants::{content_type as ct, relationship_type as rt},
};
use litchi_pptx::{
    opened::{TableTextStyles, TextStyle, TextStyles},
    presentation,
    shape::owned,
};
use std::sync::{Arc, Mutex, OnceLock};

#[derive(Default)]
pub(in crate::format::pptx) struct Cache {
    parts: OnceLock<Box<Mutex<Parts>>>,
    app: OnceLock<Option<Box<app::Props>>>,
    root: OnceLock<Option<PackURI>>,
    named: OnceLock<Option<Arc<Named>>>,
}

// The existing root keys require a fully validated theme. The effective
// text view can also use individual slots of a producer's partial theme.
type Named = (Theme, Option<String>, bool);
type Cell = Option<(u32, u32)>;
struct Local {
    key: (u32, Position, Cell),
    style: TextStyle,
}
#[derive(Clone, Default)]
struct Links {
    parent: Option<PackURI>,
    override_uri: Option<PackURI>,
}
impl Links {
    fn read(rels: &Relationships, relation: &str) -> Self {
        Self {
            parent: target(rels, relation),
            override_uri: target(rels, rt::THEME_OVERRIDE),
        }
    }
}
type Parent = (PackURI, Arc<TextStyles>, Links);

#[derive(Default)]
struct Parts {
    defaults: Option<TextStyles>,
    slides: Vec<Option<(Links, Option<Map>)>>,
    local: Option<Local>,
    table: Option<Table>,
    catalog: Option<Arc<TableTextStyles>>,
    overrides: Vec<(PackURI, Option<Arc<Override>>)>,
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
    fn slide_links(&self, slide: u32) -> Option<Links> {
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
        Some(Links::read(rels, rt::SLIDE_LAYOUT))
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
) -> (Arc<TextStyles>, Links) {
    if let Some((_, style, next)) = entries.iter().find(|entry| &entry.0 == uri) {
        return (Arc::clone(style), next.clone());
    }
    let mut value = None;
    file.read_style_part(uri, kind, &mut |xml, rels| {
        value = Some((
            Arc::new(TextStyles::read(xml).unwrap_or_default()),
            Links::read(rels, relation),
        ));
    });
    let (style, next) = value.unwrap_or_default();
    entries.push((uri.clone(), Arc::clone(&style), next.clone()));
    (style, next)
}

pub(super) struct Table {
    key: (u32, Position),
    pub size: (usize, usize),
    pub properties: litchi_pptx::table::Properties,
    pub styles: Option<Arc<TableTextStyles>>,
}

impl Pptx {
    fn table_styles(&self) -> TableTextStyles {
        let rels = match &self.0.owner {
            PptxOwner::Source(p) => p
                .source_backed_package()
                .main_document_part()
                .ok()
                .map(|p| p.rels()),
            PptxOwner::Eager(p) => p
                .opc()
                .ok()
                .and_then(|opc| opc.main_document_part().ok())
                .map(|p| p.rels()),
        };
        let mut styles = TableTextStyles::default();
        if let Some(uri) = rels.and_then(|r| target(r, rt::TABLE_STYLES)) {
            self.read_style_part(&uri, ct::PML_TABLE_STYLES, &mut |xml, _| {
                styles = TableTextStyles::read(xml).unwrap_or_default();
            });
        }
        styles
    }
}

impl Parts {
    fn select_table(&mut self, file: &Pptx, tree: &TreeItem, slide: u32) {
        let key = (slide, tree.handle.position());
        if self.table.as_ref().is_some_and(|t| t.key == key) {
            return;
        }
        let mut info = Table {
            key,
            size: (0, 0),
            properties: Default::default(),
            styles: None,
        };
        if let Ok(table) = tree.handle.table()
            && let Ok(props) = table.properties()
            && let Ok(rows) = table.rows()
        {
            info.properties = props.unwrap_or_default();
            info.size = (rows.len(), rows.first().map_or(0, |row| row.cell_count()));
            if info.properties.style_id.is_some() {
                info.styles = Some(
                    self.catalog
                        .get_or_insert_with(|| Arc::new(file.table_styles()))
                        .clone(),
                );
            } else if table
                .xml()
                .is_ok_and(|xml| memchr::memmem::find(xml, b"tableStyle").is_some())
            {
                info.styles = Some(Arc::new(
                    tree.handle
                        .view()
                        .self_contained_xml()
                        .ok()
                        .and_then(|xml| TableTextStyles::read(&xml).ok())
                        .unwrap_or_default(),
                ));
            }
        } else {
            // The style might supply character properties, even when its
            // region switches or table dimensions could not be read.
            info.styles = Some(Arc::default());
        }
        self.table = Some(info);
    }

    fn theme_override(&mut self, file: &Pptx, uri: &PackURI) -> Option<Arc<Override>> {
        if let Some((_, theme)) = self.overrides.iter().find(|e| &e.0 == uri) {
            return theme.clone();
        }
        let mut theme = None;
        file.read_style_part(uri, ct::OFC_THEME_OVERRIDE, &mut |xml, _| {
            theme = codec::read_override(xml, codec::Limits::DEFAULT)
                .ok()
                .map(Arc::new);
        });
        self.overrides.push((uri.clone(), theme.clone()));
        theme
    }

    fn theme(&mut self, file: &Pptx, uri: &PackURI) -> Option<Arc<Named>> {
        if let Some((_, theme)) = self.themes.iter().find(|entry| &entry.0 == uri) {
            return theme.clone();
        }
        let mut theme = None;
        file.read_style_part(uri, ct::OFC_THEME, &mut |xml, _| {
            let limits = codec::Limits::DEFAULT;
            theme = codec::read_document_with_format_scheme(xml, limits)
                .map(|(t, f)| (t, f, true))
                .or_else(|_| {
                    codec::read_with_format_scheme(xml, limits).map(|(t, f)| (t, f, false))
                })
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
    pub fonts: Option<&'a FontSet>,
    pub palette: Option<&'a Palette>,
    pub local: &'a TextStyle,
    pub table: Option<&'a Table>,
}

pub(super) fn shape_style(tree: &TreeItem) -> Option<TextStyles> {
    let xml = tree.handle.view().self_contained_xml().ok()?;
    TextStyles::read(&xml).ok()
}

pub(super) fn with_styles(
    file: &Pptx,
    tree: &TreeItem,
    cell: Cell,
    read: &mut dyn FnMut(Context<'_>),
) {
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
    // Runs of one shape share its list style. Retain only the most recent
    // body so a selector never pins all the slide scenes or text runs.
    let key = (slide, tree.handle.position(), cell);
    if parts.local.as_ref().is_none_or(|l| l.key != key) {
        let local = match cell {
            Some((row, col)) => tree
                .handle
                .table()
                .ok()
                .and_then(|t| t.cell(row as usize, col as usize).ok().flatten())
                .and_then(|c| TextStyles::cell(c).ok()),
            None => shape_style(tree),
        };
        let Some(local) = local else { return };
        parts.local = Some(Local {
            key,
            style: local.local,
        });
    }
    if cell.is_some() {
        parts.select_table(file, tree, slide);
    }
    let position = slide as usize;
    if parts.slides.len() <= position {
        parts.slides.resize_with(position + 1, || None);
    }
    let (slide_links, map) = parts.slides[position]
        .get_or_insert_with(|| {
            let scene = tree.handle.scene();
            let xml = owned::raw::xml(&scene);
            let map = if memchr::memmem::find(xml, b"overrideClrMapping").is_some() {
                TextStyles::read(xml).ok().and_then(|s| s.colors)
            } else {
                None
            };
            (file.slide_links(slide).unwrap_or_default(), map)
        })
        .clone();
    let (layout, layout_links) = slide_links
        .parent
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
    let (master, master_links) = layout_links
        .parent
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
    let theme = master_links
        .parent
        .as_ref()
        .or_else(|| file.root_theme_uri())
        .and_then(|uri| parts.theme(file, uri));
    let mut fonts = theme.as_ref().map(|t| &t.0.fonts);
    let mut palette = theme.as_ref().map(|t| &t.0.colors);
    // ECMA-376 Part 1 §14.2.7. Each override replaces only the schemes
    // it contains. A damaged relationship cannot prove an inherited value.
    let overrides = [layout_links.override_uri, slide_links.override_uri]
        .map(|uri| uri.map(|u| parts.theme_override(file, &u)));
    for layer in overrides.iter().flatten() {
        if let Some(t) = layer {
            fonts = t.fonts.as_ref().or(fonts);
            palette = t.colors.as_ref().or(palette);
        } else {
            fonts = None;
            palette = None;
        }
    }
    let parts = &mut *parts;
    let Some(local) = &parts.local else { return };
    let defaults = parts
        .defaults
        .get_or_insert_with(|| file.defaults().unwrap_or_default());
    read(Context {
        layout,
        master,
        defaults,
        colors,
        fonts,
        palette,
        local: &local.style,
        table: parts.table.as_ref(),
    })
}
