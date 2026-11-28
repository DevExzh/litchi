//! Writes the neutral model as a PPTX package.
//!
//! The PresentationML parts are serialized here and assembled into an OPC
//! package with `litchi-opc`; the result is reopened by `litchi-pptx`, which
//! validates the part graph. `litchi-pptx`'s authoring builder covers only
//! text boxes and simple shapes, so the shape trees, masters, layouts and
//! themes are written directly.

use std::collections::HashMap;
use std::fmt::Write as _;

use litchi_core::FileFormat;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{BlobPart, OpcPackage, PackURI, Part as _};

use super::model::{
    Align, Anchor, Arrow, ArrowHead, ArrowSize, Autofit, BodyProps, Bullet, Cell, Color, Dash,
    Deck, Direction, Fill, Geometry, Image, Layout, LayoutRole, Line, Link, ListStyle, Master,
    Numbering, ParaProps, Paragraph, PathCommand, PlaceholderKind, Run, RunProps, SchemeSlot,
    Shape, ShapeKind, Spacing, Speed, Table, TextBody, Theme, Transition, TransitionEffect, Xfrm,
};
use super::xml::escape;
use crate::error::{Error, Result};
use crate::report::{Category, ImageKind, Location, Reason, Recorder};

const NS: &str = r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main""#;
const DECL: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
const FIRST_MASTER_ID: u64 = 2_147_483_648;

fn write_error(message: impl Into<String>) -> Error {
    Error::write(
        FileFormat::Pptx,
        litchi_pptx::Error::Invalid(message.into()),
    )
}

fn uri(name: &str) -> Result<PackURI> {
    PackURI::new(name).map_err(write_error)
}

/// One part being assembled, with its relationships.
struct PartDraft {
    name: String,
    content_type: &'static str,
    body: Vec<u8>,
    rels: Vec<(String, &'static str, String, bool)>,
}

impl PartDraft {
    fn new(name: impl Into<String>, content_type: &'static str) -> Self {
        Self {
            name: name.into(),
            content_type,
            body: Vec::new(),
            rels: Vec::new(),
        }
    }

    /// Adds a relationship and returns its id.
    fn relate(
        &mut self,
        reltype: &'static str,
        target: impl Into<String>,
        external: bool,
    ) -> String {
        let id = format!("rId{}", self.rels.len() + 1);
        self.rels
            .push((id.clone(), reltype, target.into(), external));
        id
    }
}

/// Writes `deck` as a PPTX package.
pub(crate) fn write(deck: &Deck, recorder: &mut Recorder<'_>) -> Result<litchi_pptx::Package> {
    let mut writer = Writer {
        deck,
        recorder,
        media: HashMap::new(),
        media_parts: Vec::new(),
        next_media: 1,
    };
    let parts = writer.parts()?;
    let mut opc = OpcPackage::new();
    for draft in parts {
        let mut part = BlobPart::new(uri(&draft.name)?, draft.content_type.to_owned(), draft.body);
        for (id, reltype, target, external) in draft.rels {
            part.rels_mut()
                .add_relationship(reltype.to_owned(), target, id, external);
        }
        opc.try_add_part(Box::new(part))
            .map_err(|error| write_error(error.to_string()))?;
    }
    for (name, content_type, bytes) in std::mem::take(&mut writer.media_parts) {
        opc.try_add_part(Box::new(BlobPart::new(
            uri(&name)?,
            content_type.to_owned(),
            bytes,
        )))
        .map_err(|error| write_error(error.to_string()))?;
    }
    opc.rels_mut().add_relationship(
        rt::OFFICE_DOCUMENT.to_owned(),
        "ppt/presentation.xml".to_owned(),
        "rId1".to_owned(),
        false,
    );
    let mut bytes = Vec::new();
    opc.write_to(&mut bytes)
        .map_err(|error| write_error(error.to_string()))?;
    let package = litchi_pptx::Package::from_bytes(&bytes)
        .map_err(|error| Error::write(FileFormat::Pptx, error))?;
    let Some(metadata) = &deck.metadata else {
        return Ok(package);
    };
    let apply = |metadata: litchi_core::Metadata| -> Option<litchi_pptx::Package> {
        let mut edit = package.edit_metadata().ok()?;
        edit.set(metadata);
        edit.commit().ok().map(|commit| commit.into_package())
    };
    if let Some(done) = apply(metadata.clone()) {
        return Ok(done);
    }
    // The OOXML core and extended properties hold fewer fields than the OLE
    // property sets; keep the core ones.
    let core = litchi_core::Metadata {
        title: metadata.title.clone(),
        subject: metadata.subject.clone(),
        author: metadata.author.clone(),
        keywords: metadata.keywords.clone(),
        description: metadata.description.clone(),
        last_modified_by: metadata.last_modified_by.clone(),
        revision: metadata.revision.clone(),
        created: metadata.created,
        modified: metadata.modified,
        category: metadata.category.clone(),
        ..litchi_core::Metadata::default()
    };
    match apply(core) {
        Some(done) => {
            writer.recorder.degraded(
                Category::Metadata,
                Location::Document,
                Reason::NotRepresentable,
            )?;
            Ok(done)
        },
        None => {
            writer.recorder.dropped(
                Category::Metadata,
                Location::Document,
                Reason::NotRepresentable,
            )?;
            Ok(package)
        },
    }
}

struct Writer<'d, 'r, 'o> {
    deck: &'d Deck,
    recorder: &'r mut Recorder<'o>,
    /// Model image index to media part name (`None` when dropped).
    media: HashMap<usize, Option<String>>,
    media_parts: Vec<(String, &'static str, Vec<u8>)>,
    next_media: usize,
}

impl Writer<'_, '_, '_> {
    fn parts(&mut self) -> Result<Vec<PartDraft>> {
        let deck = self.deck;
        let mut parts = Vec::new();
        let mut presentation = PartDraft::new("/ppt/presentation.xml", ct::PML_PRESENTATION_MAIN);

        // Masters, their themes and layouts.
        let mut master_ids = String::new();
        let mut layout_parts: Vec<Vec<String>> = Vec::new();
        let mut layout_number = 1usize;
        let mut next_id = FIRST_MASTER_ID;
        let masters: Vec<Master> = if deck.masters.is_empty() {
            vec![Master::default()]
        } else {
            deck.masters.clone()
        };
        for (index, master) in masters.iter().enumerate() {
            let number = index + 1;
            let theme_name = format!("/ppt/theme/theme{number}.xml");
            let mut theme = PartDraft::new(theme_name.clone(), ct::OFC_THEME);
            theme.body = theme_xml(&master.theme).into_bytes();
            parts.push(theme);

            let mut master_part = PartDraft::new(
                format!("/ppt/slideMasters/slideMaster{number}.xml"),
                ct::PML_SLIDE_MASTER,
            );
            let mut layouts = master.layouts.clone();
            if layouts.is_empty() {
                layouts.push(Layout {
                    name: Some("Blank".to_owned()),
                    role: LayoutRole::Blank,
                    shapes: Vec::new(),
                    background: None,
                });
            }
            let master_id = next_id;
            next_id += 1;
            let mut layout_ids = String::new();
            let mut names = Vec::new();
            for layout in &layouts {
                let name = format!("/ppt/slideLayouts/slideLayout{layout_number}.xml");
                layout_number += 1;
                let mut part = PartDraft::new(name.clone(), ct::PML_SLIDE_LAYOUT);
                part.relate(
                    rt::SLIDE_MASTER,
                    format!("../slideMasters/slideMaster{number}.xml"),
                    false,
                );
                let tree = self.tree(
                    &layout.shapes,
                    &mut part,
                    Location::Layout { index: names.len() },
                )?;
                let background = self.background(layout.background.as_ref(), &mut part)?;
                part.body = format!(
                    "{DECL}<p:sldLayout {NS} type=\"{}\" preserve=\"1\"><p:cSld name=\"{}\">{background}<p:spTree>{}{tree}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>",
                    layout_type(layout.role),
                    escape(layout.name.as_deref().unwrap_or("Layout")),
                    group_header(),
                )
                .into_bytes();
                let id = master_part.relate(
                    rt::SLIDE_LAYOUT,
                    format!("../slideLayouts/{}", file_name(&name)),
                    false,
                );
                let _ = write!(
                    layout_ids,
                    "<p:sldLayoutId id=\"{next_id}\" r:id=\"{id}\"/>"
                );
                next_id += 1;
                names.push(name);
                parts.push(part);
            }
            master_part.relate(rt::THEME, format!("../theme/theme{number}.xml"), false);
            let tree = self.tree(&master.shapes, &mut master_part, Location::Master { index })?;
            let background = match self.background(master.background.as_ref(), &mut master_part)? {
                text if text.is_empty() => {
                    "<p:bg><p:bgRef idx=\"1001\"><a:schemeClr val=\"bg1\"/></p:bgRef></p:bg>"
                        .to_owned()
                },
                text => text,
            };
            master_part.body = format!(
                "{DECL}<p:sldMaster {NS}><p:cSld>{background}<p:spTree>{}{tree}</p:spTree></p:cSld>{CLR_MAP}<p:sldLayoutIdLst>{layout_ids}</p:sldLayoutIdLst><p:txStyles>{}{}{}</p:txStyles></p:sldMaster>",
                group_header(),
                list_style("p:titleStyle", &master.title_style, &TITLE_SIZES),
                list_style("p:bodyStyle", &master.body_style, &BODY_SIZES),
                list_style("p:otherStyle", &master.other_style, &OTHER_SIZES),
            )
            .into_bytes();
            let id = presentation.relate(
                rt::SLIDE_MASTER,
                format!("slideMasters/slideMaster{number}.xml"),
                false,
            );
            let _ = write!(
                master_ids,
                "<p:sldMasterId id=\"{master_id}\" r:id=\"{id}\"/>"
            );
            parts.push(master_part);
            layout_parts.push(names);
        }

        // Notes master, when any slide has notes.
        let has_notes = deck.slides.iter().any(|slide| slide.notes.is_some());
        let notes_master_ref = if has_notes {
            let theme_number = masters.len() + 1;
            let mut theme =
                PartDraft::new(format!("/ppt/theme/theme{theme_number}.xml"), ct::OFC_THEME);
            theme.body = theme_xml(&deck.theme).into_bytes();
            parts.push(theme);
            let mut notes_master =
                PartDraft::new("/ppt/notesMasters/notesMaster1.xml", ct::PML_NOTES_MASTER);
            notes_master.relate(
                rt::THEME,
                format!("../theme/theme{theme_number}.xml"),
                false,
            );
            notes_master.body = format!(
                "{DECL}<p:notesMaster {NS}><p:cSld><p:spTree>{}{}</p:spTree></p:cSld>{CLR_MAP}</p:notesMaster>",
                group_header(),
                notes_placeholder(2, None, &Xfrm { x: 685_800, y: 4_343_400, cx: 5_486_400, cy: 4_114_800, ..Xfrm::default() }),
            )
            .into_bytes();
            parts.push(notes_master);
            let id = presentation.relate(rt::NOTES_MASTER, "notesMasters/notesMaster1.xml", false);
            format!("<p:notesMasterIdLst><p:notesMasterId r:id=\"{id}\"/></p:notesMasterIdLst>")
        } else {
            String::new()
        };

        // Comment authors.
        let mut authors: Vec<(String, String)> = Vec::new();
        for slide in &deck.slides {
            for comment in &slide.comments {
                if !authors.iter().any(|(name, _)| *name == comment.author) {
                    authors.push((comment.author.clone(), comment.initials.clone()));
                }
            }
        }

        // Slides.
        let mut slide_ids = String::new();
        let mut slide_rel_ids = Vec::new();
        for (index, slide) in deck.slides.iter().enumerate() {
            let number = index + 1;
            let name = format!("/ppt/slides/slide{number}.xml");
            let mut part = PartDraft::new(name, ct::PML_SLIDE);
            let master = slide.master.min(layout_parts.len().saturating_sub(1));
            let layout = slide
                .layout
                .unwrap_or(0)
                .min(layout_parts[master].len().saturating_sub(1));
            part.relate(
                rt::SLIDE_LAYOUT,
                format!(
                    "../slideLayouts/{}",
                    file_name(&layout_parts[master][layout])
                ),
                false,
            );
            let tree = self.tree(&slide.shapes, &mut part, Location::Slide { slide: index })?;
            let background = self.background(slide.background.as_ref(), &mut part)?;
            let transition = slide.transition.map(transition_xml).unwrap_or_default();
            if let Some(notes) = &slide.notes {
                let notes_name = format!("/ppt/notesSlides/notesSlide{number}.xml");
                let mut notes_part = PartDraft::new(notes_name, ct::PML_NOTES_SLIDE);
                notes_part.relate(rt::NOTES_MASTER, "../notesMasters/notesMaster1.xml", false);
                notes_part.relate(rt::SLIDE, format!("../slides/slide{number}.xml"), false);
                let body = self.text_body(notes, &mut notes_part, "p:txBody")?;
                notes_part.body = format!(
                    "{DECL}<p:notes {NS}><p:cSld><p:spTree>{}{}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>",
                    group_header(),
                    notes_placeholder(2, Some(&body), &Xfrm::default()),
                )
                .into_bytes();
                parts.push(notes_part);
                part.relate(
                    rt::NOTES_SLIDE,
                    format!("../notesSlides/notesSlide{number}.xml"),
                    false,
                );
            }
            if !slide.comments.is_empty() {
                let mut comments = String::new();
                for (ordinal, comment) in slide.comments.iter().enumerate() {
                    let author = authors
                        .iter()
                        .position(|(name, _)| *name == comment.author)
                        .unwrap_or(0);
                    let date = comment.date.map_or_else(
                        || "2000-01-01T00:00:00.000".to_owned(),
                        |(y, mo, d, h, mi, s)| {
                            format!("{y:04}-{mo:02}-{d:02}T{h:02}:{mi:02}:{s:02}.000")
                        },
                    );
                    let _ = write!(
                        comments,
                        "<p:cm authorId=\"{author}\" dt=\"{date}\" idx=\"{}\"><p:pos x=\"{}\" y=\"{}\"/><p:text>{}</p:text></p:cm>",
                        ordinal + 1,
                        comment.x * 2 / 3175,
                        comment.y * 2 / 3175,
                        escape(&comment.text)
                    );
                }
                let mut comment_part = PartDraft::new(
                    format!("/ppt/comments/comment{number}.xml"),
                    ct::PML_COMMENTS,
                );
                comment_part.body =
                    format!("{DECL}<p:cmLst {NS}>{comments}</p:cmLst>").into_bytes();
                parts.push(comment_part);
                part.relate(
                    rt::COMMENTS,
                    format!("../comments/comment{number}.xml"),
                    false,
                );
            }
            part.body = format!(
                "{DECL}<p:sld {NS}{}><p:cSld>{background}<p:spTree>{}{tree}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{transition}</p:sld>",
                if slide.hidden { " show=\"0\"" } else { "" },
                group_header(),
            )
            .into_bytes();
            parts.push(part);
            let id = presentation.relate(rt::SLIDE, format!("slides/slide{number}.xml"), false);
            let _ = write!(slide_ids, "<p:sldId id=\"{}\" r:id=\"{id}\"/>", 256 + index);
            slide_rel_ids.push(id);
        }
        if !authors.is_empty() {
            let mut list = String::new();
            for (index, (name, initials)) in authors.iter().enumerate() {
                let _ = write!(
                    list,
                    "<p:cmAuthor id=\"{index}\" name=\"{}\" initials=\"{}\" lastIdx=\"99\" clrIdx=\"{}\"/>",
                    escape(name),
                    escape(initials),
                    index % 8
                );
            }
            let mut part = PartDraft::new("/ppt/commentAuthors.xml", ct::PML_COMMENT_AUTHORS);
            part.body = format!("{DECL}<p:cmAuthorLst {NS}>{list}</p:cmAuthorLst>").into_bytes();
            parts.push(part);
            presentation.relate(rt::COMMENT_AUTHORS, "commentAuthors.xml", false);
        }

        let mut shows = String::new();
        for (index, show) in deck.custom_shows.iter().enumerate() {
            let slides: String = show
                .slides
                .iter()
                .filter_map(|slide| slide_rel_ids.get(*slide))
                .map(|id| format!("<p:sld r:id=\"{id}\"/>"))
                .collect();
            let _ = write!(
                shows,
                "<p:custShow name=\"{}\" id=\"{index}\"><p:sldLst>{slides}</p:sldLst></p:custShow>",
                escape(&show.name)
            );
        }
        if !shows.is_empty() {
            shows = format!("<p:custShowLst>{shows}</p:custShowLst>");
        }

        for (name, content_type, body, reltype) in [
            (
                "/ppt/presProps.xml",
                ct::PML_PRES_PROPS,
                format!("{DECL}<p:presentationPr {NS}/>"),
                rt::PRES_PROPS,
            ),
            (
                "/ppt/viewProps.xml",
                ct::PML_VIEW_PROPS,
                format!(
                    "{DECL}<p:viewPr {NS}><p:normalViewPr/><p:gridSpacing cx=\"76200\" cy=\"76200\"/></p:viewPr>"
                ),
                rt::VIEW_PROPS,
            ),
            (
                "/ppt/tableStyles.xml",
                ct::PML_TABLE_STYLES,
                format!(
                    "{DECL}<a:tblStyleLst xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" def=\"{{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}}\"/>"
                ),
                rt::TABLE_STYLES,
            ),
        ] {
            let mut part = PartDraft::new(name, content_type);
            part.body = body.into_bytes();
            parts.push(part);
            presentation.relate(reltype, file_name(name), false);
        }

        let (notes_cx, notes_cy) = deck.notes_size.unwrap_or((6_858_000, 9_144_000));
        presentation.body = format!(
            "{DECL}<p:presentation {NS} saveSubsetFonts=\"1\"{}><p:sldMasterIdLst>{master_ids}</p:sldMasterIdLst>{notes_master_ref}{}<p:sldSz cx=\"{}\" cy=\"{}\"/><p:notesSz cx=\"{notes_cx}\" cy=\"{notes_cy}\"/>{shows}{}</p:presentation>",
            if deck.first_slide_number > 1 { format!(" firstSlideNum=\"{}\"", deck.first_slide_number) } else { String::new() },
            if slide_ids.is_empty() { String::new() } else { format!("<p:sldIdLst>{slide_ids}</p:sldIdLst>") },
            deck.width.clamp(914_400, 51_206_400),
            deck.height.clamp(914_400, 51_206_400),
            list_style("p:defaultTextStyle", &ListStyle::default(), &OTHER_SIZES),
        )
        .into_bytes();
        parts.insert(0, presentation);
        if deck.width < 914_400
            || deck.height < 914_400
            || deck.width > 51_206_400
            || deck.height > 51_206_400
        {
            self.recorder.degraded(
                Category::SlideSize,
                Location::Document,
                Reason::ExceedsTargetLimit {
                    limit: crate::report::TargetLimit::NumericRange,
                    value: u64::try_from(deck.width.max(deck.height)).unwrap_or(0),
                    maximum: 51_206_400,
                },
            )?;
        }
        Ok(parts)
    }

    fn background(&mut self, fill: Option<&Fill>, part: &mut PartDraft) -> Result<String> {
        let Some(fill) = fill else {
            return Ok(String::new());
        };
        let xml = self.fill(fill, part)?;
        if xml.is_empty() {
            return Ok(String::new());
        }
        Ok(format!("<p:bg><p:bgPr>{xml}<a:effectLst/></p:bgPr></p:bg>"))
    }

    fn tree(
        &mut self,
        shapes: &[Shape],
        part: &mut PartDraft,
        location: Location,
    ) -> Result<String> {
        let mut xml = String::new();
        let mut ids = IdAllocator::default();
        for shape in shapes {
            self.shape(shape, part, location, &mut ids, &mut xml)?;
        }
        Ok(xml)
    }

    fn media(&mut self, image: usize, location: Location) -> Result<Option<String>> {
        if let Some(known) = self.media.get(&image) {
            return Ok(known.clone());
        }
        let Some(Image { bytes, kind }) = self.deck.images.get(image) else {
            return Ok(None);
        };
        let prepared =
            crate::shared::image::prepare(bytes, *kind, FileFormat::Pptx, location, self.recorder)?;
        let name = prepared.map(|picture| {
            let (extension, content_type) = match picture.kind {
                ImageKind::Png => ("png", ct::PNG),
                ImageKind::Jpeg => ("jpeg", ct::JPEG),
                ImageKind::Gif => ("gif", ct::GIF),
                ImageKind::Bmp => ("bmp", ct::BMP),
                ImageKind::Tiff => ("tiff", ct::TIFF),
                ImageKind::Emf => ("emf", ct::X_EMF),
                ImageKind::Wmf => ("wmf", ct::X_WMF),
                ImageKind::Svg => ("svg", "image/svg+xml"),
                _ => ("bin", "application/octet-stream"),
            };
            let name = format!("/ppt/media/image{}.{extension}", self.next_media);
            self.next_media += 1;
            self.media_parts
                .push((name.clone(), content_type, picture.bytes.into_owned()));
            name
        });
        self.media.insert(image, name.clone());
        Ok(name)
    }

    fn image_rel(
        &mut self,
        image: usize,
        part: &mut PartDraft,
        location: Location,
    ) -> Result<Option<String>> {
        Ok(self
            .media(image, location)?
            .map(|name| part.relate(rt::IMAGE, format!("../media/{}", file_name(&name)), false)))
    }

    #[allow(clippy::too_many_lines, reason = "one serializer per shape family")]
    fn shape(
        &mut self,
        shape: &Shape,
        part: &mut PartDraft,
        location: Location,
        ids: &mut IdAllocator,
        xml: &mut String,
    ) -> Result<()> {
        let id = ids.take(shape.id);
        let name = shape.name.clone().unwrap_or_else(|| format!("Shape {id}"));
        let click = match &shape.click {
            Some(link) => link_xml("a:hlinkClick", link, part),
            None => String::new(),
        };
        let c_nv_pr = format!(
            "<p:cNvPr id=\"{id}\" name=\"{}\"{}{}>{click}</p:cNvPr>",
            escape(&name),
            shape
                .description
                .as_deref()
                .map(|text| format!(" descr=\"{}\"", escape(text)))
                .unwrap_or_default(),
            if shape.hidden { " hidden=\"1\"" } else { "" }
        );
        let placeholder = shape.placeholder.map(placeholder_xml).unwrap_or_default();
        let nv_pr = format!("<p:nvPr>{placeholder}</p:nvPr>");
        match &shape.kind {
            ShapeKind::Shape { text_box } => {
                let sp_pr = self.sp_pr(shape, part)?;
                let text = match &shape.text {
                    Some(body) => self.text_body(body, part, "p:txBody")?,
                    None if *text_box || shape.placeholder.is_some() => empty_body(),
                    None => String::new(),
                };
                let _ = write!(
                    xml,
                    "<p:sp><p:nvSpPr>{c_nv_pr}<p:cNvSpPr{}/>{nv_pr}</p:nvSpPr>{sp_pr}{text}</p:sp>",
                    if *text_box { " txBox=\"1\"" } else { "" }
                );
            },
            ShapeKind::Connector => {
                let sp_pr = self.sp_pr(shape, part)?;
                let _ = write!(
                    xml,
                    "<p:cxnSp><p:nvCxnSpPr>{c_nv_pr}<p:cNvCxnSpPr/>{nv_pr}</p:nvCxnSpPr>{sp_pr}</p:cxnSp>"
                );
                if let Some(body) = &shape.text
                    && !body.is_empty()
                {
                    self.recorder
                        .dropped(Category::Text, location, Reason::NotRepresentable)?;
                }
            },
            ShapeKind::Picture { image, crop } => {
                let Some(rel) = self.image_rel(image.0, part, location)? else {
                    return Ok(());
                };
                let src = if *crop == super::model::Crop::default() {
                    String::new()
                } else {
                    format!(
                        "<a:srcRect l=\"{}\" t=\"{}\" r=\"{}\" b=\"{}\"/>",
                        crop.left, crop.top, crop.right, crop.bottom
                    )
                };
                let mut pic = shape.clone();
                if pic.geometry.is_none() {
                    pic.geometry = Some(Geometry::Preset {
                        preset: super::presets::Preset::RECT,
                        adjust: Vec::new(),
                    });
                }
                let sp_pr = self.sp_pr(&pic, part)?;
                let _ = write!(
                    xml,
                    "<p:pic><p:nvPicPr>{c_nv_pr}<p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr>{nv_pr}</p:nvPicPr><p:blipFill><a:blip r:embed=\"{rel}\"/>{src}<a:stretch><a:fillRect/></a:stretch></p:blipFill>{sp_pr}</p:pic>"
                );
            },
            ShapeKind::Group { children, child } => {
                let xfrm = shape.xfrm.unwrap_or_default();
                let mut inner = String::new();
                for child_shape in children {
                    self.shape(child_shape, part, location, ids, &mut inner)?;
                }
                let _ = write!(
                    xml,
                    "<p:grpSp><p:nvGrpSpPr>{c_nv_pr}<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm{}><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/><a:chOff x=\"{}\" y=\"{}\"/><a:chExt cx=\"{}\" cy=\"{}\"/></a:xfrm></p:grpSpPr>{inner}</p:grpSp>",
                    xfrm_attributes(&xfrm),
                    xfrm.x,
                    xfrm.y,
                    xfrm.cx.max(0),
                    xfrm.cy.max(0),
                    child.0,
                    child.1,
                    child.2.max(0),
                    child.3.max(0)
                );
            },
            ShapeKind::Table(table) => {
                let xfrm = shape.xfrm.unwrap_or_default();
                let body = self.table(table, part)?;
                let _ = write!(
                    xml,
                    "<p:graphicFrame><p:nvGraphicFramePr>{c_nv_pr}<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp=\"1\"/></p:cNvGraphicFramePr>{nv_pr}</p:nvGraphicFramePr><p:xfrm><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/></p:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\">{body}</a:graphicData></a:graphic></p:graphicFrame>",
                    xfrm.x,
                    xfrm.y,
                    xfrm.cx.max(0),
                    xfrm.cy.max(0)
                );
                self.recorder.converted(Category::Tables, 1);
            },
            ShapeKind::Opaque { what, fallback } => {
                let category = opaque_category(*what);
                match fallback {
                    Some(image) => {
                        let mut picture = shape.clone();
                        picture.kind = ShapeKind::Picture {
                            image: *image,
                            crop: super::model::Crop::default(),
                        };
                        picture.placeholder = None;
                        self.shape(&picture, part, location, ids, xml)?;
                    },
                    None => self
                        .recorder
                        .dropped(category, location, Reason::NotYetSupported)?,
                }
            },
        }
        Ok(())
    }

    fn sp_pr(&mut self, shape: &Shape, part: &mut PartDraft) -> Result<String> {
        let mut xml = String::from("<p:spPr>");
        if let Some(xfrm) = &shape.xfrm {
            let _ = write!(
                xml,
                "<a:xfrm{}><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/></a:xfrm>",
                xfrm_attributes(xfrm),
                xfrm.x,
                xfrm.y,
                xfrm.cx.max(0),
                xfrm.cy.max(0)
            );
        }
        match &shape.geometry {
            Some(Geometry::Preset { preset, adjust }) => {
                let _ = write!(xml, "<a:prstGeom prst=\"{}\"><a:avLst>", preset.token());
                for (name, value) in adjust {
                    let _ = write!(
                        xml,
                        "<a:gd name=\"{}\" fmla=\"val {value}\"/>",
                        escape(name)
                    );
                }
                xml.push_str("</a:avLst></a:prstGeom>");
            },
            Some(Geometry::Custom(paths)) => {
                xml.push_str("<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"0\" t=\"0\" r=\"r\" b=\"b\"/><a:pathLst>");
                for path in paths {
                    let _ = write!(
                        xml,
                        "<a:path w=\"{}\" h=\"{}\"{}{}>",
                        path.width.max(0),
                        path.height.max(0),
                        if path.filled { "" } else { " fill=\"none\"" },
                        if path.stroked { "" } else { " stroke=\"0\"" }
                    );
                    for command in &path.commands {
                        match command {
                            PathCommand::MoveTo(x, y) => {
                                let _ =
                                    write!(xml, "<a:moveTo><a:pt x=\"{x}\" y=\"{y}\"/></a:moveTo>");
                            },
                            PathCommand::LineTo(x, y) => {
                                let _ = write!(xml, "<a:lnTo><a:pt x=\"{x}\" y=\"{y}\"/></a:lnTo>");
                            },
                            PathCommand::CubicTo(points) => {
                                xml.push_str("<a:cubicBezTo>");
                                for (x, y) in points {
                                    let _ = write!(xml, "<a:pt x=\"{x}\" y=\"{y}\"/>");
                                }
                                xml.push_str("</a:cubicBezTo>");
                            },
                            PathCommand::Close => xml.push_str("<a:close/>"),
                        }
                    }
                    xml.push_str("</a:path>");
                }
                xml.push_str("</a:pathLst></a:custGeom>");
            },
            None => {},
        }
        xml.push_str(&self.fill(&shape.fill, part)?);
        xml.push_str(&line_xml(&shape.line, "a:ln"));
        xml.push_str("</p:spPr>");
        Ok(xml)
    }

    fn fill(&mut self, fill: &Fill, part: &mut PartDraft) -> Result<String> {
        Ok(match fill {
            Fill::Inherit => String::new(),
            Fill::None => "<a:noFill/>".to_owned(),
            Fill::Solid { color, alpha } => {
                format!("<a:solidFill>{}</a:solidFill>", color_xml(*color, *alpha))
            },
            Fill::Gradient { stops, angle } => {
                let mut xml = String::from("<a:gradFill rotWithShape=\"1\"><a:gsLst>");
                for (position, color) in stops {
                    let _ = write!(
                        xml,
                        "<a:gs pos=\"{position}\">{}</a:gs>",
                        color_xml(*color, 100_000)
                    );
                }
                let _ = write!(
                    xml,
                    "</a:gsLst><a:lin ang=\"{}\" scaled=\"0\"/></a:gradFill>",
                    angle.rem_euclid(21_600_000)
                );
                xml
            },
            Fill::Pattern {
                foreground,
                background,
            } => format!(
                "<a:pattFill prst=\"pct50\"><a:fgClr>{}</a:fgClr><a:bgClr>{}</a:bgClr></a:pattFill>",
                color_xml(*foreground, 100_000),
                color_xml(*background, 100_000)
            ),
            Fill::Picture(image) => {
                match self.image_rel(image.0, part, Location::Image { index: image.0 })? {
                    Some(rel) => format!(
                        "<a:blipFill dpi=\"0\" rotWithShape=\"1\"><a:blip r:embed=\"{rel}\"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill>"
                    ),
                    None => "<a:noFill/>".to_owned(),
                }
            },
        })
    }

    fn table(&mut self, table: &Table, part: &mut PartDraft) -> Result<String> {
        let mut xml = String::from("<a:tbl><a:tblPr firstRow=\"1\" bandRow=\"1\"/><a:tblGrid>");
        for width in &table.columns {
            let _ = write!(xml, "<a:gridCol w=\"{}\"/>", width.max(&0));
        }
        xml.push_str("</a:tblGrid>");
        let columns = table.columns.len();
        for (height, cells) in &table.rows {
            let _ = write!(xml, "<a:tr h=\"{}\">", height.max(&0));
            for column in 0..columns {
                let default = Cell {
                    grid_span: 1,
                    row_span: 1,
                    ..Cell::default()
                };
                let cell = cells.get(column).unwrap_or(&default);
                let mut attributes = String::new();
                if cell.grid_span > 1 {
                    let _ = write!(attributes, " gridSpan=\"{}\"", cell.grid_span);
                }
                if cell.row_span > 1 {
                    let _ = write!(attributes, " rowSpan=\"{}\"", cell.row_span);
                }
                if cell.grid_span == 0 {
                    attributes.push_str(" hMerge=\"1\"");
                }
                if cell.row_span == 0 {
                    attributes.push_str(" vMerge=\"1\"");
                }
                let body = if cell.text.paragraphs.is_empty() {
                    "<a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang=\"en-US\"/></a:p></a:txBody>".to_owned()
                } else {
                    self.text_body(&cell.text, part, "a:txBody")?
                };
                let mut properties = String::new();
                for (index, border) in cell.borders.iter().enumerate() {
                    if let Some(line) = border {
                        properties
                            .push_str(&line_xml(line, ["a:lnL", "a:lnT", "a:lnR", "a:lnB"][index]));
                    }
                }
                if let Some(fill) = &cell.fill {
                    properties.push_str(&self.fill(fill, part)?);
                }
                let _ = write!(
                    xml,
                    "<a:tc{attributes}>{body}<a:tcPr>{properties}</a:tcPr></a:tc>"
                );
            }
            xml.push_str("</a:tr>");
        }
        xml.push_str("</a:tbl>");
        Ok(xml)
    }

    fn text_body(
        &mut self,
        body: &TextBody,
        part: &mut PartDraft,
        element: &str,
    ) -> Result<String> {
        let mut xml = format!("<{element}>{}<a:lstStyle/>", body_pr(&body.props));
        if body.paragraphs.is_empty() {
            xml.push_str("<a:p><a:endParaRPr lang=\"en-US\"/></a:p>");
        }
        for paragraph in &body.paragraphs {
            xml.push_str(&self.paragraph(paragraph, part));
        }
        let _ = write!(xml, "</{element}>");
        Ok(xml)
    }

    fn paragraph(&mut self, paragraph: &Paragraph, part: &mut PartDraft) -> String {
        let mut xml = String::from("<a:p>");
        let p_pr = para_pr("a:pPr", &paragraph.props, None);
        xml.push_str(&p_pr);
        for run in &paragraph.runs {
            xml.push_str(&run_xml(run, part));
        }
        let end = paragraph.end_props.as_ref().map_or_else(
            || "<a:endParaRPr lang=\"en-US\" dirty=\"0\"/>".to_owned(),
            |props| run_pr("a:endParaRPr", props, None),
        );
        xml.push_str(&end);
        xml.push_str("</a:p>");
        xml
    }
}

#[derive(Default)]
struct IdAllocator {
    used: std::collections::HashSet<u32>,
    next: u32,
}

impl IdAllocator {
    fn take(&mut self, wanted: u32) -> u32 {
        if wanted > 1 && self.used.insert(wanted) {
            return wanted;
        }
        if self.next < 2 {
            self.next = 2;
        }
        while !self.used.insert(self.next) {
            self.next += 1;
        }
        self.next
    }
}

const CLR_MAP: &str = "<p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/>";
const TITLE_SIZES: [u32; 9] = [4400; 9];
const BODY_SIZES: [u32; 9] = [3200, 2800, 2400, 2000, 2000, 2000, 2000, 2000, 2000];
const OTHER_SIZES: [u32; 9] = [1800; 9];

fn group_header() -> &'static str {
    "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>"
}

fn file_name(part: &str) -> &str {
    part.rsplit('/').next().unwrap_or(part)
}

fn empty_body() -> String {
    "<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang=\"en-US\"/></a:p></p:txBody>"
        .to_owned()
}

fn notes_placeholder(id: u32, body: Option<&str>, xfrm: &Xfrm) -> String {
    let sp_pr = if xfrm.cx > 0 {
        format!(
            "<p:spPr><a:xfrm><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>",
            xfrm.x, xfrm.y, xfrm.cx, xfrm.cy
        )
    } else {
        "<p:spPr/>".to_owned()
    };
    format!(
        "<p:sp><p:nvSpPr><p:cNvPr id=\"{id}\" name=\"Notes Placeholder\"/><p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr><p:nvPr><p:ph type=\"body\" idx=\"1\"/></p:nvPr></p:nvSpPr>{sp_pr}{}</p:sp>",
        body.map_or_else(empty_body, str::to_owned)
    )
}

fn xfrm_attributes(xfrm: &Xfrm) -> String {
    let mut out = String::new();
    if xfrm.rotation != 0 {
        let _ = write!(out, " rot=\"{}\"", xfrm.rotation.rem_euclid(21_600_000));
    }
    if xfrm.flip_h {
        out.push_str(" flipH=\"1\"");
    }
    if xfrm.flip_v {
        out.push_str(" flipV=\"1\"");
    }
    out
}

fn layout_type(role: LayoutRole) -> &'static str {
    match role {
        LayoutRole::Title => "title",
        LayoutRole::TitleAndContent => "obj",
        LayoutRole::SectionHeader => "secHead",
        LayoutRole::TwoContent => "twoObj",
        LayoutRole::Comparison => "twoTxTwoObj",
        LayoutRole::TitleOnly => "titleOnly",
        LayoutRole::Blank => "blank",
        LayoutRole::ContentWithCaption => "objTx",
        LayoutRole::PictureWithCaption => "picTx",
        LayoutRole::VerticalTitleAndText => "vertTitleAndTx",
        LayoutRole::Custom => "cust",
    }
}

/// The PresentationML `p:ph` element of a placeholder.
fn placeholder_xml(placeholder: super::model::Placeholder) -> String {
    let (kind, orient) = match placeholder.kind {
        PlaceholderKind::Title => (Some("title"), false),
        PlaceholderKind::CenterTitle => (Some("ctrTitle"), false),
        PlaceholderKind::SubTitle => (Some("subTitle"), false),
        PlaceholderKind::Body => (Some("body"), false),
        PlaceholderKind::Object => (None, false),
        PlaceholderKind::Chart => (Some("chart"), false),
        PlaceholderKind::Table => (Some("tbl"), false),
        PlaceholderKind::ClipArt => (Some("clipArt"), false),
        PlaceholderKind::Diagram => (Some("dgm"), false),
        PlaceholderKind::Media => (Some("media"), false),
        PlaceholderKind::Picture => (Some("pic"), false),
        PlaceholderKind::Date => (Some("dt"), false),
        PlaceholderKind::Footer => (Some("ftr"), false),
        PlaceholderKind::SlideNumber => (Some("sldNum"), false),
        PlaceholderKind::Header => (Some("hdr"), false),
        PlaceholderKind::SlideImage => (Some("sldImg"), false),
        PlaceholderKind::VerticalTitle => (Some("title"), true),
        PlaceholderKind::VerticalBody => (Some("body"), true),
        PlaceholderKind::VerticalObject => (None, true),
    };
    let index = match placeholder.kind {
        PlaceholderKind::Title | PlaceholderKind::CenterTitle | PlaceholderKind::VerticalTitle => {
            None
        },
        PlaceholderKind::Date => Some(10),
        PlaceholderKind::Footer => Some(11),
        PlaceholderKind::SlideNumber => Some(12),
        _ => Some(placeholder.index.max(1)),
    };
    let mut xml = String::from("<p:ph");
    if let Some(kind) = kind {
        let _ = write!(xml, " type=\"{kind}\"");
    }
    if orient {
        xml.push_str(" orient=\"vert\"");
    }
    if let Some(index) = index {
        let _ = write!(xml, " idx=\"{index}\"");
    }
    xml.push_str("/>");
    xml
}

fn scheme_name(slot: SchemeSlot) -> &'static str {
    match slot {
        SchemeSlot::Dark1 => "tx1",
        SchemeSlot::Light1 => "bg1",
        SchemeSlot::Dark2 => "tx2",
        SchemeSlot::Light2 => "bg2",
        SchemeSlot::Accent(0) => "accent1",
        SchemeSlot::Accent(1) => "accent2",
        SchemeSlot::Accent(2) => "accent3",
        SchemeSlot::Accent(3) => "accent4",
        SchemeSlot::Accent(4) => "accent5",
        SchemeSlot::Accent(_) => "accent6",
        SchemeSlot::Hyperlink => "hlink",
        SchemeSlot::FollowedHyperlink => "folHlink",
    }
}

fn color_xml(color: Color, alpha: u32) -> String {
    let alpha = if alpha < 100_000 {
        format!("<a:alpha val=\"{alpha}\"/>")
    } else {
        String::new()
    };
    match color {
        Color::Rgb(rgb) => format!(
            "<a:srgbClr val=\"{}\">{alpha}</a:srgbClr>",
            crate::shared::color::rgb_hex(rgb)
        ),
        Color::Scheme(slot, _) => format!(
            "<a:schemeClr val=\"{}\">{alpha}</a:schemeClr>",
            scheme_name(slot)
        ),
    }
}

fn line_xml(line: &Line, element: &str) -> String {
    match line {
        Line::Inherit => String::new(),
        Line::None => format!("<{element}><a:noFill/></{element}>"),
        Line::Solid {
            color,
            width,
            dash,
            head,
            tail,
        } => {
            let width = width
                .map(|width| format!(" w=\"{}\"", width.clamp(0, 20_116_800)))
                .unwrap_or_default();
            let dash = match dash {
                Dash::Solid => String::new(),
                other => format!("<a:prstDash val=\"{}\"/>", dash_name(*other)),
            };
            let arrow = |name: &str, head: &Option<ArrowHead>| {
                head.map(|head| {
                    let size = |size: ArrowSize, short: &str| match size {
                        ArrowSize::Small => short.to_owned(),
                        ArrowSize::Medium => "med".to_owned(),
                        ArrowSize::Large => {
                            if short == "sm" {
                                "lg".to_owned()
                            } else {
                                "lg".to_owned()
                            }
                        },
                    };
                    format!(
                        "<{name} type=\"{}\" w=\"{}\" len=\"{}\"/>",
                        arrow_name(head.kind),
                        size(head.width, "sm"),
                        size(head.length, "sm")
                    )
                })
                .unwrap_or_default()
            };
            format!(
                "<{element}{width}><a:solidFill>{}</a:solidFill>{dash}{}{}</{element}>",
                color_xml(*color, 100_000),
                arrow("a:headEnd", head),
                arrow("a:tailEnd", tail)
            )
        },
    }
}

pub(super) fn dash_name(dash: Dash) -> &'static str {
    match dash {
        Dash::Solid => "solid",
        Dash::Dot => "dot",
        Dash::Dash => "dash",
        Dash::LongDash => "lgDash",
        Dash::DashDot => "dashDot",
        Dash::LongDashDot => "lgDashDot",
        Dash::LongDashDotDot => "lgDashDotDot",
        Dash::SystemDash => "sysDash",
        Dash::SystemDot => "sysDot",
        Dash::SystemDashDot => "sysDashDot",
        Dash::SystemDashDotDot => "sysDashDotDot",
    }
}

pub(super) fn arrow_name(arrow: Arrow) -> &'static str {
    match arrow {
        Arrow::Triangle => "triangle",
        Arrow::Stealth => "stealth",
        Arrow::Diamond => "diamond",
        Arrow::Oval => "oval",
        Arrow::Open => "arrow",
    }
}

fn body_pr(props: &BodyProps) -> String {
    let mut xml = String::from("<a:bodyPr");
    if let Some(wrap) = props.wrap {
        xml.push_str(if wrap {
            " wrap=\"square\""
        } else {
            " wrap=\"none\""
        });
    }
    if let Some([left, top, right, bottom]) = props.insets {
        let _ = write!(
            xml,
            " lIns=\"{left}\" tIns=\"{top}\" rIns=\"{right}\" bIns=\"{bottom}\""
        );
    }
    if let Some(anchor) = props.anchor {
        xml.push_str(match anchor {
            Anchor::Top => " anchor=\"t\"",
            Anchor::Middle => " anchor=\"ctr\"",
            Anchor::Bottom => " anchor=\"b\"",
        });
    }
    if props.vertical {
        xml.push_str(" vert=\"vert\"");
    }
    match props.autofit {
        Some(Autofit::None) => xml.push_str("><a:noAutofit/></a:bodyPr>"),
        Some(Autofit::Normal) => xml.push_str("><a:normAutofit/></a:bodyPr>"),
        Some(Autofit::Shape) => xml.push_str("><a:spAutoFit/></a:bodyPr>"),
        None => xml.push_str("/>"),
    }
    xml
}

fn spacing_xml(element: &str, spacing: Spacing) -> String {
    match spacing {
        Spacing::Percent(value) => format!(
            "<{element}><a:spcPct val=\"{}\"/></{element}>",
            value.min(13_200_000)
        ),
        Spacing::Points(value) => format!(
            "<{element}><a:spcPts val=\"{}\"/></{element}>",
            value.min(158_400)
        ),
    }
}

fn para_pr(element: &str, props: &ParaProps, default_run: Option<String>) -> String {
    let mut attributes = String::new();
    if let Some(margin) = props.margin_left {
        let _ = write!(attributes, " marL=\"{}\"", margin.clamp(0, 51_206_400));
    }
    if let Some(indent) = props.indent {
        let _ = write!(
            attributes,
            " indent=\"{}\"",
            indent.clamp(-51_206_400, 51_206_400)
        );
    }
    if props.level > 0 && element == "a:pPr" {
        let _ = write!(attributes, " lvl=\"{}\"", props.level.min(8));
    }
    if let Some(align) = props.align {
        attributes.push_str(match align {
            Align::Left => " algn=\"l\"",
            Align::Center => " algn=\"ctr\"",
            Align::Right => " algn=\"r\"",
            Align::Justify => " algn=\"just\"",
            Align::Distributed => " algn=\"dist\"",
        });
    }
    if props.right_to_left == Some(true) {
        attributes.push_str(" rtl=\"1\"");
    }
    let mut children = String::new();
    if let Some(spacing) = props.line_spacing {
        children.push_str(&spacing_xml("a:lnSpc", spacing));
    }
    if let Some(spacing) = props.space_before {
        children.push_str(&spacing_xml("a:spcBef", spacing));
    }
    if let Some(spacing) = props.space_after {
        children.push_str(&spacing_xml("a:spcAft", spacing));
    }
    match &props.bullet {
        Bullet::Inherit => {},
        Bullet::None => children.push_str("<a:buNone/>"),
        Bullet::Char {
            character,
            font,
            size,
            color,
        } => {
            if let Some(color) = color {
                let _ = write!(
                    children,
                    "<a:buClr>{}</a:buClr>",
                    color_xml(*color, 100_000)
                );
            }
            if let Some(size) = size {
                let _ = write!(
                    children,
                    "<a:buSzPct val=\"{}\"/>",
                    size.clamp(&25_000, &400_000)
                );
            }
            if let Some(font) = font {
                let _ = write!(children, "<a:buFont typeface=\"{}\"/>", escape(font));
            }
            let _ = write!(
                children,
                "<a:buChar char=\"{}\"/>",
                escape(&character.to_string())
            );
        },
        Bullet::Number { scheme, start_at } => {
            let _ = write!(
                children,
                "<a:buAutoNum type=\"{}\"{}/>",
                numbering_name(*scheme),
                if *start_at > 1 {
                    format!(" startAt=\"{start_at}\"")
                } else {
                    String::new()
                }
            );
        },
    }
    if let Some(run) = default_run {
        children.push_str(&run);
    }
    if attributes.is_empty() && children.is_empty() {
        return String::new();
    }
    if children.is_empty() {
        format!("<{element}{attributes}/>")
    } else {
        format!("<{element}{attributes}>{children}</{element}>")
    }
}

pub(super) fn numbering_name(scheme: Numbering) -> &'static str {
    match scheme {
        Numbering::ArabicPeriod => "arabicPeriod",
        Numbering::ArabicParenRight => "arabicParenR",
        Numbering::RomanUpperPeriod => "romanUcPeriod",
        Numbering::RomanLowerPeriod => "romanLcPeriod",
        Numbering::AlphaUpperPeriod => "alphaUcPeriod",
        Numbering::AlphaLowerPeriod => "alphaLcPeriod",
        Numbering::AlphaLowerParenRight => "alphaLcParenR",
    }
}

fn run_pr(element: &str, props: &RunProps, link: Option<String>) -> String {
    let mut attributes = String::from(if element == "a:defRPr" {
        ""
    } else {
        " lang=\"en-US\""
    });
    if let Some(size) = props.size {
        let _ = write!(attributes, " sz=\"{}\"", size.clamp(100, 400_000));
    }
    let flag = |name: &str, value: Option<bool>| {
        value
            .map(|value| format!(" {name}=\"{}\"", u8::from(value)))
            .unwrap_or_default()
    };
    attributes.push_str(&flag("b", props.bold));
    attributes.push_str(&flag("i", props.italic));
    if let Some(underline) = props.underline {
        attributes.push_str(if underline {
            " u=\"sng\""
        } else {
            " u=\"none\""
        });
    }
    if let Some(strike) = props.strike {
        attributes.push_str(if strike {
            " strike=\"sngStrike\""
        } else {
            " strike=\"noStrike\""
        });
    }
    if let Some(baseline) = props.baseline {
        let _ = write!(
            attributes,
            " baseline=\"{}\"",
            baseline.clamp(-100_000, 100_000)
        );
    }
    let mut children = String::new();
    if let Some(color) = props.color {
        let _ = write!(
            children,
            "<a:solidFill>{}</a:solidFill>",
            color_xml(color, 100_000)
        );
    }
    for (name, font) in [
        ("a:latin", &props.latin),
        ("a:ea", &props.east_asian),
        ("a:cs", &props.complex),
        ("a:sym", &props.symbol),
    ] {
        if let Some(font) = font {
            let _ = write!(children, "<{name} typeface=\"{}\"/>", escape(font));
        }
    }
    if let Some(link) = link {
        children.push_str(&link);
    }
    if children.is_empty() {
        format!("<{element}{attributes}/>")
    } else {
        format!("<{element}{attributes}>{children}</{element}>")
    }
}

fn run_xml(run: &Run, part: &mut PartDraft) -> String {
    let link = run
        .props
        .link
        .as_ref()
        .map(|link| link_xml("a:hlinkClick", link, part));
    let r_pr = run_pr("a:rPr", &run.props, link);
    if run.line_break {
        return format!("<a:br>{r_pr}</a:br>");
    }
    if let Some(field) = run.field {
        let (kind, guid) = match field {
            super::model::FieldKind::SlideNumber => {
                ("slidenum", "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}")
            },
            super::model::FieldKind::DateTime => {
                ("datetime1", "{2F2B7C7A-2B4E-4D0D-9D1E-3F9E0F5C7A11}")
            },
        };
        return format!(
            "<a:fld id=\"{guid}\" type=\"{kind}\">{r_pr}<a:t>{}</a:t></a:fld>",
            escape(&run.text)
        );
    }
    format!("<a:r>{r_pr}<a:t>{}</a:t></a:r>", escape(&run.text))
}

fn link_xml(element: &str, link: &Link, part: &mut PartDraft) -> String {
    match link {
        Link::Url(url) => {
            let id = part.relate(rt::HYPERLINK, url.clone(), true);
            format!("<{element} r:id=\"{id}\"/>")
        },
        Link::Slide(index) => {
            let id = part.relate(
                rt::SLIDE,
                format!("../slides/slide{}.xml", index + 1),
                false,
            );
            format!("<{element} r:id=\"{id}\" action=\"ppaction://hlinksldjump\"/>")
        },
        Link::NextSlide => {
            format!("<{element} r:id=\"\" action=\"ppaction://hlinkshowjump?jump=nextslide\"/>")
        },
        Link::PreviousSlide => {
            format!("<{element} r:id=\"\" action=\"ppaction://hlinkshowjump?jump=previousslide\"/>")
        },
        Link::FirstSlide => {
            format!("<{element} r:id=\"\" action=\"ppaction://hlinkshowjump?jump=firstslide\"/>")
        },
        Link::LastSlide => {
            format!("<{element} r:id=\"\" action=\"ppaction://hlinkshowjump?jump=lastslide\"/>")
        },
        Link::EndShow => {
            format!("<{element} r:id=\"\" action=\"ppaction://hlinkshowjump?jump=endshow\"/>")
        },
    }
}

fn list_style(element: &str, style: &ListStyle, sizes: &[u32; 9]) -> String {
    let mut xml = format!("<{element}>");
    for (level, default_size) in sizes.iter().enumerate() {
        let (para, run) = style
            .levels
            .get(level)
            .or_else(|| style.levels.last())
            .cloned()
            .unwrap_or_default();
        let mut run = run;
        if run.size.is_none() {
            run.size = Some(*default_size);
        }
        if run.latin.is_none() {
            run.latin = Some(if element == "p:titleStyle" {
                "+mj-lt".to_owned()
            } else {
                "+mn-lt".to_owned()
            });
        }
        if run.color.is_none() {
            run.color = Some(Color::Scheme(
                SchemeSlot::Dark1,
                litchi_core::RGBColor::new(0, 0, 0),
            ));
        }
        let mut para = para;
        para.level = 0;
        let name = format!("a:lvl{}pPr", level + 1);
        let p = para_pr(&name, &para, Some(run_pr("a:defRPr", &run, None)));
        xml.push_str(&p);
    }
    let _ = write!(xml, "</{element}>");
    xml
}

fn transition_xml(transition: Transition) -> String {
    let direction = |default: &str| -> String {
        let value = match transition.direction {
            Some(Direction::Left) => "l",
            Some(Direction::Right) => "r",
            Some(Direction::Up) => "u",
            Some(Direction::Down) => "d",
            Some(Direction::LeftUp) => "lu",
            Some(Direction::RightUp) => "ru",
            Some(Direction::LeftDown) => "ld",
            Some(Direction::RightDown) => "rd",
            _ => default,
        };
        format!(" dir=\"{value}\"")
    };
    let orientation = || match transition.direction {
        Some(Direction::Vertical) => " dir=\"vert\"",
        _ => " dir=\"horz\"",
    };
    let edge = |default: &str| -> String {
        match transition.direction {
            Some(Direction::Left | Direction::LeftUp | Direction::LeftDown) => {
                " dir=\"l\"".to_owned()
            },
            Some(Direction::Right | Direction::RightUp | Direction::RightDown) => {
                " dir=\"r\"".to_owned()
            },
            Some(Direction::Up) => " dir=\"u\"".to_owned(),
            Some(Direction::Down) => " dir=\"d\"".to_owned(),
            _ => format!(" dir=\"{default}\""),
        }
    };
    let effect = match transition.effect {
        TransitionEffect::None => String::new(),
        TransitionEffect::Fade => "<p:fade/>".to_owned(),
        TransitionEffect::Cut => "<p:cut/>".to_owned(),
        TransitionEffect::Push => format!("<p:push{}/>", edge("l")),
        TransitionEffect::Wipe => format!("<p:wipe{}/>", edge("l")),
        TransitionEffect::Split => format!(
            "<p:split orient=\"{}\" dir=\"{}\"/>",
            if transition.direction == Some(Direction::Vertical) {
                "vert"
            } else {
                "horz"
            },
            if transition.direction == Some(Direction::In) {
                "in"
            } else {
                "out"
            }
        ),
        TransitionEffect::Pull => format!("<p:pull{}/>", direction("l")),
        TransitionEffect::Cover => format!("<p:cover{}/>", direction("l")),
        TransitionEffect::RandomBar => format!("<p:randomBar{}/>", orientation()),
        TransitionEffect::Circle => "<p:circle/>".to_owned(),
        TransitionEffect::Dissolve => "<p:dissolve/>".to_owned(),
        TransitionEffect::Checker => format!("<p:checker{}/>", orientation()),
        TransitionEffect::Blinds => format!("<p:blinds{}/>", orientation()),
        TransitionEffect::Strips => format!(
            "<p:strips dir=\"{}\"/>",
            match transition.direction {
                Some(Direction::LeftUp) => "lu",
                Some(Direction::RightUp) => "ru",
                Some(Direction::RightDown) => "rd",
                _ => "ld",
            }
        ),
        TransitionEffect::Zoom => format!(
            "<p:zoom dir=\"{}\"/>",
            if transition.direction == Some(Direction::Out) {
                "out"
            } else {
                "in"
            }
        ),
        TransitionEffect::Random => "<p:random/>".to_owned(),
        TransitionEffect::Diamond => "<p:diamond/>".to_owned(),
        TransitionEffect::Plus => "<p:plus/>".to_owned(),
        TransitionEffect::Wedge => "<p:wedge/>".to_owned(),
        TransitionEffect::Wheel => "<p:wheel spokes=\"4\"/>".to_owned(),
        TransitionEffect::Newsflash => "<p:newsflash/>".to_owned(),
    };
    let speed = match transition.speed {
        Speed::Slow => "slow",
        Speed::Medium => "med",
        Speed::Fast => "fast",
    };
    let mut attributes = format!(" spd=\"{speed}\"");
    if !transition.on_click {
        attributes.push_str(" advClick=\"0\"");
    }
    if let Some(after) = transition.after_ms {
        let _ = write!(attributes, " advTm=\"{after}\"");
    }
    format!("<p:transition{attributes}>{effect}</p:transition>")
}

fn opaque_category(what: super::model::Opaque) -> Category {
    match what {
        super::model::Opaque::Chart => Category::Charts,
        super::model::Opaque::Diagram => Category::Diagrams,
        super::model::Opaque::OleObject => Category::EmbeddedObjects,
        super::model::Opaque::Media => Category::Media,
        super::model::Opaque::Other => Category::Other,
    }
}

/// A theme part for `theme`.
pub(super) fn theme_xml(theme: &Theme) -> String {
    let colors = &theme.colors;
    let hex = crate::shared::color::rgb_hex;
    let mut accents = String::new();
    for (index, accent) in colors.accent.iter().enumerate() {
        let _ = write!(
            accents,
            "<a:accent{n}><a:srgbClr val=\"{}\"/></a:accent{n}>",
            hex(*accent),
            n = index + 1
        );
    }
    let major = escape(theme.major_latin.as_deref().unwrap_or("Calibri"));
    let minor = escape(theme.minor_latin.as_deref().unwrap_or("Calibri"));
    let major_ea = escape(theme.major_east_asian.as_deref().unwrap_or(""));
    let minor_ea = escape(theme.minor_east_asian.as_deref().unwrap_or(""));
    format!(
        "{DECL}<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"{}\"><a:themeElements><a:clrScheme name=\"Converted\"><a:dk1><a:srgbClr val=\"{}\"/></a:dk1><a:lt1><a:srgbClr val=\"{}\"/></a:lt1><a:dk2><a:srgbClr val=\"{}\"/></a:dk2><a:lt2><a:srgbClr val=\"{}\"/></a:lt2>{accents}<a:hlink><a:srgbClr val=\"{}\"/></a:hlink><a:folHlink><a:srgbClr val=\"{}\"/></a:folHlink></a:clrScheme><a:fontScheme name=\"Converted\"><a:majorFont><a:latin typeface=\"{major}\"/><a:ea typeface=\"{major_ea}\"/><a:cs typeface=\"\"/></a:majorFont><a:minorFont><a:latin typeface=\"{minor}\"/><a:ea typeface=\"{minor_ea}\"/><a:cs typeface=\"\"/></a:minorFont></a:fontScheme><a:fmtScheme name=\"Office\"><a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln><a:ln w=\"25400\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln><a:ln w=\"38100\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>",
        escape(theme.name.as_deref().unwrap_or("Converted")),
        hex(colors.dark1),
        hex(colors.light1),
        hex(colors.dark2),
        hex(colors.light2),
        hex(colors.hyperlink),
        hex(colors.followed_hyperlink),
    )
}
