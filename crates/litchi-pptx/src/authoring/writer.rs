//! Writes the authoring model as a PPTX package.
//!
//! Every part is serialized in schema order and assembled into an OPC
//! package with `litchi-opc`; the package is then reopened, which validates
//! the part graph.

mod media;

use std::collections::HashMap;
use std::fmt::Write as _;

use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{BlobPart, OpcPackage, PackURI, Part as _};

use super::ClickSite;
use super::model::{
    Anchor, Arrow, ArrowHead, ArrowSize, Autofit, BodyProps, Cell, Color, Dash, Deck, Direction,
    Fill, Geometry, Image, Layout, LayoutRole, Line, Link, ListStyle, Master, MediaKind,
    PathCommand, PlaceholderKind, SchemeSlot, Shape, ShapeKind, Speed, Table, TextBody, Theme,
    Transition, TransitionEffect, Xfrm,
};
use super::tree::escape;
use crate::{Error, Result};
use litchi_drawingml::text::body::rich as dml_rich;

const NS: &str = r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main""#;
const DECL: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
const FIRST_MASTER_ID: u64 = 2_147_483_648;

fn write_error(message: impl Into<String>) -> Error {
    Error::Invalid(message.into())
}

fn uri(name: &str) -> Result<PackURI> {
    PackURI::new(name).map_err(Error::Uri)
}

/// One part being assembled, with its relationships.
pub(super) struct PartDraft {
    name: String,
    content_type: &'static str,
    body: Vec<u8>,
    field_count: u64,
    rels: Vec<(String, &'static str, String, bool)>,
}

impl PartDraft {
    fn new(name: impl Into<String>, content_type: &'static str) -> Self {
        Self {
            name: name.into(),
            content_type,
            body: Vec::new(),
            rels: Vec::new(),
            field_count: 0,
        }
    }

    /// Stable field GUID scoped by part name and XML order.
    pub(super) fn field_id(&mut self) -> String {
        use sha2::{Digest as _, Sha256};
        self.field_count += 1;
        let bytes = Sha256::new()
            .chain_update(self.name.as_bytes())
            .chain_update(self.field_count.to_le_bytes())
            .finalize();
        let mut guid = String::from("{");
        for (index, &byte) in bytes[..16].iter().enumerate() {
            if matches!(index, 4 | 6 | 8 | 10) {
                guid.push('-');
            }
            let value = match index {
                6 => (byte & 0x0f) | 0x80,
                8 => (byte & 0x3f) | 0x80,
                _ => byte,
            };
            let _ = write!(guid, "{value:02X}");
        }
        guid.push('}');
        guid
    }

    pub(super) fn hyperlink(&mut self, url: &str) -> String {
        // A legacy hyperlink can contain a literal control character. Keep its
        // octets in the URI, including when the XML attribute would normalize
        // whitespace. Existing percent escapes already identify their octets.
        let needs_escape = |ch: char| ch.is_control() || matches!(ch, '\u{fffe}' | '\u{ffff}');
        if !url.contains(needs_escape) {
            return self.relate(rt::HYPERLINK, url, true);
        }
        let mut target = String::with_capacity(url.len());
        for ch in url.chars() {
            if needs_escape(ch) {
                for byte in ch.encode_utf8(&mut [0; 4]).bytes() {
                    write!(target, "%{byte:02X}").expect("writing to a string");
                }
            } else {
                target.push(ch);
            }
        }
        self.relate(rt::HYPERLINK, target, true)
    }

    /// Adds a relationship and returns its id.
    pub(super) fn relate(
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
///
/// Pictures whose [`PictureFormat`](super::PictureFormat) a PPTX package
/// cannot hold are left out with the shapes showing them; convert them
/// beforehand. The package's only document property is the extended
/// `Application`, which names litchi as the producer; set the others with
/// [`Package::edit_metadata`](crate::Package::edit_metadata).
///
/// # Errors
///
/// Returns an error when the assembled package cannot be serialized or
/// reopened.
pub fn write(deck: &Deck) -> Result<crate::Package> {
    let opc = assemble_parts(
        deck,
        Images::Borrowed(&deck.images),
        Default::default(),
        HashMap::new(),
    )?;
    let mut bytes = Vec::new();
    opc.write_to(&mut bytes)
        .map_err(|error| write_error(error.to_string()))?;
    crate::Package::from_bytes(&bytes)
}

/// Assembles the presentation parts and relationships in memory. Callers can
/// add package-level properties before serializing the completed presentation.
///
/// # Errors
///
/// Returns an error if a part or relationship cannot be constructed.
pub fn assemble(deck: Deck) -> Result<OpcPackage> {
    assemble_with_media(deck, Default::default())
}

/// Assemble a deck whose media payloads refer to shared parts by target name.
///
/// # Errors
///
/// Returns an error if a part or relationship cannot be constructed.
pub fn assemble_with_media(deck: Deck, shared: super::MediaAssets) -> Result<OpcPackage> {
    assemble_with_tips(deck, shared, HashMap::new())
}

/// Assemble shared media and screen tips keyed by the original drawing IDs.
///
/// # Errors
/// Returns an error if a part or relationship cannot be constructed.
pub fn assemble_with_tips(
    mut deck: Deck,
    shared: super::MediaAssets,
    screen_tips: HashMap<ClickSite, String>,
) -> Result<OpcPackage> {
    let images = std::mem::take(&mut deck.images);
    assemble_parts(&deck, Images::Owned(images), shared, screen_tips)
}

enum Images<'a> {
    Borrowed(&'a [Image]),
    Owned(Vec<Image>),
}

impl Images<'_> {
    fn take(&mut self, index: usize) -> Option<Image> {
        match self {
            Self::Borrowed(images) => images.get(index).cloned(),
            Self::Owned(images) => {
                let image = images.get_mut(index)?;
                Some(Image {
                    kind: image.kind,
                    bytes: std::mem::take(&mut image.bytes),
                })
            },
        }
    }
}

fn assemble_parts<'a>(
    deck: &'a Deck,
    images: Images<'a>,
    shared: super::MediaAssets,
    screen_tips: HashMap<ClickSite, String>,
) -> Result<OpcPackage> {
    let mut writer = Writer {
        deck,
        images,
        media: HashMap::new(),
        media_parts: Vec::new(),
        shared,
        screen_tips,
        current_slide: usize::MAX,
        waves: HashMap::new(),
        action_audio: HashMap::new(),
        embedded_parts: Vec::new(),
        next_media: 1,
        next_embedded: 1,
        chart_parts: Vec::new(),
    };
    let mut parts = writer.parts()?;
    parts.append(&mut writer.chart_parts);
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
        opc.try_add_part(Box::new(BlobPart::new_shared(
            uri(&name)?,
            content_type,
            bytes.into_shared(),
        )))
        .map_err(|error| write_error(error.to_string()))?;
    }
    for (name, content_type, bytes) in std::mem::take(&mut writer.embedded_parts) {
        opc.try_add_part(Box::new(BlobPart::new(uri(&name)?, content_type, bytes)))
            .map_err(|error| write_error(error.to_string()))?;
    }
    opc.rels_mut().add_relationship(
        rt::OFFICE_DOCUMENT.to_owned(),
        "ppt/presentation.xml".to_owned(),
        "rId1".to_owned(),
        false,
    );
    // The written presentation names litchi as its producer.
    let application = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Properties \
         xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\">\
         <Application>{}</Application></Properties>",
        escape(litchi_core::producer::NAME)
    );
    opc.try_add_part(Box::new(BlobPart::new(
        uri("/docProps/app.xml")?,
        ct::OFC_EXTENDED_PROPERTIES.to_owned(),
        application.into_bytes(),
    )))
    .map_err(|error| write_error(error.to_string()))?;
    opc.rels_mut().add_relationship(
        rt::EXTENDED_PROPERTIES.to_owned(),
        "docProps/app.xml".to_owned(),
        "rId2".to_owned(),
        false,
    );
    Ok(opc)
}

struct Writer<'d> {
    deck: &'d Deck,
    images: Images<'d>,
    /// Model image index to media part name (`None` when dropped).
    media: HashMap<usize, Option<String>>,
    media_parts: Vec<(String, String, crate::media_parts::Data)>,
    shared: super::MediaAssets,
    screen_tips: HashMap<ClickSite, String>,
    current_slide: usize,
    waves: HashMap<String, usize>,
    action_audio: HashMap<String, usize>,
    embedded_parts: Vec<(String, String, Vec<u8>)>,
    next_media: usize,
    next_embedded: usize,
    chart_parts: Vec<PartDraft>,
}

impl Writer<'_> {
    fn parts(&mut self) -> Result<Vec<PartDraft>> {
        let deck = self.deck;
        let mut parts = Vec::new();
        let mut presentation = PartDraft::new("/ppt/presentation.xml", ct::PML_PRESENTATION_MAIN);

        // Masters, their themes and layouts.
        let mut master_ids = String::new();
        let mut layout_parts: Vec<Vec<String>> = Vec::new();
        let mut layout_number = 1usize;
        let mut next_id = FIRST_MASTER_ID;
        let default_master;
        let masters = if deck.masters.is_empty() {
            default_master = Master::default();
            std::slice::from_ref(&default_master)
        } else {
            &deck.masters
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
            let blank_layout;
            let layouts = if master.layouts.is_empty() {
                blank_layout = Layout {
                    name: Some("Blank".to_owned()),
                    role: LayoutRole::Blank,
                    shapes: Vec::new(),
                    background: None,
                    hide_master_shapes: false,
                };
                std::slice::from_ref(&blank_layout)
            } else {
                &master.layouts
            };
            let master_id = next_id;
            next_id += 1;
            let mut layout_ids = String::new();
            let mut names = Vec::new();
            for layout in layouts {
                let name = format!("/ppt/slideLayouts/slideLayout{layout_number}.xml");
                layout_number += 1;
                let mut part = PartDraft::new(name.clone(), ct::PML_SLIDE_LAYOUT);
                part.relate(
                    rt::SLIDE_MASTER,
                    format!("../slideMasters/slideMaster{number}.xml"),
                    false,
                );
                let tree = self.tree(&layout.shapes, &mut part)?;
                let background = self.background(layout.background.as_ref(), &mut part)?;
                part.body = format!(
                    "{DECL}<p:sldLayout {NS} type=\"{}\" preserve=\"1\"{}><p:cSld name=\"{}\">{background}<p:spTree>{}{tree}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>",
                    layout_type(layout.role),
                    master_visibility(layout.hide_master_shapes),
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
            let tree = self.tree(&master.shapes, &mut master_part)?;
            let background = match self.background(master.background.as_ref(), &mut master_part)? {
                text if text.is_empty() => {
                    "<p:bg><p:bgRef idx=\"1001\"><a:schemeClr val=\"bg1\"/></p:bgRef></p:bg>"
                        .to_owned()
                },
                text => text,
            };
            master_part.body = format!(
                "{DECL}<p:sldMaster {NS}><p:cSld>{background}<p:spTree>{}{tree}</p:spTree></p:cSld>{CLR_MAP}<p:sldLayoutIdLst>{layout_ids}</p:sldLayoutIdLst>{}<p:txStyles>{}{}{}</p:txStyles></p:sldMaster>",
                group_header(),
                header_footer(master.header_footer),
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

        let has_notes =
            deck.notes_master.is_some() || deck.slides.iter().any(|slide| slide.notes.is_some());
        let mut print_refs = String::new();
        for (tag, content_type, rel_type, master) in [
            (
                "notesMaster",
                ct::PML_NOTES_MASTER,
                rt::NOTES_MASTER,
                deck.notes_master.as_ref(),
            ),
            (
                "handoutMaster",
                ct::PML_HANDOUT_MASTER,
                rt::HANDOUT_MASTER,
                deck.handout_master.as_ref(),
            ),
        ] {
            if master.is_none() && !(tag == "notesMaster" && has_notes) {
                continue;
            }
            let theme_number = masters.len() + 1 + usize::from(tag == "handoutMaster" && has_notes);
            let mut theme =
                PartDraft::new(format!("/ppt/theme/theme{theme_number}.xml"), ct::OFC_THEME);
            theme.body = theme_xml(master.map_or(&deck.theme, |m| &m.theme)).into_bytes();
            parts.push(theme);
            let path = format!("{tag}s/{tag}1.xml");
            let mut part = PartDraft::new(format!("/ppt/{path}"), content_type);
            part.relate(
                rt::THEME,
                format!("../theme/theme{theme_number}.xml"),
                false,
            );
            let (tree, background, flags) = match master {
                Some(master) => (
                    self.tree(&master.shapes, &mut part)?,
                    self.background(master.background.as_ref(), &mut part)?,
                    header_footer(master.header_footer),
                ),
                None => (
                    notes_placeholder(
                        2,
                        None,
                        &Xfrm {
                            x: 685_800,
                            y: 4_343_400,
                            cx: 5_486_400,
                            cy: 4_114_800,
                            ..Xfrm::default()
                        },
                    ),
                    String::new(),
                    String::new(),
                ),
            };
            part.body = format!("{DECL}<p:{tag} {NS}><p:cSld>{background}<p:spTree>{}{tree}</p:spTree></p:cSld>{CLR_MAP}{flags}</p:{tag}>", group_header()).into_bytes();
            parts.push(part);
            let id = presentation.relate(rel_type, path, false);
            let _ = write!(
                print_refs,
                "<p:{tag}IdLst><p:{tag}Id r:id=\"{id}\"/></p:{tag}IdLst>"
            );
        }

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
            self.current_slide = index;
            let mut tree = self.tree(&slide.shapes, &mut part)?;
            let background = self.background(slide.background.as_ref(), &mut part)?;
            let mut transition = slide.transition.map(transition_xml).unwrap_or_default();
            self.write_cues(0, &mut transition, &mut part);
            let timing = slide
                .timing
                .as_ref()
                .map(|sequence| {
                    sequence
                        .to_xml(crate::animations::Limits::DEFAULT)
                        .map_err(|error| write_error(error.to_string()))
                })
                .transpose()?
                .unwrap_or_default();
            if let Some(notes) = &slide.notes {
                let notes_name = format!("/ppt/notesSlides/notesSlide{number}.xml");
                let mut notes_part = PartDraft::new(notes_name, ct::PML_NOTES_SLIDE);
                notes_part.relate(rt::NOTES_MASTER, "../notesMasters/notesMaster1.xml", false);
                notes_part.relate(rt::SLIDE, format!("../slides/slide{number}.xml"), false);
                let body = self.text_body(notes, &mut notes_part, "p:txBody", None)?;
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
            // Reuse the shape-tree allocation, which can hold many megabytes
            // of geometry on an imported slide.
            let prefix = format!(
                "{DECL}<p:sld {NS}{}{}><p:cSld>{background}<p:spTree>{}",
                master_visibility(slide.hide_master_shapes),
                if slide.hidden { " show=\"0\"" } else { "" },
                group_header()
            );
            let suffix = format!(
                "</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{transition}{timing}</p:sld>"
            );
            tree.reserve(prefix.len() + suffix.len());
            tree.insert_str(0, &prefix);
            tree.push_str(&suffix);
            part.body = tree.into_bytes();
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
                    "{DECL}<p:viewPr {NS}><p:normalViewPr><p:restoredLeft sz=\"15620\"/><p:restoredTop sz=\"94660\"/></p:normalViewPr><p:gridSpacing cx=\"76200\" cy=\"76200\"/></p:viewPr>"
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
            "{DECL}<p:presentation {NS} saveSubsetFonts=\"1\"{}><p:sldMasterIdLst>{master_ids}</p:sldMasterIdLst>{print_refs}{}<p:sldSz cx=\"{}\" cy=\"{}\"/><p:notesSz cx=\"{notes_cx}\" cy=\"{notes_cy}\"/>{shows}{}</p:presentation>",
            if deck.first_slide_number > 1 { format!(" firstSlideNum=\"{}\"", deck.first_slide_number) } else { String::new() },
            if slide_ids.is_empty() { String::new() } else { format!("<p:sldIdLst>{slide_ids}</p:sldIdLst>") },
            deck.width.clamp(914_400, 51_206_400),
            deck.height.clamp(914_400, 51_206_400),
            list_style("p:defaultTextStyle", &ListStyle::default(), &OTHER_SIZES),
        )
        .into_bytes();
        parts.insert(0, presentation);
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

    fn tree(&mut self, shapes: &[Shape], part: &mut PartDraft) -> Result<String> {
        let mut xml = String::new();
        let mut ids = IdAllocator::default();
        for shape in shapes {
            self.shape(shape, part, &mut ids, &mut xml)?;
        }
        Ok(xml)
    }

    fn media(&mut self, image: usize) -> Option<String> {
        if let Some(known) = self.media.get(&image) {
            return known.clone();
        }
        let Image { bytes, kind } = self.images.take(image)?;
        let name = kind
            .part()
            .filter(|_| !bytes.is_empty())
            .map(|(extension, content_type)| {
                let name = format!("/ppt/media/image{}.{extension}", self.next_media);
                self.next_media += 1;
                self.media_parts
                    .push((name.clone(), content_type.to_owned(), bytes.into()));
                name
            });
        self.media.insert(image, name.clone());
        name
    }

    fn embedded_rel(
        &mut self,
        payload: &super::model::OpaquePayload,
        part: &mut PartDraft,
    ) -> String {
        let name = format!("/ppt/embeddings/oleObject{}.bin", self.next_embedded);
        self.next_embedded += 1;
        self.embedded_parts.push((
            name.clone(),
            payload.content_type.clone(),
            payload.bytes.clone(),
        ));
        part.relate(
            rt::OLE_OBJECT,
            format!("../embeddings/{}", file_name(&name)),
            false,
        )
    }

    fn image_rel(&mut self, image: usize, part: &mut PartDraft) -> Result<Option<String>> {
        Ok(self
            .media(image)
            .map(|name| part.relate(rt::IMAGE, format!("../media/{}", file_name(&name)), false)))
    }

    #[allow(clippy::too_many_lines, reason = "one serializer per shape family")]
    fn shape(
        &mut self,
        shape: &Shape,
        part: &mut PartDraft,
        ids: &mut IdAllocator,
        xml: &mut String,
    ) -> Result<()> {
        let id = ids.take(shape.id);
        let name = shape.name.clone().unwrap_or_else(|| format!("Shape {id}"));
        let site = ClickSite::shape(self.current_slide, shape.id);
        let mut click = match &shape.click {
            Some(link) => link_xml(link, part, self.screen_tips.get(&site)),
            None if matches!(&shape.kind, ShapeKind::Opaque {
                what: super::model::Opaque::Media, payload: Some(payload), ..
            } if payload.media_kind == Some(MediaKind::Audio)) =>
            {
                r#"<a:hlinkClick r:id="" action="ppaction://media"/>"#.to_owned()
            },
            None => String::new(),
        };
        if shape.id != 0 {
            self.write_cues(shape.id, &mut click, part);
        }
        let mut c_nv_pr = format!(
            "<p:cNvPr id=\"{id}\" name=\"{}\"{}{}",
            escape(&name),
            shape
                .description
                .as_deref()
                .map(|text| format!(" descr=\"{}\"", escape(text)))
                .unwrap_or_default(),
            if shape.hidden { " hidden=\"1\"" } else { "" }
        );
        if click.is_empty() {
            c_nv_pr.push_str("/>");
        } else {
            let _ = write!(c_nv_pr, ">{click}</p:cNvPr>");
        }
        let placeholder = shape.placeholder.map(placeholder_xml).unwrap_or_default();
        let nv_pr = if placeholder.is_empty() {
            "<p:nvPr/>".to_owned()
        } else {
            format!("<p:nvPr>{placeholder}</p:nvPr>")
        };
        match &shape.kind {
            ShapeKind::Shape { text_box } => {
                let sp_pr = self.sp_pr(shape, part)?;
                let text = match &shape.text {
                    Some(body) => self.text_body(body, part, "p:txBody", Some(site))?,
                    None if *text_box || shape.placeholder.is_some() => empty_body(),
                    None => String::new(),
                };
                let text = match shape.equation.as_deref() {
                    Some(omml) => append_equation(text, omml),
                    None => text,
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
            },
            ShapeKind::Picture { image, crop } => {
                let Some(rel) = self.image_rel(image.0, part)? else {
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
                        preset: super::model::Preset::Rect,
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
                let _ = write!(
                    xml,
                    "<p:grpSp><p:nvGrpSpPr>{c_nv_pr}<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm{}><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/><a:chOff x=\"{}\" y=\"{}\"/><a:chExt cx=\"{}\" cy=\"{}\"/></a:xfrm></p:grpSpPr>",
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
                for child_shape in children {
                    self.shape(child_shape, part, ids, xml)?;
                }
                xml.push_str("</p:grpSp>");
            },
            ShapeKind::Chart(spec) => {
                use super::chart::Binding;
                if spec.variant().kind.is_extended() {
                    return Err(write_error(
                        "a classic chart frame requires a classic DrawingML chart family",
                    ));
                }
                let bound;
                let spec = if matches!(spec.binding(), Binding::Sheet {sheet,row:0,column:0} if sheet == "Sheet1")
                {
                    spec.as_ref()
                } else {
                    bound = spec.as_ref().clone().with_binding(Binding::sheet("Sheet1"));
                    &bound
                };
                let number = self.chart_parts.len() + 1;
                let name = format!("chart{number}.xml");
                let mut chart = PartDraft::new(format!("/ppt/charts/{name}"), ct::DML_CHART);
                let workbook_name = format!("Microsoft_Excel_Worksheet{number}.xlsx");
                let workbook = crate::presentation::embedded::excel::Workbook::from_spec(spec)?;
                self.embedded_parts.push((
                    format!("/ppt/embeddings/{workbook_name}"),
                    ct::SML_SHEET.to_owned(),
                    workbook.into_bytes(),
                ));
                let data =
                    chart.relate(rt::PACKAGE, format!("../embeddings/{workbook_name}"), false);
                chart.body = super::chart_part::xml(spec, &data)?;
                self.chart_parts.push(chart);
                let rel = part.relate(rt::CHART, format!("../charts/{name}"), false);
                let frame = shape.xfrm.unwrap_or_default();
                let _ = write!(
                    xml,
                    "<p:graphicFrame><p:nvGraphicFramePr>{c_nv_pr}<p:cNvGraphicFramePr/><p:nvPr>{placeholder}</p:nvPr></p:nvGraphicFramePr><p:xfrm{}><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/></p:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"{rel}\"/></a:graphicData></a:graphic></p:graphicFrame>",
                    xfrm_attributes(&frame),
                    frame.x,
                    frame.y,
                    frame.cx.max(0),
                    frame.cy.max(0)
                );
            },
            ShapeKind::Table(table) => {
                let xfrm = shape.xfrm.unwrap_or_default();
                let body = self.table(table, part, site)?;
                let _ = write!(
                    xml,
                    "<p:graphicFrame><p:nvGraphicFramePr>{c_nv_pr}<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp=\"1\"/></p:cNvGraphicFramePr>{nv_pr}</p:nvGraphicFramePr><p:xfrm><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/></p:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\">{body}</a:graphicData></a:graphic></p:graphicFrame>",
                    xfrm.x,
                    xfrm.y,
                    xfrm.cx.max(0),
                    xfrm.cy.max(0)
                );
            },
            ShapeKind::Opaque {
                what,
                fallback,
                payload,
            } => {
                let equation_fallback = shape.equation.is_some()
                    && *what == super::model::Opaque::OleObject
                    && payload.is_some();
                if let Some(omml) = &shape.equation {
                    if equation_fallback {
                        xml.push_str(r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">"#);
                    }
                    let sp_pr = self.sp_pr(shape, part)?;
                    let text = append_equation(empty_body(), omml);
                    let _ = write!(
                        xml,
                        "<p:sp><p:nvSpPr>{c_nv_pr}<p:cNvSpPr/>{nv_pr}</p:nvSpPr>{sp_pr}{text}</p:sp>"
                    );
                    if !equation_fallback {
                        return Ok(());
                    }
                    xml.push_str("</mc:Choice><mc:Fallback>");
                }
                let frame = shape.xfrm.unwrap_or_default();
                if *what == super::model::Opaque::OleObject
                    && let Some(payload) = payload
                {
                    let rel = self.embedded_rel(payload, part);
                    let prog = shape
                        .ole_program
                        .as_deref()
                        .map(|p| format!(" progId=\"{}\"", escape(p)))
                        .unwrap_or_default();
                    let icon = if shape.ole_icon {
                        " showAsIcon=\"1\""
                    } else {
                        ""
                    };
                    let mut preview = String::new();
                    if let Some(image) = fallback {
                        let mut picture = Shape::new(
                            0,
                            ShapeKind::Picture {
                                image: *image,
                                crop: super::model::Crop::default(),
                            },
                        );
                        picture.xfrm = shape.xfrm;
                        self.shape(&picture, part, ids, &mut preview)?;
                    }
                    let _ = write!(
                        xml,
                        "<p:graphicFrame><p:nvGraphicFramePr>{c_nv_pr}<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp=\"1\"/></p:cNvGraphicFramePr>{nv_pr}</p:nvGraphicFramePr><p:xfrm{}><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/></p:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/presentationml/2006/ole\"><p:oleObj r:id=\"{rel}\"{prog}{icon} imgW=\"{cx}\" imgH=\"{cy}\"><p:embed/>{preview}</p:oleObj></a:graphicData></a:graphic></p:graphicFrame>",
                        xfrm_attributes(&frame),
                        frame.x,
                        frame.y,
                        frame.cx.max(0),
                        frame.cy.max(0),
                        cx = frame.cx.max(0),
                        cy = frame.cy.max(0)
                    );
                    if equation_fallback {
                        xml.push_str("</mc:Fallback></mc:AlternateContent>");
                    }
                    return Ok(());
                }
                if *what == super::model::Opaque::Media {
                    if let Some(payload) = payload
                        && let Some(kind) = payload.media_kind
                    {
                        let media = self.media_xml(payload, kind, part);
                        let poster = match fallback {
                            Some(image) => self.image_rel(image.0, part)?.map(|id| {
                                format!(
                                    "<a:blip r:embed=\"{id}\"/><a:stretch><a:fillRect/></a:stretch>"
                                )
                            }).unwrap_or_default(),
                            None => String::new(),
                        };
                        let sp_pr = self.sp_pr(shape, part)?;
                        let _ = write!(
                            xml,
                            "<p:pic><p:nvPicPr>{c_nv_pr}<p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr><p:nvPr>{media}</p:nvPr></p:nvPicPr><p:blipFill>{poster}</p:blipFill>{sp_pr}</p:pic>"
                        );
                        return Ok(());
                    }
                }
                if let Some(image) = fallback {
                    let mut picture = shape.clone();
                    picture.kind = ShapeKind::Picture {
                        image: *image,
                        crop: super::model::Crop::default(),
                    };
                    picture.placeholder = None;
                    self.shape(&picture, part, ids, xml)?;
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
            Some(Geometry::Preset { preset, adjust }) if adjust.is_empty() => {
                let _ = write!(xml, "<a:prstGeom prst=\"{}\"/>", preset.token());
            },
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
                xml.push_str("<a:custGeom><a:rect l=\"0\" t=\"0\" r=\"r\" b=\"b\"/><a:pathLst>");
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
            Fill::Picture(image) => match self.image_rel(image.0, part)? {
                Some(rel) => format!(
                    "<a:blipFill dpi=\"0\" rotWithShape=\"1\"><a:blip r:embed=\"{rel}\"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill>"
                ),
                None => "<a:noFill/>".to_owned(),
            },
        })
    }

    fn table(&mut self, table: &Table, part: &mut PartDraft, site: ClickSite) -> Result<String> {
        let mut xml = String::from("<a:tbl><a:tblPr firstRow=\"1\" bandRow=\"1\"/><a:tblGrid>");
        for width in &table.columns {
            let _ = write!(xml, "<a:gridCol w=\"{}\"/>", width.max(&0));
        }
        xml.push_str("</a:tblGrid>");
        let columns = table.columns.len();
        for (row, (height, cells)) in table.rows.iter().enumerate() {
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
                    self.text_body(
                        &cell.text,
                        part,
                        "a:txBody",
                        Some(ClickSite {
                            cell: Some((row, column)),
                            ..site
                        }),
                    )?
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
        site: Option<ClickSite>,
    ) -> Result<String> {
        let mut xml = format!("<{element}>{}<a:lstStyle/>", body_pr(&body.props));
        if body.paragraphs.is_empty() {
            xml.push_str("<a:p><a:endParaRPr lang=\"en-US\"/></a:p>");
        }
        for (p, paragraph) in body.paragraphs.iter().enumerate() {
            let mut converted = super::text::paragraph(paragraph, part);
            if let Some(site) = site
                && !self.screen_tips.is_empty()
            {
                for (r, run) in converted.runs.iter_mut().enumerate() {
                    if let Some(link) = &mut run.properties.hyperlink {
                        link.tooltip = self
                            .screen_tips
                            .get(&ClickSite {
                                run: Some((p, r)),
                                ..site
                            })
                            .cloned();
                    }
                }
            }
            let _ = dml_rich::write_paragraphs(&mut xml, std::slice::from_ref(&converted));
        }
        let _ = write!(xml, "</{element}>");
        Ok(xml)
    }
}

fn append_equation(mut body: String, omml: &str) -> String {
    let math = format!(
        "<a14:m xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\">{omml}</a14:m>"
    );
    if let Some(end) = body.rfind("</a:p>") {
        let start = body[..end].rfind("</a:p>").unwrap_or(0);
        let position = body[start..end]
            .find("<a:endParaRPr")
            .map_or(end, |offset| start + offset);
        body.insert_str(position, &math);
    }
    body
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

fn master_visibility(hidden: bool) -> &'static str {
    if hidden { " showMasterSp=\"0\"" } else { "" }
}

fn header_footer(flags: Option<super::model::HeaderFooter>) -> String {
    flags.map_or_else(String::new, |hf| {
        format!(
            "<p:hf dt=\"{}\" hdr=\"{}\" ftr=\"{}\" sldNum=\"{}\"/>",
            u8::from(hf.date),
            u8::from(hf.header),
            u8::from(hf.footer),
            u8::from(hf.number)
        )
    })
}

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
        _ => "cust",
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
        PlaceholderKind::Header => Some(13),
        PlaceholderKind::SlideImage => Some(2),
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
        Color::Rgb(rgb) => format!("<a:srgbClr val=\"{}\">{alpha}</a:srgbClr>", rgb_hex(rgb)),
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
    if props.warp.is_none() && props.autofit.is_none() {
        xml.push_str("/>");
        return xml;
    }
    xml.push('>');
    if let Some(warp) = props.warp {
        use super::model::TextPreset;
        let two = matches!(
            warp.preset,
            TextPreset::ArchUpPour
                | TextPreset::ArchDownPour
                | TextPreset::CirclePour
                | TextPreset::ButtonPour
                | TextPreset::Wave1
                | TextPreset::Wave2
                | TextPreset::DoubleWave1
                | TextPreset::Wave4
        );
        let _ = write!(
            xml,
            "<a:prstTxWarp prst=\"{}\"><a:avLst>",
            warp.preset.token()
        );
        for (name, value) in [if two { "adj1" } else { "adj" }, "adj2"]
            .into_iter()
            .zip(warp.adjustments)
        {
            if let Some(value) = value {
                let _ = write!(xml, "<a:gd name=\"{name}\" fmla=\"val {value}\"/>");
            }
        }
        xml.push_str("</a:avLst></a:prstTxWarp>");
    }
    match props.autofit {
        Some(Autofit::None) => xml.push_str("<a:noAutofit/>"),
        Some(Autofit::Normal) => xml.push_str("<a:normAutofit/>"),
        Some(Autofit::Shape) => xml.push_str("<a:spAutoFit/>"),
        None => {},
    }
    xml.push_str("</a:bodyPr>");
    xml
}

fn link_xml(link: &Link, part: &mut PartDraft, tip: Option<&String>) -> String {
    let link = super::text::hyperlink(link, part);
    let id =
        litchi_drawingml::text::body::raw::hyperlink_relationship_id(&link).unwrap_or_default();
    let mut xml = format!(r#"<a:hlinkClick r:id="{id}""#);
    if let Some(action) = link.action {
        let _ = write!(xml, r#" action="{action}""#);
    }
    if let Some(tip) = tip {
        let _ = write!(xml, r#" tooltip="{}""#, escape(tip));
    }
    xml.push_str("/>");
    xml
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
        let mut properties = super::text::paragraph_properties(&para);
        properties.default_run = Some(Box::new(super::text::run_properties(&run, None)));
        let name = format!("a:lvl{}pPr", level + 1);
        let _ = dml_rich::write_paragraph_properties(&mut xml, &name, &properties);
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

/// A theme part for `theme`.
pub(super) fn theme_xml(theme: &Theme) -> String {
    let colors = &theme.colors;
    let hex = rgb_hex;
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

/// `RRGGBB`, upper case.
fn rgb_hex(color: litchi_core::RGBColor) -> String {
    format!("{:02X}{:02X}{:02X}", color.r, color.g, color.b)
}
