//! Locate PowerPoint's graphic frames before compatibility processing
//! replaces them with pictures or groups. Keep offsets only while editing.
pub(crate) use super::codec::{MAIN, SLIDE_NS};
use super::codec::{MC, SECTION_NS, SUMMARY_NS};
use crate::{
    Error, Result,
    model3d::{Frame as ModelFrame, GRAPHIC_URI},
};
use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{
    NsReader,
    events::Event,
    name::{Namespace, ResolveResult},
};
use std::ops::Range;

pub(crate) fn properties_namespace(uri: &[u8]) -> bool {
    [MAIN, SLIDE_NS, SECTION_NS, SUMMARY_NS]
        .iter()
        .any(|ns| uri == ns.as_bytes())
}

/// A zoom frame paired with its picture or group fallback by shape ID.
#[derive(Clone, Debug, Default)]
pub struct Frame {
    /// The fallback's nonvisual shape identifier.
    pub id: u32,
    /// `slide`, `section` or `summary`.
    pub kind: &'static str,
    /// Target presentation slide ID, independent of the slide order.
    pub target: Option<u32>,
    /// Whether to return to the parent after playing a slide zoom.
    pub return_to_parent: Option<bool>,
    /// Transition time in milliseconds.
    pub transition_ms: Option<u32>,
    /// Graphic frame name.
    pub name: String,
    /// Position and extent of the graphic frame in EMUs.
    pub bounds: [i64; 4],
}

/// New or replacement values. Unspecified fields retain their original values.
#[derive(Debug, Default)]
pub struct Change {
    /// Zero-based slide position.
    pub target: Option<usize>,
    /// Horizontal and vertical position, width and height, in EMUs.
    pub bounds: [Option<i64>; 4],
    /// Frame name.
    pub name: Option<String>,
    /// Return to the parent slide.
    pub return_to_parent: Option<bool>,
    /// Transition duration in milliseconds.
    pub transition_ms: Option<u32>,
}

#[derive(Clone, Copy, PartialEq)]
pub(crate) enum Tag {
    Root,
    Slide,
    Common,
    Tree,
    Block,
    Choice,
    Frame,
    NonVisual,
    Name,
    Transform,
    Offset,
    Extent,
    Graphic,
    Data,
    Model,
    Translation,
    Units,
    Center,
    Camera,
    Viewport,
    Position,
    Rotation,
    Zoom,
    Object,
    Props,
    Preview,
    PreviewFill,
    PictureFill,
    PreviewImage,
    PictureImage,
    Fallback,
    Picture,
    PicNonVisual,
    PicName,
    Click,
    PicProps,
    PicTransform,
    PicOffset,
    PicExtent,
    InnerTransform,
    InnerExtent,
    Other,
}

#[derive(Default)]
pub(crate) struct Site {
    pub frame: Frame,
    pub model: Option<ModelFrame>,
    pub model_key: Vec<u8>,
    pub rotation_at: Option<usize>,
    pub block: Range<usize>,
    pub tags: Vec<(Tag, Range<usize>)>,
    pub link_key: Vec<u8>,
    pub image_keys: [Vec<u8>; 2],
    pub cover: bool,
    pub ambiguous: bool,
    pub creation: Option<u32>,
}

pub(crate) type Located = (Frame, Option<ModelFrame>);

pub(crate) struct Frames {
    items: Box<[Located]>,
    by_id: Vec<usize>,
}

impl Frames {
    pub(crate) fn find(&self, id: u32) -> Option<&Located> {
        let i = self
            .by_id
            .binary_search_by_key(&id, |&i| self.items[i].0.id)
            .ok()?;
        self.items.get(self.by_id[i])
    }
}

pub(crate) fn list(xml: &[u8]) -> Frames {
    let mut frames = Vec::new();
    let _ = scan_frames(xml, true, &mut |s| {
        frames.push((s.frame, s.model));
        Ok(())
    });
    // Keep the large model and zoom records stationary.
    let mut by_id: Vec<_> = (0..frames.len()).collect();
    litchi_core::private::sort_by_key(&mut by_id, |&i| frames[i].0.id);
    Frames {
        items: frames.into_boxed_slice(),
        by_id,
    }
}

pub(crate) fn scan(xml: &[u8], visit: &mut dyn FnMut(Site) -> Result<()>) -> Result<()> {
    scan_frames(xml, false, visit)
}

// A dump or whole-frame removal can meet a zoom among the children of a
// group. Position edits require top-level coordinates.
pub(crate) fn scan_frames(
    xml: &[u8],
    grouped: bool,
    visit: &mut dyn FnMut(Site) -> Result<()>,
) -> Result<()> {
    use Tag::*;
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let mut stack = vec![Root];
    let mut site = Site::default();
    let mut choice_id = None;
    let mut description = None;
    let mut model_choice = false;
    let invalid = || Error::Invalid("malformed zoom frame".into());
    loop {
        let start = origin
            .offset(reader.buffer_position())
            .ok_or_else(invalid)?;
        let event = reader.read_event().map_err(|e| Error::Xml(e.to_string()))?;
        let end = origin
            .offset(reader.buffer_position())
            .ok_or_else(invalid)?;
        let empty = matches!(event, Event::Empty(_));
        let e = match event {
            Event::Start(e) | Event::Empty(e) => e,
            Event::End(_) => {
                let closed = stack.pop();
                if let Some(model) = &mut site.model {
                    match closed {
                        Some(PreviewFill) => model.lighting.start = end,
                        Some(Model) => model.lighting.end = start,
                        _ => {},
                    }
                }
                if closed == Some(Translation) && site.rotation_at.is_none() {
                    site.rotation_at = Some(start);
                }
                if closed == Some(Block) && !site.frame.kind.is_empty() && site.frame.id != 0 {
                    site.block.end = end;
                    site.ambiguous |= choice_id != Some(site.frame.id)
                        || site.frame.bounds[2..].iter().any(|v| *v <= 0)
                        || !site.tags.iter().any(|(tag, _)| *tag == Offset)
                        || (site.frame.kind == "slide"
                            && (!site.tags.iter().any(|(tag, _)| *tag == PicProps)
                                || site.frame.target.is_none()
                                || site.frame.return_to_parent.is_none()
                                || site.frame.transition_ms.is_none()));
                    if let Some(model) = &mut site.model {
                        model.ambiguous = site.ambiguous;
                    }
                    visit(std::mem::take(&mut site))?;
                }
                continue;
            },
            Event::Eof => return Ok(()),
            _ => continue,
        };
        let (ns, local) = reader.resolver().resolve_element(e.name());
        let ns = match ns {
            ResolveResult::Bound(Namespace(b)) => std::str::from_utf8(b).unwrap_or_default(),
            _ => "",
        };
        let attr = |key: &[u8]| {
            e.checked_attributes().find_map(|a| {
                let a = a.ok()?;
                (a.key.as_ref() == key)
                    .then(|| {
                        a.normalized_value(quick_xml::XmlVersion::Implicit1_0)
                            .ok()
                            .map(|v| v.into_owned())
                    })
                    .flatten()
            })
        };
        let number = |key: &[u8]| attr(key)?.parse::<u32>().ok();
        let coordinate = |key: &[u8], bad: &mut bool| {
            attr(key).and_then(|v| v.parse().ok()).unwrap_or_else(|| {
                *bad = true;
                0
            })
        };
        let f = &mut site.frame;
        let tag = match (*stack.last().ok_or_else(invalid)?, ns, local.as_ref()) {
            (Root, super::codec::PML | super::codec::PML_STRICT, b"sld") => Slide,
            (Slide, super::codec::PML | super::codec::PML_STRICT, b"cSld") => Common,
            (Common, super::codec::PML | super::codec::PML_STRICT, b"spTree") => Tree,
            (Tree, super::codec::PML | super::codec::PML_STRICT, b"grpSp") if grouped => Tree,
            (Tree, MC, b"AlternateContent") => {
                site = Site::default();
                site.block.start = start;
                choice_id = None;
                description = None;
                model_choice = false;
                Block
            },
            (Block, MC, b"Choice") => {
                site.ambiguous |= attr(b"Requires").is_none_or(|requires| {
                    model_choice = crate::opened::expanded::binds_as_spelled(
                        reader.resolver(),
                        requires.trim().as_bytes(),
                        GRAPHIC_URI.as_bytes(),
                    );
                    !model_choice
                        && !crate::opened::expanded::binds_as_spelled(
                            reader.resolver(),
                            requires.trim().as_bytes(),
                            SLIDE_NS.as_bytes(),
                        )
                });
                Choice
            },
            (Block, MC, b"Fallback") => Fallback,
            (Data, GRAPHIC_URI, b"model3d") => {
                f.kind = "model3d";
                site.ambiguous |= !model_choice;
                site.model = Some(ModelFrame {
                    alt: description.take(),
                    rotation: [Some(0); 3],
                    ..ModelFrame::default()
                });
                Model
            },
            (Model, GRAPHIC_URI, b"spPr") => Preview,
            (Model, GRAPHIC_URI, b"raster") => {
                if let Some(model) = &mut site.model {
                    model.transform.end = start;
                }
                PreviewFill
            },
            (PreviewFill, GRAPHIC_URI, b"blip") => PreviewImage,
            (Model, GRAPHIC_URI, b"trans") => Translation,
            (Translation, GRAPHIC_URI, b"meterPerModelUnit") => Units,
            (Translation, GRAPHIC_URI, b"preTrans") => Center,
            (Model, GRAPHIC_URI, b"objViewport") => {
                if let Some(model) = &mut site.model {
                    model.viewport = attr(b"viewportSz")
                        .and_then(|s| s.parse().ok())
                        .filter(|v| *v > 0);
                }
                Viewport
            },
            (Model, GRAPHIC_URI, b"camera") => {
                if let Some(model) = &mut site.model {
                    model.transform.start = start;
                }
                Camera
            },
            (Camera, GRAPHIC_URI, b"pos") => Position,
            (Translation, GRAPHIC_URI, b"postTrans") => {
                site.rotation_at = Some(start);
                Other
            },
            (Translation, GRAPHIC_URI, b"rot") => {
                if let Some(model) = &mut site.model {
                    model.rotation =
                        [b"ax", b"ay", b"az"].map(|k| attr(k).map_or(Some(0), |v| v.parse().ok()));
                }
                Rotation
            },
            (Data, SLIDE_NS, b"sldZm") => {
                site.ambiguous |= model_choice;
                f.kind = "slide";
                Zoom
            },
            (Data, SECTION_NS, b"sectionZm") => {
                f.kind = "section";
                Zoom
            },
            (Data, SUMMARY_NS, b"summaryZm") => {
                f.kind = "summary";
                Zoom
            },
            (Zoom, SLIDE_NS, b"sldZmObj") => {
                f.target = number(b"sldId");
                site.creation = number(b"cId");
                Object
            },
            (Object, SLIDE_NS | MAIN, b"zmPr") => {
                site.cover = attr(b"imageType").as_deref() == Some("cover");
                f.return_to_parent = litchi_drawingml::lexical::boolean(
                    attr(b"returnToParent").as_deref().unwrap_or("true"),
                );
                f.transition_ms = attr(b"transitionDur").map_or(Some(1000), |s| {
                    crate::time::Offset::parse(&s).ok()?.as_str().parse().ok()
                });
                Props
            },
            (Props, MAIN | SLIDE_NS, b"spPr") => Preview,
            (Props, MAIN | SLIDE_NS, b"blipFill") => PreviewFill,
            (parent, super::codec::PML | super::codec::PML_STRICT, local) => {
                match (parent, local) {
                    (Choice, b"graphicFrame") => Frame,
                    (Frame, b"nvGraphicFramePr") => NonVisual,
                    (NonVisual, b"cNvPr") => {
                        choice_id = number(b"id");
                        if model_choice {
                            description = attr(b"descr");
                        }
                        f.name = attr(b"name").unwrap_or_default();
                        Name
                    },
                    (Frame, b"xfrm") => Transform,
                    (Fallback, b"pic" | b"grpSp") => Picture,
                    (Picture, b"nvPicPr" | b"nvGrpSpPr") => PicNonVisual,
                    (PicNonVisual, b"cNvPr") => {
                        f.id = number(b"id").unwrap_or_default();
                        if let Some(model) = &mut site.model
                            && model.alt.is_none()
                        {
                            model.alt = attr(b"descr");
                        }
                        PicName
                    },
                    (Picture, b"spPr") => PicProps,
                    (Picture, b"blipFill") => PictureFill,
                    _ => Other,
                }
            },
            (parent, super::codec::DML | super::codec::DML_STRICT, local) => {
                match (parent, local) {
                    (Frame, b"graphic") => Graphic,
                    (Graphic, b"graphicData") => {
                        site.ambiguous |= attr(b"uri").as_deref()
                            != Some(if model_choice { GRAPHIC_URI } else { SLIDE_NS });
                        Data
                    },
                    (Transform, b"off") => {
                        f.bounds[0] = coordinate(b"x", &mut site.ambiguous);
                        f.bounds[1] = coordinate(b"y", &mut site.ambiguous);
                        Offset
                    },
                    (Transform, b"ext") => {
                        f.bounds[2] = coordinate(b"cx", &mut site.ambiguous);
                        f.bounds[3] = coordinate(b"cy", &mut site.ambiguous);
                        Extent
                    },
                    (Preview, b"xfrm") => InnerTransform,
                    (InnerTransform, b"ext") => InnerExtent,
                    (PicProps, b"xfrm") => PicTransform,
                    (PicTransform, b"off") => PicOffset,
                    (PicTransform, b"ext") => PicExtent,
                    (PicName, b"hlinkClick") => Click,
                    (PreviewFill, b"blip") => PreviewImage,
                    (PictureFill, b"blip") => PictureImage,
                    _ => Other,
                }
            },
            _ => Other,
        };
        // A text box can contain thousands of runs. No descendant of an
        // unrelated element can be part of the frame or its fallback.
        if tag == Other {
            if !empty {
                reader
                    .read_to_end(e.name())
                    .map_err(|e| Error::Xml(e.to_string()))?;
            }
            continue;
        }
        if matches!(tag, Model | Click | PreviewImage | PictureImage) {
            let (name, dest) = match tag {
                Model => (b"embed".as_slice(), &mut site.model_key),
                Click => (b"id".as_slice(), &mut site.link_key),
                _ => (
                    b"embed".as_slice(),
                    &mut site.image_keys[usize::from(tag == PictureImage)],
                ),
            };
            for a in e.checked_attributes() {
                let a = a.map_err(|_| invalid())?;
                let (space, key) = reader.resolver().resolve_attribute(a.key);
                if matches!(space,ResolveResult::Bound(Namespace(uri)) if uri==super::codec::REL.as_bytes() || uri==super::codec::REL_STRICT.as_bytes())
                {
                    if key.as_ref() == name {
                        *dest = a.key.as_ref().to_vec();
                        if let Some(model) = &mut site.model {
                            match tag {
                                Model => model.asset = attr(dest),
                                PreviewImage => model.preview = attr(dest),
                                PictureImage => model.fallback = attr(dest),
                                _ => {},
                            }
                        }
                    } else if tag != Click && key.as_ref() == b"link" {
                        dest.clear();
                        break;
                    }
                }
            }
        }
        if !matches!(tag, Slide | Common | Tree | Block) {
            if site.tags.iter().any(|(t, _)| *t == tag) {
                site.ambiguous = true
            } else {
                site.tags.push((tag, start..end))
            }
        }
        if !empty {
            stack.push(tag)
        }
    }
}

#[test]
fn lookup_index_keeps_frames_in_slide_order() {
    let body = |id| {
        format!(
            r#"<mc:AlternateContent><mc:Choice Requires="m"><p:graphicFrame><a:graphic><a:graphicData uri="{GRAPHIC_URI}"><m:model3d/></a:graphicData></a:graphic></p:graphicFrame></mc:Choice><mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id="{id}"/></p:nvPicPr></p:pic></mc:Fallback></mc:AlternateContent>"#
        )
    };
    let xml = format!(
        r#"<p:sld xmlns:p="{}" xmlns:a="{}" xmlns:m="{GRAPHIC_URI}" xmlns:mc="{MC}"><p:cSld><p:spTree>{}{}</p:spTree></p:cSld></p:sld>"#,
        super::codec::PML,
        super::codec::DML,
        body(8),
        body(3)
    );
    let frames = list(xml.as_bytes());
    assert_eq!(frames.items[0].0.id, 8);
    assert_eq!(frames.items[1].0.id, 3);
    assert_eq!(frames.find(3).unwrap().0.id, 3);
    assert_eq!(frames.find(8).unwrap().0.id, 8);
    assert!(frames.find(4).is_none());
}
