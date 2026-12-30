//! What one media picture of a shape scene is: its kind and its playback trim,
//! read from the picture's own fragment, so a scene's `p:pic` can be classified
//! without parsing the whole slide.

use super::{Event, Kind, Namespace, NsReader, ResolveResult, Result, Trim, parse_time, xml_error};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::{PackURI, Relationships};

const DML: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/main";
const STRICT_DML: &[u8] = b"http://purl.oclc.org/ooxml/drawingml/main";
const P14: &[u8] = b"http://schemas.microsoft.com/office/powerpoint/2010/main";
const MAX_DEPTH: usize = 256;

/// A media picture's kind and trim.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Summary {
    /// Audio or video.
    pub kind: Kind,
    /// The PowerPoint 2010 playback trim (`p14:media/p14:trim`), if any.
    pub trim: Option<Trim>,
}

enum Read {
    Kind,
    Playback,
}

impl Kind {
    /// Classify a picture by its media element, independently of playback settings.
    /// A still picture has no media kind.
    ///
    /// # Errors
    /// Returns an error if the picture fragment cannot be read.
    pub fn of_picture(shape: crate::shape::Shape<'_>) -> Result<Option<Self>> {
        let xml = shape.xml()?;
        if memchr::memmem::find(xml, b"File").is_none()
            && memchr::memmem::find(xml, b"audioCd").is_none()
        {
            return Ok(None);
        }
        Ok(read(shape, Read::Kind, None)?.map(|summary| summary.kind))
    }
}

/// The media summary of a picture shape: `Some` when its non-visual
/// properties name an audio or video file (`a:audioFile`, `a:wavAudioFile`,
/// `a:audioCd`, `a:videoFile`, `a:quickTimeFile`), else `None`.
///
/// # Errors
///
/// Returns an error for a malformed fragment or trim offset.
pub fn summary(shape: crate::shape::Shape<'_>) -> Result<Option<Summary>> {
    read(shape, Read::Playback, None)
}

/// A picture or media reference scoped to the part holding its shape.
#[derive(Debug, PartialEq, Eq)]
pub struct Reference<'a> {
    id: std::borrow::Cow<'a, str>,
    clip: Option<Kind>,
}

impl<'a> Reference<'a> {
    /// The embedded image, including a media picture's poster.
    #[must_use]
    pub fn picture(shape: crate::shape::Shape<'a>) -> Option<Self> {
        use crate::shape::raw;
        let id = match shape.common().payload().ok()? {
            Some(p) if p.attribute() == raw::PayloadAttribute::Embed => p.relationship_id().ok()?,
            Some(_) => return None,
            None => svg_image(shape)?.into(),
        };
        Some(Self { id, clip: None })
    }

    /// The native picture, preferring its SVG over a raster fallback.
    #[must_use]
    pub fn original_picture(shape: crate::shape::Shape<'a>) -> Option<Self> {
        svg_image(shape)
            .map(|id| Self {
                id: id.into(),
                clip: None,
            })
            .or_else(|| Self::picture(shape))
    }

    /// Detach this reference from the picture fragment.
    #[must_use]
    pub fn into_owned(self) -> Reference<'static> {
        Reference {
            id: self.id.into_owned().into(),
            clip: self.clip,
        }
    }

    /// Resolve only internal targets of the expected relationship type.
    #[must_use]
    pub fn target(&self, relationships: &Relationships) -> Option<PackURI> {
        let rel = relationships.get(&self.id)?;
        let matches = match self.clip {
            None => matches!(rel.reltype(), super::rt::IMAGE | super::rt::STRICT_IMAGE),
            Some(Kind::Audio) => matches!(
                rel.reltype(),
                super::rt::MEDIA | super::rt::AUDIO | super::STRICT_AUDIO_REL
            ),
            Some(Kind::Video) => matches!(
                rel.reltype(),
                super::rt::MEDIA | super::rt::VIDEO | super::STRICT_VIDEO_REL
            ),
        };
        (matches && !rel.is_external())
            .then(|| rel.target_partname().ok())
            .flatten()
    }
}

// PowerPoint can omit the raster fallback and store the only image
// relationship on the SVG extension inside the picture's own blip.
fn svg_image(shape: crate::shape::Shape<'_>) -> Option<String> {
    memchr::memmem::find(shape.xml().ok()?, b"svgBlip")?;
    let fragment = shape.self_contained_xml().ok()?;
    let mut reader = NsReader::from_reader(fragment.as_ref());
    let mut depth = 0;
    loop {
        let (ns, event) = reader.read_resolved_event().ok()?;
        match event {
            Event::Start(ref tag) | Event::Empty(ref tag) => {
                let local = tag.local_name();
                let uri = match ns {
                    ResolveResult::Bound(Namespace(uri)) => uri,
                    _ => b"".as_slice(),
                };
                let follows = match (depth, local.as_ref()) {
                    (0, b"pic") | (1, b"blipFill") => {
                        uri == super::PML.as_bytes() || uri == super::STRICT_PML.as_bytes()
                    },
                    (2, b"blip") | (3, b"extLst") | (4, b"ext") => uri == DML || uri == STRICT_DML,
                    (5, b"svgBlip") if uri == litchi_drawingml::svg_blip::NAMESPACE.as_bytes() => {
                        return crate::namespace::relationship_attribute_value(
                            tag,
                            b"embed",
                            reader.decoder(),
                            reader.resolver(),
                        )
                        .ok()
                        .flatten();
                    },
                    _ => false,
                };
                if matches!(event, Event::Start(_)) {
                    if follows {
                        depth += 1;
                    } else {
                        reader.read_to_end(tag.name()).ok()?;
                    }
                }
            },
            Event::End(_) if depth > 0 => depth -= 1,
            Event::End(_) | Event::Eof => return None,
            _ => {},
        }
    }
}

/// Read the playback summary and its clip reference in one pass.
///
/// # Errors
/// Returns the same fragment and trim errors as [`summary`].
pub fn summary_with_reference(
    shape: crate::shape::Shape<'_>,
) -> Result<(Option<Summary>, Option<Reference<'static>>)> {
    let mut id = None;
    let summary = read(shape, Read::Playback, Some(&mut id))?;
    let reference = summary.as_ref().and_then(|s| {
        Some(Reference {
            id: id?.into(),
            clip: Some(s.kind),
        })
    });
    Ok((summary, reference))
}

fn read(
    shape: crate::shape::Shape<'_>,
    mode: Read,
    mut target: Option<&mut Option<String>>,
) -> Result<Option<Summary>> {
    if !matches!(shape, crate::shape::Shape::Picture(_)) {
        return Ok(None);
    }
    let fragment = shape.self_contained_xml()?;
    let mut reader = NsReader::from_reader(fragment.as_ref());
    let mut depth = 0usize;
    let mut kind = None;
    let mut trim = None;
    loop {
        let (namespace, event) = reader.read_resolved_event().map_err(xml_error)?;
        let dml = matches!(namespace, ResolveResult::Bound(Namespace(value)) if value == DML || value == STRICT_DML);
        let p14 = matches!(namespace, ResolveResult::Bound(Namespace(value)) if value == P14);
        match event {
            Event::Start(ref element) | Event::Empty(ref element) => {
                let local = element.local_name();
                let media_element = dml && kind.is_none();
                if media_element {
                    kind = match local.as_ref() {
                        b"audioFile" | b"wavAudioFile" | b"audioCd" => Some(Kind::Audio),
                        b"videoFile" | b"quickTimeFile" => Some(Kind::Video),
                        _ => None,
                    };
                    if kind.is_some() && matches!(mode, Read::Kind) {
                        break;
                    }
                }
                if let Some(target) = target.as_deref_mut()
                    && ((media_element && kind.is_some()) || (p14 && local.as_ref() == b"media"))
                {
                    let attribute = if p14 || local.as_ref() == b"wavAudioFile" {
                        b"embed".as_slice()
                    } else {
                        b"link"
                    };
                    if let Ok(Some(id)) = crate::namespace::relationship_attribute_value(
                        element,
                        attribute,
                        reader.decoder(),
                        reader.resolver(),
                    ) {
                        *target = Some(id);
                    }
                }
                if p14 && local.as_ref() == b"trim" && matches!(mode, Read::Playback) {
                    let mut value = Trim::default();
                    for attribute in element.checked_attributes() {
                        let attribute =
                            attribute.map_err(|error| crate::Error::Xml(error.to_string()))?;
                        let text = attribute
                            .decoded_and_normalized_value(
                                quick_xml::XmlVersion::Implicit1_0,
                                reader.decoder(),
                            )
                            .map_err(|error| crate::Error::Xml(error.to_string()))?;
                        match attribute.key.as_ref() {
                            b"st" => value.start = Some(parse_time(&text)?),
                            b"end" => value.end = Some(parse_time(&text)?),
                            _ => {},
                        }
                    }
                    trim = Some(value);
                }
                if matches!(event, Event::Start(_)) {
                    depth = depth.checked_add(1).ok_or_else(|| {
                        super::limit(
                            crate::error::CodecLimitKind::XmlDepth,
                            usize::MAX,
                            MAX_DEPTH,
                        )
                    })?;
                    if depth > MAX_DEPTH {
                        return Err(super::limit(
                            crate::error::CodecLimitKind::XmlDepth,
                            depth,
                            MAX_DEPTH,
                        ));
                    }
                }
            },
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    break;
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    Ok(kind.map(|kind| Summary { kind, trim }))
}
