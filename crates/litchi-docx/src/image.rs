#![expect(
    clippy::module_name_repetitions,
    reason = "public names retain established OOXML facade terminology"
)]
use crate::error::{Error, Result};
/// Image reading support for DOCX documents.
///
/// This module provides structures and functions for extracting images from Word documents.
/// Images in DOCX are embedded within `<w:drawing>` elements in paragraphs, and the actual
/// binary data is stored in separate media parts linked via relationships.
///
/// # Architecture
///
/// - `InlineImage`: Represents an inline image within a paragraph run
/// - Image data is accessed through relationships using the `r:embed` attribute
/// - Supports all standard image formats (PNG, JPEG, GIF, BMP, TIFF, EMF, WMF)
///
/// # Example
///
/// ```ignore
/// use litchi_docx::Package;
///
/// let pkg = Package::open("document.docx")?;
/// let doc = pkg.document()?;
///
/// // Extract all images from the document
/// for para in doc.paragraphs()? {
///     for image in para.images()? {
///         println!("Image: {} ({}x{} EMUs)",
///             image.description(),
///             image.width_emu(),
///             image.height_emu()
///         );
///         let data = image.data()?;
///         // Process image data...
///     }
/// }
/// # Ok::<(), Box<dyn std::error::Error + Send + Sync>>(())
/// ```
use crate::format::ImageFormat;
use litchi_core::unit::{emu_to_pt_f64, emu_to_px_96};
use litchi_ooxml_common::xml::attributes::first_wins;
use litchi_opc::OpcPackage;
use litchi_opc::rel::Relationships;
use quick_xml::Reader;
use quick_xml::events::Event;
use smallvec::SmallVec;
use std::borrow::Cow;

pub(crate) mod link;
pub use link::Story;

/// An inline image embedded in a Word document.
///
/// Represents an image within a `<w:drawing>` element. The image contains
/// metadata such as dimensions and description, with the actual binary data
/// stored in a related media part.
///
/// # Performance
///
/// Image metadata is stored inline for fast access. Binary data is loaded
/// lazily on demand via `data()` to minimize memory usage.
///
/// # Field Ordering
///
/// Fields are ordered to maximize CPU cache line utilization and minimize padding:
/// - Strings (24 bytes each on 64-bit systems) are placed together
/// - i64 values (8 bytes each) are placed together
#[derive(Debug, Clone)]
pub struct InlineImage {
    floating: Option<Box<crate::drawing::FloatingPosition>>,
    crop: Option<[i32; 4]>,
    /// Relationship ID referencing the image part (e.g., "rId5")
    r_embed: String,
    svg: Option<Box<str>>,
    drawing_id: Option<u32>,

    /// Image description/alt text
    description: String,

    /// Image name/title
    name: String,

    /// Width in EMUs (English Metric Units, 1 inch = `914_400` EMUs)
    width_emu: i64,

    /// Height in EMUs
    height_emu: i64,

    /// Relationship ID of the click link
    link: Option<Box<str>>,

    /// Whether the picture is marked as decorative
    decorative: bool,
}

impl InlineImage {
    /// Create a new `InlineImage` from parsed attributes.
    ///
    /// This is typically called internally during XML parsing.
    ///
    /// # Arguments
    ///
    /// * `r_embed` - Relationship ID for the image part
    /// * `width_emu` - Width in EMUs
    /// * `height_emu` - Height in EMUs
    /// * `description` - Image description/alt text
    /// * `name` - Image name/title
    #[inline]
    #[must_use]
    pub fn new(
        r_embed: String,
        width_emu: i64,
        height_emu: i64,
        description: String,
        name: String,
    ) -> Self {
        Self {
            floating: None,
            crop: None,
            r_embed,
            svg: None,
            drawing_id: None,
            description,
            name,
            width_emu,
            height_emu,
            link: None,
            decorative: false,
        }
    }

    /// The relationship of the picture's click link, which
    /// [`crate::Package::relationship_target`] resolves.
    #[must_use]
    pub fn hyperlink_relationship_id(&self) -> Option<&str> {
        self.link.as_deref()
    }

    /// Whether the picture is marked as decorative, so that assistive
    /// technology skips it.
    #[must_use]
    pub const fn is_decorative(&self) -> bool {
        self.decorative
    }

    /// The layout of a floating picture. An inline picture has no floating frame.
    #[must_use]
    pub fn floating_position(&self) -> Option<&crate::drawing::FloatingPosition> {
        self.floating.as_deref()
    }

    /// The source rectangle's left, top, right and bottom in thousandths of a percent.
    #[must_use]
    pub const fn crop(&self) -> Option<[i32; 4]> {
        self.crop
    }

    /// The drawing identifier on the enclosing WordprocessingML `wp:docPr`.
    #[must_use]
    pub const fn drawing_id(&self) -> Option<u32> {
        self.drawing_id
    }

    /// Get the relationship ID for this image.
    #[inline]
    #[must_use]
    pub fn r_embed(&self) -> &str {
        &self.r_embed
    }

    /// The original image relationship, preferring an embedded SVG over its raster preview.
    #[must_use]
    pub fn original_embed(&self) -> &str {
        self.svg.as_deref().unwrap_or(&self.r_embed)
    }

    /// Get the width in EMUs (English Metric Units).
    ///
    /// EMUs are used throughout Office Open XML. 1 inch = `914_400` EMUs.
    #[inline]
    #[must_use]
    pub fn width_emu(&self) -> i64 {
        self.width_emu
    }

    /// Get the height in EMUs (English Metric Units).
    #[inline]
    #[must_use]
    pub fn height_emu(&self) -> i64 {
        self.height_emu
    }

    /// Get the width in pixels (assuming 96 DPI).
    #[inline]
    #[must_use]
    pub fn width_px(&self) -> u32 {
        emu_to_px_96(self.width_emu)
    }

    /// Get the height in pixels (assuming 96 DPI).
    #[inline]
    #[must_use]
    pub fn height_px(&self) -> u32 {
        emu_to_px_96(self.height_emu)
    }

    /// Get the width in points.
    #[inline]
    #[must_use]
    pub fn width_pt(&self) -> f64 {
        emu_to_pt_f64(self.width_emu)
    }

    /// Get the height in points.
    #[inline]
    #[must_use]
    pub fn height_pt(&self) -> f64 {
        emu_to_pt_f64(self.height_emu)
    }

    /// Get the image description/alt text.
    #[inline]
    #[must_use]
    pub fn description(&self) -> &str {
        &self.description
    }

    /// Get the image name/title.
    #[inline]
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Load the binary image data from the package.
    ///
    /// This resolves the relationship ID and loads the actual image bytes
    /// from the media part.
    ///
    /// # Arguments
    ///
    /// * `opc` - Reference to the OPC package
    /// * `rels` - Relationships from the document part
    ///
    /// # Performance
    ///
    /// Image data is loaded lazily to minimize memory usage. The binary
    /// data is borrowed from the package without copying when possible.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation cannot be completed.
    pub fn data<'a>(&self, opc: &'a OpcPackage, rels: &Relationships) -> Result<Cow<'a, [u8]>> {
        // Resolve the relationship to get the image part name
        let rel = rels.get(&self.r_embed).ok_or_else(|| {
            Error::InvalidFormat(format!("Image relationship not found: {}", self.r_embed))
        })?;

        // Get the target part name
        let part_name = rel
            .target_partname()
            .map_err(|e| Error::InvalidFormat(format!("Invalid image part reference: {e}")))?;

        // Get the part from the package
        let part = opc
            .get_part(&part_name)
            .map_err(|e| Error::InvalidFormat(format!("Image part not found: {e}")))?;

        // Return the binary data as a borrowed slice (zero-copy)
        Ok(Cow::Borrowed(part.blob()))
    }

    /// Detect the image format from binary data.
    ///
    /// # Arguments
    ///
    /// * `opc` - Reference to the OPC package
    /// * `rels` - Relationships from the document part
    ///
    /// # Errors
    ///
    /// Returns an error if the operation cannot be completed.
    pub fn format(&self, opc: &OpcPackage, rels: &Relationships) -> Result<ImageFormat> {
        let data = self.data(opc, rels)?;
        ImageFormat::detect_from_bytes(&data)
            .ok_or_else(|| Error::InvalidFormat("Unable to detect image format".to_string()))
    }
}

/// Parse inline and floating images from paragraph XML.
///
/// Extracts all `<w:drawing>` elements containing `<wp:inline>` or floating
/// `<wp:anchor>` pictures from the paragraph XML. Placement is not retained:
/// an [`InlineImage`] carries no floating position, so anchored pictures
/// surface exactly like inline ones.
///
/// # Arguments
///
/// * `xml_bytes` - The raw XML bytes of the paragraph
///
/// # Performance
///
/// Uses streaming XML parsing with pre-allocated `SmallVec` for efficient
/// storage of typically small image collections. Avoids unnecessary allocations
/// by reusing buffers.
///
/// # Example XML Structure
///
/// ```xml
/// <w:drawing>
///   <wp:inline>
///     <wp:extent cx="914_400" cy="914_400"/>
///     <wp:docPr name="Picture 1" descr="Description"/>
///     <a:graphic>
///       <a:graphicData>
///         <pic:pic>
///           <pic:blipFill>
///             <a:blip r:embed="rId5"/>
///           </pic:blipFill>
///         </pic:pic>
///       </a:graphicData>
///     </a:graphic>
///   </wp:inline>
/// </w:drawing>
/// ```
pub(crate) fn parse_inline_images(xml_bytes: &[u8]) -> Result<SmallVec<[InlineImage; 4]>> {
    let mut reader = Reader::from_reader(xml_bytes);
    reader.config_mut().trim_text(true);

    // Use SmallVec for efficient storage of typically small image collections
    let mut images = SmallVec::new();

    // State tracking for parsing
    let mut depth = 0usize;
    let mut position = crate::drawing::placement::PositionReader::default();
    let mut crop = None;
    let mut in_drawing = false;
    let mut in_image = false;
    let mut in_blip_fill = false;
    // The open `docPr` or `cNvPr`, whose children are the picture's marks.
    let mut in_properties = false;
    let mut link: Option<Box<str>> = None;
    let mut decorative = false;

    // Image attributes being built
    let mut width_emu: i64 = 914_400; // Default 1 inch
    let mut height_emu: i64 = 914_400; // Default 1 inch
    let mut description = String::new();
    let mut name = String::new();
    let mut r_embed = String::new();
    let mut svg = None;
    let mut blip_depth = None;
    let mut svg_extension = false;
    let mut drawing_id = None;

    loop {
        let event = reader.read_event();
        if matches!(event, Ok(Event::Start(_))) {
            depth += 1;
        }
        let empty = matches!(event, Ok(Event::Empty(_)));
        let element_depth = depth + usize::from(empty);
        match event {
            Ok(Event::Start(e) | Event::Empty(e)) => {
                if in_image || (in_drawing && e.local_name().as_ref() == b"anchor") {
                    position.start(element_depth, &e);
                }
                let local_name_ref = e.local_name();
                let local_name = local_name_ref.as_ref();

                match local_name {
                    b"drawing" => {
                        in_drawing = true;
                    },
                    b"inline" | b"anchor" if in_drawing => {
                        in_image = true;
                        crop = None;
                        // Reset state for new image
                        width_emu = 914_400;
                        height_emu = 914_400;
                        description.clear();
                        name.clear();
                        r_embed.clear();
                        svg = None;
                        drawing_id = None;
                        link = None;
                        decorative = false;
                    },
                    b"extent" if in_image => {
                        // Parse width and height from extent element
                        // <wp:extent cx="914_400" cy="914_400"/>
                        for attr in first_wins(&e).flatten() {
                            match attr.key.as_ref() {
                                b"cx" => {
                                    if let Ok(s) = std::str::from_utf8(&attr.value) {
                                        width_emu = s.parse().unwrap_or(914_400);
                                    }
                                },
                                b"cy" => {
                                    if let Ok(s) = std::str::from_utf8(&attr.value) {
                                        height_emu = s.parse().unwrap_or(914_400);
                                    }
                                },
                                _ => {},
                            }
                        }
                    },
                    b"docPr" if in_image => {
                        // Parse name and description from docPr element
                        // <wp:docPr id="1" name="Picture" descr="Description"/>
                        for attr in first_wins(&e).flatten() {
                            match attr.key.as_ref() {
                                b"id" => {
                                    drawing_id = attr
                                        .decoded_and_normalized_value(
                                            quick_xml::XmlVersion::Implicit1_0,
                                            reader.decoder(),
                                        )
                                        .ok()
                                        .and_then(|id| id.trim().parse().ok());
                                },
                                b"name" => {
                                    if let Ok(s) = std::str::from_utf8(&attr.value) {
                                        name = quick_xml::escape::unescape(s)
                                            .map_or_else(|_| s.to_string(), Cow::into_owned);
                                    }
                                },
                                b"descr" => {
                                    if let Ok(s) = std::str::from_utf8(&attr.value) {
                                        description = quick_xml::escape::unescape(s)
                                            .map_or_else(|_| s.to_string(), Cow::into_owned);
                                    }
                                },
                                _ => {},
                            }
                        }
                        in_properties = !empty;
                    },
                    b"cNvPr" if in_image => in_properties = !empty,
                    // Word writes the link on both elements.
                    b"hlinkClick" if in_properties && link.is_none() => {
                        link = first_wins(&e)
                            .flatten()
                            .find(|attr| attr.key.as_ref().ends_with(b":id"))
                            .filter(|attr| !attr.value.is_empty())
                            .and_then(|attr| std::str::from_utf8(&attr.value).ok().map(Into::into));
                    },
                    b"decorative" if in_properties => {
                        decorative = first_wins(&e)
                            .flatten()
                            .find(|attr| attr.key.as_ref() == b"val")
                            .is_some_and(|attr| matches!(attr.value.as_ref(), b"1" | b"true"));
                    },
                    b"blipFill" if in_image => {
                        in_blip_fill = true;
                    },
                    b"srcRect" if in_blip_fill => {
                        let mut sides = [0_i32; 4];
                        let mut valid = true;
                        for attr in first_wins(&e).flatten() {
                            let index = match attr.key.as_ref() {
                                b"l" => 0,
                                b"t" => 1,
                                b"r" => 2,
                                b"b" => 3,
                                _ => continue,
                            };
                            let number = std::str::from_utf8(&attr.value).ok().and_then(|s| {
                                if let Some(percent) = s.strip_suffix('%') {
                                    let scaled = (percent.parse::<f64>().ok()? * 1000.0).round();
                                    (scaled >= f64::from(i32::MIN) && scaled <= f64::from(i32::MAX))
                                        .then_some(scaled as i32)
                                } else {
                                    s.parse().ok()
                                }
                            });
                            if let Some(value) = number {
                                sides[index] = value;
                            } else {
                                valid = false;
                            }
                        }
                        crop = valid.then_some(sides);
                    },
                    b"ext"
                        if blip_depth == element_depth.checked_sub(2) && blip_depth.is_some() =>
                    {
                        svg_extension = first_wins(&e).flatten().any(|a| {
                            a.key.as_ref() == b"uri"
                                && a.value
                                    .eq_ignore_ascii_case(b"{96DAC541-7B7A-43D3-8B79-37D633B846F1}")
                        });
                    },
                    b"svgBlip" if svg_extension && blip_depth == element_depth.checked_sub(3) => {
                        svg = first_wins(&e)
                            .flatten()
                            .find(|a| a.key.as_ref().ends_with(b":embed"))
                            .and_then(|a| {
                                a.normalized_value(quick_xml::XmlVersion::Implicit1_0)
                                    .ok()
                                    .map(|s| s.into_owned().into_boxed_str())
                            });
                    },
                    b"blip" if in_blip_fill => {
                        blip_depth = (!empty).then_some(element_depth);
                        svg_extension = false;
                        // Parse r:embed attribute from blip element
                        // <a:blip r:embed="rId5"/>
                        for attr in first_wins(&e).flatten() {
                            let key = attr.key.as_ref();
                            // Check for r:embed (with namespace prefix)
                            if (key == b"r:embed" || key.ends_with(b":embed"))
                                && let Ok(s) = std::str::from_utf8(&attr.value)
                            {
                                r_embed = s.to_string();
                            }
                        }
                    },
                    _ => {},
                }
            },
            Ok(Event::Text(text)) if in_image => position.text(depth, text.as_ref()),
            Ok(Event::End(e)) => {
                depth = depth.saturating_sub(1);
                let local_name_ref = e.local_name();
                let local_name = local_name_ref.as_ref();

                match local_name {
                    b"drawing" => {
                        in_drawing = false;
                    },
                    b"inline" | b"anchor" if in_image => {
                        // Finished parsing an inline or floating image
                        in_image = false;

                        // A vector-only picture still has an embedded image.
                        if r_embed.is_empty()
                            && let Some(id) = svg.take()
                        {
                            r_embed = id.into_string();
                        }
                        let floating = position.take();
                        if !r_embed.is_empty() {
                            let mut image = InlineImage::new(
                                r_embed.clone(),
                                width_emu,
                                height_emu,
                                description.clone(),
                                name.clone(),
                            );
                            image.svg = svg.take();
                            image.drawing_id = drawing_id;
                            image.floating = floating;
                            image.crop = crop;
                            image.link = link.take();
                            image.decorative = decorative;
                            images.push(image);
                        }
                    },
                    b"ext" => svg_extension = false,
                    b"blip" => blip_depth = None,
                    b"blipFill" => {
                        in_blip_fill = false;
                    },
                    b"docPr" | b"cNvPr" => in_properties = false,
                    _ => {},
                }
            },
            Ok(Event::Eof) => break,
            Err(e) => return Err(Error::Xml(e.to_string())),
            _ => {},
        }
    }

    Ok(images)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_inline_image_dimensions() {
        let img = InlineImage::new(
            "rId5".to_string(),
            914_400, // 1 inch
            1828800, // 2 inches
            "Test Image".to_string(),
            "Picture 1".to_string(),
        );

        assert_eq!(img.width_emu(), 914_400);
        assert_eq!(img.height_emu(), 1828800);
        assert_eq!(img.width_px(), 96); // 1 inch at 96 DPI
        assert_eq!(img.height_px(), 192); // 2 inches at 96 DPI
        assert!((img.width_pt() - 72.0).abs() < 0.1); // 1 inch = 72 points
        assert!((img.height_pt() - 144.0).abs() < 0.1); // 2 inches = 144 points
    }

    #[test]
    fn test_parse_inline_images_empty() {
        let xml = b"<w:p><w:r><w:t>Text only</w:t></w:r></w:p>";
        let images = parse_inline_images(xml).unwrap();
        assert_eq!(images.len(), 0);
    }

    #[test]
    fn test_parse_inline_images_single() {
        let xml = br#"<w:p>
            <w:r>
                <w:drawing>
                    <wp:inline>
                        <wp:extent cx="1000000" cy="2000000"/>
                        <wp:docPr id="1" name="MyImage" descr="Test description"/>
                        <a:graphic>
                            <a:graphicData>
                                <pic:pic>
                                    <pic:blipFill>
                                        <a:blip r:embed="rId7"/>
                                    </pic:blipFill>
                                </pic:pic>
                            </a:graphicData>
                        </a:graphic>
                    </wp:inline>
                </w:drawing>
            </w:r>
        </w:p>"#;

        let images = parse_inline_images(xml).unwrap();
        assert_eq!(images.len(), 1);

        let img = &images[0];
        assert_eq!(img.r_embed(), "rId7");
        assert_eq!(img.width_emu(), 1000000);
        assert_eq!(img.height_emu(), 2000000);
        assert_eq!(img.name(), "MyImage");
        assert_eq!(img.description(), "Test description");
    }

    #[test]
    fn test_parse_inline_images_floating_anchor() {
        let xml = br#"<w:p>
            <w:r>
                <w:drawing>
                    <wp:anchor simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                        <wp:positionH relativeFrom="page"><wp:posOffset>11430000</wp:posOffset></wp:positionH>
                        <wp:extent cx="304800" cy="342900"/>
                        <wp:docPr id="101029" name="logo"/>
                        <a:graphic>
                            <a:graphicData>
                                <pic:pic>
                                    <pic:blipFill>
                                        <a:blip r:embed="rId5"/>
                                    </pic:blipFill>
                                </pic:pic>
                            </a:graphicData>
                        </a:graphic>
                    </wp:anchor>
                </w:drawing>
            </w:r>
        </w:p>"#;

        let images = parse_inline_images(xml).unwrap();
        assert_eq!(images.len(), 1);

        let img = &images[0];
        assert_eq!(img.r_embed(), "rId5");
        assert_eq!(img.width_emu(), 304800);
        assert_eq!(img.height_emu(), 342900);
        assert_eq!(img.name(), "logo");
        assert!(img.description().is_empty());
    }

    #[test]
    fn test_parse_inline_images_multiple() {
        let xml = br#"<w:p>
            <w:r>
                <w:drawing>
                    <wp:inline>
                        <wp:extent cx="1000000" cy="1000000"/>
                        <wp:docPr name="Image1"/>
                        <pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill>
                    </wp:inline>
                </w:drawing>
            </w:r>
            <w:r>
                <w:drawing>
                    <wp:inline>
                        <wp:extent cx="2000000" cy="2000000"/>
                        <wp:docPr name="Image2"/>
                        <pic:blipFill><a:blip r:embed="rId2"/></pic:blipFill>
                    </wp:inline>
                </w:drawing>
            </w:r>
        </w:p>"#;

        let images = parse_inline_images(xml).unwrap();
        assert_eq!(images.len(), 2);
        assert_eq!(images[0].r_embed(), "rId1");
        assert_eq!(images[1].r_embed(), "rId2");
    }

    /// ` n00000=""` to ` n19999=""`, then 20,000 repeats of the last name: a
    /// tag quick-xml's checked iterator reads in `O(n²)` when every item is read.
    fn repeated_attributes() -> String {
        let mut attributes = String::new();
        for index in 0..20_000 {
            attributes.push_str(&format!(" n{index:05}=\"\""));
        }
        for _ in 0..20_000 {
            attributes.push_str(" n19999=\"\"");
        }
        attributes
    }

    fn image(extent: &str, doc_pr: &str, blip: &str) -> (String, i64, i64, String, String) {
        let xml = format!(
            r#"<w:p><w:r><w:drawing><wp:inline><wp:extent{extent}/><wp:docPr{doc_pr}/><pic:blipFill><a:blip{blip}/></pic:blipFill></wp:inline></w:drawing></w:r></w:p>"#
        );
        let images = parse_inline_images(xml.as_bytes()).unwrap();
        assert_eq!(images.len(), 1);
        let image = &images[0];
        (
            image.r_embed().to_owned(),
            image.width_emu(),
            image.height_emu(),
            image.name().to_owned(),
            image.description().to_owned(),
        )
    }

    #[test]
    fn repeated_inline_image_attributes_keep_their_first_value() {
        let expected = (
            "rId5".to_owned(),
            1000,
            2000,
            "first".to_owned(),
            "kept".to_owned(),
        );
        assert_eq!(
            image(
                r#" cx="1000" cy="2000""#,
                r#" name="first" descr="kept""#,
                r#" r:embed="rId5""#,
            ),
            expected
        );
        assert_eq!(
            image(
                r#" cx="1000" cy="2000" cx="3000" cy="4000""#,
                r#" name="first" descr="kept" name="second" descr="dropped""#,
                r#" r:embed="rId5" r:embed="rId6""#,
            ),
            expected
        );
        let names = repeated_attributes();
        assert_eq!(
            image(
                &format!(r#" cx="1000"{names} cy="2000" cx="3000""#),
                &format!(r#" name="first"{names} descr="kept" name="second""#),
                &format!(r#" r:embed="rId5"{names} r:embed="rId6""#),
            ),
            expected
        );
    }
}
