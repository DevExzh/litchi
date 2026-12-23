//! Append drawing frames to a slide.
use super::{Fragment, NewTextBox, Planner, Result, Story, escape_attribute, unsupported};

/// The image of a new ODF frame (ODF 1.3 Part 3 §10.4.4).
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum PictureSource {
    /// A package-local path to an embedded image.
    Package(String),
    /// A new package member and its validated raster payload.
    Embedded {
        /// Unused path in Pictures/.
        path: String,
        /// Compressed PNG, JPEG or GIF image.
        bytes: std::sync::Arc<Vec<u8>>,
    },
    /// Base64 text for an office:binary-data element.
    Inline(String),
}

impl Planner<'_> {
    pub(super) fn insert_text_box(
        &mut self,
        index: usize,
        text_box: &NewTextBox,
        graphic: Option<&str>,
        paragraph: Option<&str>,
        z_index: Option<u32>,
    ) -> Result<()> {
        let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;

        let story = Story {
            range: 0..0,
            paragraphs: Vec::new(),
            replaceable: true,
            insertion: 0,
            empty: None,
        };
        let paragraphs = self.story_markup(&story, &text_box.text, paragraph)?;
        let mut markup = self.frame(text_box.name.as_deref(), &text_box.geometry)?;
        if let Some(name) = graphic {
            markup.push_str(&format!(r#" {draw}:style-name="{name}""#));
        }
        if let Some(z) = z_index {
            markup.push_str(&format!(r#" {draw}:z-index="{z}""#));
        }
        markup.push_str(&format!(
            "><{draw}:text-box>{paragraphs}</{draw}:text-box></{draw}:frame>"
        ));
        self.append_frame(index, markup)
    }

    fn frame(&self, name: Option<&str>, geometry: &[String; 4]) -> Result<String> {
        let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
        let svg = self.prefix(self.scene.prefixes.svg.as_ref(), "SVG")?;
        let mut markup = format!("<{draw}:frame");
        if let Some(name) = name {
            markup.push_str(&format!(" {draw}:name=\"{}\"", escape_attribute(name)));
        }
        for (local, value) in ["x", "y", "width", "height"].iter().zip(geometry) {
            markup.push_str(&format!(" {svg}:{local}=\"{}\"", escape_attribute(value)));
        }
        Ok(markup)
    }

    pub(super) fn insert_picture(
        &mut self,
        index: usize,
        name: Option<&str>,
        geometry: &[String; 4],
        alt: Option<&str>,
        source: &PictureSource,
    ) -> Result<()> {
        let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
        let mut markup = self.frame(name, geometry)?;
        markup.push_str(&format!("><{draw}:image"));
        match source {
            PictureSource::Package(path) | PictureSource::Embedded { path, .. } => {
                litchi_odf_common::package::resolve_package_path(path)?;
                let x = if draw == "xlink" { "xl" } else { "xlink" };
                markup.push_str(&format!(r#" xmlns:{x}="http://www.w3.org/1999/xlink" {x}:href="{}" {x}:type="simple" {x}:show="embed" {x}:actuate="onLoad"/>"#, escape_attribute(path)));
            },
            PictureSource::Inline(data) => {
                let office = self.prefix(self.scene.prefixes.office.as_ref(), "office")?;
                markup.push_str(&format!(
                    "><{office}:binary-data>{}</{office}:binary-data></{draw}:image>",
                    escape_attribute(data)
                ));
            },
        }
        if let Some(title) = alt {
            let svg = self.prefix(self.scene.prefixes.svg.as_ref(), "SVG")?;
            markup.push_str(&format!(
                "<{svg}:title>{}</{svg}:title>",
                escape_attribute(title)
            ));
        }
        markup.push_str(&format!("</{draw}:frame>"));
        self.append_frame(index, markup)
    }

    fn append_frame(&mut self, index: usize, markup: String) -> Result<()> {
        let page = self.page(index)?;
        if page.empty {
            return self.expand(page.range.clone(), &markup);
        }
        let at = page
            .insertion
            .ok_or_else(|| unsupported("this ODP page has no insertion point"))?;
        self.push(at..at, Fragment::Markup(markup));
        Ok(())
    }
}

// Keep the scene splice's checked XML intact while adding the image and
// manifest entry. A frame can also refer to an existing image without a copy.
pub(in crate::scene) fn embed(bytes: Vec<u8>, changes: &[super::Change]) -> Result<Vec<u8>> {
    use litchi_odf_common::{
        core::OwnedPackage,
        media::authoring::validate_payload,
        package::{Addition, rebuild_package},
    };
    let mut pictures = Vec::new();
    for change in changes {
        if let super::Change::InsertPicture {
            source: PictureSource::Embedded { path, bytes },
            ..
        } = change
        {
            let format = validate_payload(bytes)?;
            if !path.starts_with("Pictures/")
                || !path.ends_with(format.extension())
                || pictures.iter().any(|p: &Addition| p.path == *path)
            {
                return Err(super::invalid("invalid or duplicate image path"));
            }
            pictures.push(Addition {
                path: path.clone(),
                bytes: bytes.as_ref().clone(),
                media_type: format.media_type().to_owned(),
            });
        }
    }
    if pictures.is_empty() {
        return Ok(bytes);
    }
    let package = OwnedPackage::from_bytes(bytes)?;
    let archive = package.package()?;
    if pictures
        .iter()
        .any(|p| archive.has_file(&p.path) || archive.manifest().entries.contains_key(&p.path))
    {
        return Err(super::invalid("the image path is already in use"));
    }
    let xml = package.get_file("content.xml")?;
    let xml = std::str::from_utf8(&xml).map_err(|_| super::invalid("invalid content encoding"))?;
    rebuild_package(&package, xml, pictures, Vec::new(), [], [])
}
