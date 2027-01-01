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

// Both one base64 text node and the assembled document have byte limits.
pub(in crate::scene) fn check_inline_size(observed: usize, limit: usize) -> Result<()> {
    if observed > limit {
        return Err(litchi_core::Error::ResourceLimit(
            litchi_core::ResourceLimit {
                resource: litchi_core::Resource::InputBytes,
                observed: observed as u64,
                limit: limit as u64,
                scope: "FODP content with inline picture".into(),
            },
        ));
    }
    Ok(())
}

impl Planner<'_> {
    pub(super) fn insert_text_box(
        &mut self,
        index: usize,
        text_box: &NewTextBox,
        graphic: Option<&str>,
        paragraph: Option<&str>,
        z_index: Option<u32>,
        transform: Option<&str>,
    ) -> Result<()> {
        let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;

        let paragraphs = self.plain_paragraphs(&text_box.text, paragraph)?;
        let (mut markup, _) =
            self.frame(text_box.name.as_deref(), &text_box.geometry, transform)?;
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

    fn plain_paragraphs(&self, text: &str, style: Option<&str>) -> Result<String> {
        let story = Story {
            range: 0..0,
            paragraphs: Vec::new(),
            replaceable: true,
            insertion: 0,
            empty: None,
        };
        self.story_markup(&story, text, style, None)
    }

    pub(super) fn presentation_prefix(&self) -> &str {
        self.scene
            .prefixes
            .presentation
            .as_deref()
            .unwrap_or("presentation")
    }

    pub(super) fn bind_presentation(&self, tag: &mut String) -> &str {
        let prefix = self.presentation_prefix();
        if self.scene.prefixes.presentation.is_none() {
            tag.push_str(&format!(
                r#" xmlns:{prefix}="{}""#,
                litchi_odf_common::namespace::PRESENTATIONNS
            ));
        }
        prefix
    }

    pub(super) fn insert_notes(&mut self, page: usize, text: &str) -> Result<()> {
        let owner = self.page(page)?;
        self.prepare_roles(
            owner.master_page.as_deref().unwrap_or("Default"),
            None,
            [false, false, true],
        )?;
        let markup = self.placeholder("notes", text, ["1cm", "12cm", "16cm", "10cm"])?;
        if let Some(notes) = self.page(page)?.notes() {
            if notes.text_object().is_some() {
                return Err(unsupported("the slide already has a notes frame"));
            }
            let range = notes.range();
            if let Some(end) = self.xml[range.clone()].rfind("</") {
                let at = range.start + end;
                self.push(at..at, Fragment::Markup(markup));
                return Ok(());
            }
            return self.expand(range, &markup);
        }
        let mut binding = String::new();
        let p = self.bind_presentation(&mut binding);
        self.append_frame(page, format!("<{p}:notes{binding}>{markup}</{p}:notes>"))
    }

    pub(super) fn placeholder(&self, class: &str, text: &str, rect: [&str; 4]) -> Result<String> {
        let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
        let (name, geometry) = self
            .roles
            .as_ref()
            .expect("prepared presentation styles")
            .frame(class);
        let (mut markup, _) =
            self.frame(None, geometry.unwrap_or(&rect.map(str::to_owned)), None)?;
        let p = self.bind_presentation(&mut markup);
        let paragraphs = self.plain_paragraphs(text, None)?;
        markup.push_str(&format!(r#" {p}:style-name="{}" {p}:class="{class}" {p}:placeholder="false"><{draw}:text-box>{paragraphs}</{draw}:text-box></{draw}:frame>"#,escape_attribute(name)));
        Ok(markup)
    }

    fn frame(
        &self,
        name: Option<&str>,
        geometry: &[String; 4],
        transform: Option<&str>,
    ) -> Result<(String, &str)> {
        let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
        let mut markup = format!("<{draw}:frame");
        let svg = self.scene.prefixes.svg.as_deref().unwrap_or_else(|| {
            let prefix = if draw == "svg" { "s" } else { "svg" };
            let uri = litchi_odf_common::namespace::SVGNS;
            markup.push_str(&format!(r#" xmlns:{prefix}="{uri}""#));
            prefix
        });
        if let Some(name) = name {
            markup.push_str(&format!(" {draw}:name=\"{}\"", escape_attribute(name)));
        }
        if let Some(transform) = transform {
            markup.push_str(&format!(
                " {draw}:transform=\"{}\"",
                escape_attribute(transform)
            ));
        }
        // A transform holds the position itself.
        for (local, value) in ["x", "y", "width", "height"]
            .iter()
            .zip(geometry)
            .skip(if transform.is_some() { 2 } else { 0 })
        {
            markup.push_str(&format!(" {svg}:{local}=\"{}\"", escape_attribute(value)));
        }
        Ok((markup, svg))
    }

    pub(super) fn insert_picture(
        &mut self,
        index: usize,
        name: Option<&str>,
        geometry: &[String; 4],
        transform: Option<&str>,
        alt: Option<&str>,
        source: &PictureSource,
    ) -> Result<()> {
        let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
        let (mut markup, svg) = self.frame(name, geometry, transform)?;
        markup.push_str(&format!("><{draw}:image"));
        match source {
            PictureSource::Package(path) | PictureSource::Embedded { path, .. } => {
                litchi_odf_common::package::resolve_package_path(path)?;
                let x = if draw == "xlink" { "xl" } else { "xlink" };
                markup.push_str(&format!(r#" xmlns:{x}="http://www.w3.org/1999/xlink" {x}:href="{}" {x}:type="simple" {x}:show="embed" {x}:actuate="onLoad"/>"#, escape_attribute(path)));
            },
            PictureSource::Inline(data) => {
                check_inline_size(
                    data.len(),
                    xml_minifier::audit::Limits::default().max_token_bytes(),
                )?;
                let office = self.prefix(self.scene.prefixes.office.as_ref(), "office")?;
                markup.push_str(&format!(
                    "><{office}:binary-data>{}</{office}:binary-data></{draw}:image>",
                    escape_attribute(data)
                ));
            },
        }
        if let Some(alt) = alt {
            markup.push_str(&format!(
                "<{svg}:desc>{}</{svg}:desc>",
                escape_attribute(alt)
            ));
        }
        markup.push_str(&format!("</{draw}:frame>"));
        self.append_frame(index, markup)
    }

    pub(super) fn append_frame(&mut self, index: usize, markup: String) -> Result<()> {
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
    let mut resources = litchi_odf_common::drawing::resources::outline::Required::default();
    let mut pictures = Vec::new();
    for change in changes {
        if let super::Change::SetGraphicProperties { properties, .. }
        | super::Change::InsertStyledTextBox { properties, .. }
        | super::Change::InsertConnector { properties, .. } = change
        {
            resources.include(properties);
        }
        if let super::Change::AreaFill {
            fill,
            old,
            flat,
            angles,
            ..
        } = change
        {
            resources.area(fill.as_ref(), old, *flat, *angles);
        }
        if let super::Change::AreaFill {
            picture: Some(PictureSource::Embedded { path, bytes }),
            ..
        }
        | super::Change::InsertPicture {
            source: PictureSource::Embedded { path, bytes },
            ..
        } = change
        {
            if pictures.last().is_none_or(|&(p, _)| p != path.as_str()) {
                pictures.push((path.as_str(), bytes.as_slice()));
            }
        }
    }
    let bytes = resources.publish(bytes)?;
    if pictures.is_empty() {
        return Ok(bytes);
    }
    let package = crate::core::OwnedPackage::from_bytes(bytes)?;
    litchi_odf_common::package::edit::append_pictures(&package, &pictures)
}

// The scene splice and metadata writers audit new XML fragments in these
// parts, including new outline definitions. Adding or removing a resource
// also splices the retained manifest.
pub(crate) fn audited_parts(operations: &[crate::content::Operation]) -> &'static [&'static str] {
    use crate::content::Operation;
    for op in operations {
        if let Operation::SpliceScene { changes } = op
            && changes.iter().any(|c| {
                matches!(
                    c,
                    super::Change::RemoveObject { .. }
                        | super::Change::RemovePage { .. }
                        | super::Change::AreaFill {
                            picture: Some(PictureSource::Embedded { .. }),
                            ..
                        }
                        | super::Change::InsertPicture {
                            source: PictureSource::Embedded { .. },
                            ..
                        }
                )
            })
        {
            return &[
                "content.xml",
                "meta.xml",
                "styles.xml",
                "META-INF/manifest.xml",
            ];
        }
    }
    &["content.xml", "meta.xml", "styles.xml"]
}
