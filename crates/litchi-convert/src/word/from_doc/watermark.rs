//! Preserve the watermark at the header slot that owns its anchor.
use super::{Category, Location, Reader, Result};
use litchi_doc::HeaderFooterType;
use litchi_doc::shape::Watermark;
use litchi_docx::compose::CompositionResources;
use litchi_docx::document::WatermarkShape;
use litchi_docx::header_footer::Kind;

pub(super) struct Headers {
    pub marks: Vec<Watermark>,
    pub target: Option<Kind>,
    pub output: CompositionResources,
}

impl Reader<'_, '_, '_> {
    pub(super) fn watermark_header(&mut self, kind: HeaderFooterType) {
        if let Some(headers) = &mut self.watermarks {
            headers.target = match kind {
                HeaderFooterType::OddPageHeader => Some(Kind::Primary),
                HeaderFooterType::FirstPageHeader => Some(Kind::FirstPage),
                HeaderFooterType::EvenPageHeader => Some(Kind::EvenPage),
                _ => None,
            };
        }
    }

    pub(super) fn watermark(
        &mut self,
        cp: u32,
        pictures: &[litchi_doc::Image],
        location: Location,
    ) -> Result<bool> {
        let Some(headers) = &self.watermarks else {
            return Ok(false);
        };
        let Some(kind) = headers.target else {
            return Ok(false);
        };
        let Ok(i) = headers.marks.binary_search_by_key(&cp, |m| m.anchor().cp) else {
            return Ok(false);
        };
        let m = &headers.marks[i];
        let Some((w, h)) = m.extent().filter(|&(w, h)| w > 0 && h > 0) else {
            return Ok(false);
        };
        let fixed = |n| f64::from(n) / 65536.;
        let shape = WatermarkShape {
            text: m.text.clone(),
            font: m.font.clone(),
            color: m.color.map(|(r, g, b)| format!("#{r:02X}{g:02X}{b:02X}")),
            rotation: Some(fixed(m.rotation)),
            // Without the property, Word draws the fill opaque.
            opacity: (!m.washout).then(|| m.opacity.map_or(1., fixed).to_string()),
            size: m.size.map(|v| format!("{}pt", fixed(v))),
            width: Some(format!("{}pt", f64::from(w) / 20.)),
            height: Some(format!("{}pt", f64::from(h) / 20.)),
            image_id: None,
        };
        let image = if shape.text.is_none() {
            let [pic] = pictures else { return Ok(false) };
            if pic.drawing_shape_id() != Some(m.anchor().spa.shape_id) {
                return Ok(false);
            }
            let Some((image, _)) = self.image_index(pic, location)? else {
                return Ok(true);
            };
            Some(image)
        } else {
            None
        };
        if let Some(headers) = &mut self.watermarks {
            headers
                .output
                .set_header_watermark(self.model.sections.len(), kind, shape, image);
            headers.target = None;
            self.recorder.converted(Category::Shapes, 1);
        }
        Ok(true)
    }
}

impl Headers {
    pub(super) fn read(
        document: &litchi_doc::Document,
        recorder: &mut super::Recorder<'_>,
    ) -> Result<Option<Box<Self>>> {
        match document.watermarks() {
            Ok(marks) if marks.is_empty() => Ok(None),
            Ok(marks) => Ok(Some(Box::new(Self {
                marks,
                target: None,
                output: Default::default(),
            }))),
            Err(_) => {
                recorder.dropped(
                    Category::Shapes,
                    Location::Document,
                    super::Reason::UnreadableSource,
                )?;
                Ok(None)
            },
        }
    }
}
