//! Native RTF picture data and visible dimensions.
use super::{
    Category, FileFormat, ImageKind, Location, Picture, Reason, Result, Story, Write, Writer,
    io_error,
};

impl Writer<'_, '_, '_> {
    pub(super) fn picture(&mut self, p: &Picture) -> Result<()> {
        let (index, crop) = self.extra.picture_crops.resolve(p.image);
        let Some(img) = self.doc.images.get(index) else {
            return self.loss(Category::Images);
        };
        let loc = Location::Image { index };
        let Some(image) = crate::shared::image::prepare(
            &img.bytes,
            crate::word::bridge::report_kind(img.kind),
            FileFormat::Rtf,
            loc,
            self.rec,
        )?
        else {
            return Ok(());
        };
        let mut data = image.bytes.as_ref();
        let kind = crate::word::bridge::model_kind(image.kind);
        let ty = match kind {
            ImageKind::Png => "pngblip",
            ImageKind::Jpeg => "jpegblip",
            ImageKind::Wmf => "wmetafile8",
            ImageKind::Emf => "emfblip",
            ImageKind::Pict => "macpict",
            ImageKind::Bmp if data.starts_with(b"BM") && data.len() >= 14 => {
                data = &data[14..];
                "dibitmap0"
            },
            _ => {
                return self.rec.dropped(
                    Category::Images,
                    loc,
                    Reason::ImageConversionFailed { from: image.kind },
                );
            },
        };
        if p.floating.is_some()
            || p.description.is_some()
            || self.extra.picture_titles.contains_key(&index)
        {
            self.loss(Category::Images)?;
        }
        // In a secondary story the pictures are carried in an ignorable
        // compatibility destination. The RTF leaf keeps that destination opaque.
        let compatibility = self.story != Story::Main;
        if compatibility {
            self.rec
                .degraded(Category::Images, loc, Reason::NotYetSupported)?;
            self.raw("{\\*\\shppict ")?;
        }
        put!(self, "{{\\pict\\{ty}");
        let natural = self
            .extra
            .picture_crops
            .has_cropped_placement(index)
            .then(|| crate::word::picture::natural(&image.bytes))
            .flatten();
        if matches!(kind, ImageKind::Emf | ImageKind::Wmf)
            && let Some(size) = natural
        {
            // RTF stores the frame in hundredths of a millimetre and
            // expects the WMF records without the placeable file header.
            let [w, h] = size.map(|v| (v / 360.).round() as i32);
            put!(self, "\\picw{w}\\pich{h}");
            if kind == ImageKind::Wmf
                && data.starts_with(&[0xd7, 0xcd, 0xc6, 0x9a])
                && let Some(body) = data.get(22..)
            {
                data = body;
            }
        }
        if crop != [0; 4]
            && let Some([[w, x, left, right], [h, y, top, bottom]]) =
                super::super::picture::controls(p, crop, natural)
        {
            put!(
                self,
                "\\picwgoal{w}\\pichgoal{h}\\picscalex{x}\\picscaley{y}\\piccropl{left}\\piccropt{top}\\piccropr{right}\\piccropb{bottom} "
            );
        } else {
            if crop != [0; 4] {
                let message =
                    "The crop does not fit RTF picture dimensions. The picture was left uncropped.";
                self.rec
                    .degraded(Category::Images, loc, Reason::StoryPicture { message })?;
            }
            put!(
                self,
                "\\picwgoal{}\\pichgoal{} ",
                p.width / 635,
                p.height / 635
            );
        }
        put!(self, "\\bin{} ", data.len());
        self.out.write_all(data).map_err(io_error)?;
        if compatibility {
            self.raw("}")?;
        }
        self.raw("}")
    }
}
