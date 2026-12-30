//! On-demand access to one workbook drawing group's native picture files.

use super::{
    Drawing, DrawingKind, Reader,
    drawing::{Block, Group, Object},
    read, stream,
};
use litchi_odraw::prop::{Id, Props};

use litchi_odraw::{Record, image};

/// Indexed OfficeArt picture store. The files share the reassembled drawing
/// group and each requested BLIP is decoded independently.
#[non_exhaustive]
pub struct Pictures {
    bytes: Vec<u8>,
    starts: Vec<usize>,
    info: Vec<(u8, u32)>,
    defaults: PictureFormat,
}

impl Pictures {
    /// The OfficeArt image identifier the XLS writer assigns to these bytes.
    #[must_use]
    pub fn image_uid(data: &[u8]) -> [u8; 16] {
        image::write::digest(data).bytes()
    }

    /// Read the one-based picture referenced by an OfficeArt shape.
    ///
    /// # Errors
    ///
    /// Returns a typed OfficeArt error for an invalid or unavailable BLIP.
    pub fn get(&self, id: u32) -> litchi_odraw::Result<Option<image::File<'_>>> {
        let Some(&at) = id.checked_sub(1).and_then(|i| self.starts.get(i as usize)) else {
            return Ok(None);
        };
        let limits = image::Limits::default();
        let (record, _) = Record::parse(&self.bytes, at, limits.record_limits())?;
        image::record(&record, limits).map(Some)
    }
}

impl crate::Package {
    /// Index the workbook's OfficeArt picture store without decoding the pictures.
    ///
    /// # Errors
    ///
    /// Returns an error if the globals or the drawing group are unreadable.
    pub fn drawing_pictures(&self) -> crate::package::Result<Option<Pictures>> {
        self.sheet_feature_reader()?.pictures()
    }
}

impl Reader<'_> {
    /// Index the picture store in the captured workbook without decoding its BLIPs.
    ///
    /// # Errors
    ///
    /// Returns an error when its OfficeArt drawing group is unreadable.
    pub fn pictures(&self) -> crate::package::Result<Option<Pictures>> {
        let Some(group) = Group::parse(&self.bytes, &self.globals)? else {
            return Ok(None);
        };
        let Some((_, entries)) = group.store()? else {
            return Ok(None);
        };
        Ok(Some(Pictures {
            defaults: group.picture_defaults(),
            info: entries.iter().map(|e| (e.win, e.size)).collect(),
            bytes: group.bytes,
            starts: entries.into_iter().map(|e| e.at).collect(),
        }))
    }
}

/// Source cropping in signed 16.16 units and the frame’s click target.
/// An absent assignment leaves the existing property alone.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct PictureFormat {
    /// Fractions cropped from the left, top, right and bottom edges.
    pub crop: [Option<i32>; 4],
    /// External click target. An empty string removes the link.
    pub hyperlink: Option<String>,
}

/// A picture frame and its shared image reference.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct PictureFrame {
    /// Common worksheet drawing properties.
    pub drawing: Drawing,
    /// Effective picture properties.
    pub format: PictureFormat,
    /// One-based picture store entry, including object and control previews.
    pub source_picture_id: Option<u32>,
    /// Image suitable for replay as a standalone picture.
    pub picture_id: Option<u32>,
    /// The frame carries OfficeArt properties beyond the drawing and format projections.
    pub extra_properties: bool,
}

pub(super) const SIDES: [Id; 4] = [
    Id::BlipCropFromLeft,
    Id::BlipCropFromTop,
    Id::BlipCropFromRight,
    Id::BlipCropFromBottom,
];

impl Group {
    pub(super) fn picture_defaults(&self) -> PictureFormat {
        let mut format = PictureFormat::default();
        let mut at = 8;
        while let Ok((record, next)) = Record::parse(&self.bytes, at, Default::default()) {
            at += next;
            if matches!(record.raw_kind(), 0xf00b | 0xf121 | 0xf122)
                && let Ok(props) = Props::parse(&record, Default::default())
            {
                for (side, id) in format.crop.iter_mut().zip(SIDES) {
                    *side = props.get_int(id).or(*side);
                }
            }
        }
        format
    }
}

impl PictureFormat {
    pub(super) fn read(object: &Object, defaults: &Self, limits: &crate::SourceLimits) -> Self {
        let scalar = |id: Id| object.prop(id.raw()).map(|p| p.value as i32);
        let mut crop = defaults.crop;
        for (side, id) in crop.iter_mut().zip(SIDES) {
            *side = scalar(id).or(*side);
        }
        let hyperlink = object
            .prop(Id::Hyperlink.raw())
            .and_then(|p| p.complex.as_deref())
            .and_then(|data| {
                // OfficeArt IHlink is an HLink without the BIFF cell range.
                let mut payload = vec![0; 8];
                payload.extend_from_slice(data);
                let link = crate::hyperlinks::parse_hlink_record(&payload, limits).ok()?;
                let address = link.address()?;
                Some(match (link.moniker(), link.location()) {
                    (None, _) => format!("#{address}"),
                    (_, Some(fragment)) => format!("{address}#{fragment}"),
                    _ => address.to_owned(),
                })
            });
        Self { crop, hyperlink }
    }
}

impl Reader<'_> {
    /// Read a sheet's picture frames using the workbook's indexed picture store.
    ///
    /// # Errors
    /// Returns an error for an invalid sheet or malformed drawing records.
    pub fn picture_frames(
        &self,
        sheet: usize,
        store: Option<&Pictures>,
    ) -> crate::package::Result<Vec<PictureFrame>> {
        if stream::has_no_drawings(&self.bytes, self.globals.worksheet(sheet)?)? {
            return Ok(Vec::new());
        }
        let Some(block) = Block::parse(&self.bytes, &self.worksheet(sheet)?.layout)? else {
            return Ok(Vec::new());
        };
        let empty = PictureFormat::default();
        let defaults = store.map_or(&empty, |s| &s.defaults);
        let mut frames = Vec::new();
        for object in &block.objects {
            if let Some(drawing) =
                read::drawing_of(object, store.map_or(&[], |s| s.info.as_slice()))
                && drawing.kind == DrawingKind::Picture
            {
                let source_picture_id = object.prop(0x0104).map(|p| p.value);
                let picture_id = source_picture_id.filter(|_| {
                    object.ole.is_none()
                        && object.flags & 0x10 == 0
                        && object.shape_type == 75
                        && !object.prop(0x0106).is_some_and(|p| p.value & 0xe != 0)
                });
                let format = PictureFormat::read(object, defaults, &self.limits);
                let extra_properties = object.props.iter().any(|p| match p.id {
                    4 | 0x100..=0x104 | 0x380 | 0x381 => false,
                    0x382 => format.hyperlink.is_none(),
                    0x3bf => p.value & !0x80008 != 0,
                    _ => true,
                });
                frames.push(PictureFrame {
                    drawing,
                    source_picture_id,
                    picture_id,
                    format,
                    extra_properties,
                });
            }
        }
        Ok(frames)
    }
}
