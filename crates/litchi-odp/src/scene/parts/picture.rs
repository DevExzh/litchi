//! Resolve and reuse the source of a picture frame.
use crate::scene::{Object, PictureSource, Scene};
use litchi_odf_common::media::authoring::Format;
use litchi_odf_common::namespace::{DRAWNS, OFFICENS};
use quick_xml::{
    NsReader,
    events::Event,
    name::{Namespace, PrefixDeclaration, ResolveResult},
};

impl crate::Package {
    /// Reuse an identical picture, or reserve a new path on this package.
    #[doc(hidden)]
    pub fn picture_source(
        &self,
        bytes: Vec<u8>,
        format: Format,
    ) -> litchi_core::Result<PictureSource> {
        use litchi_odf_common::media::authoring::allocate_picture_path;
        let archive = self.owned_package().package()?;
        let manifest = archive.manifest();
        for (path, entry) in &manifest.entries {
            if path.starts_with("Pictures/")
                && entry.media_type == format.media_type()
                && archive.member_materialized_size(path)? == Some(bytes.len() as u64)
                && archive.get_file(path)? == bytes
            {
                return Ok(PictureSource::Package(path.clone()));
            }
        }
        let path = allocate_picture_path(format.extension(), |path| {
            archive.has_file(path) || manifest.entries.contains_key(path)
        })?;
        Ok(PictureSource::Embedded {
            path,
            bytes: bytes.into(),
        })
    }

    /// Read a bounded prefix of an embedded image. Never follow a link.
    #[doc(hidden)]
    pub fn picture_prefix<'a>(&'a self, href: &str, buffer: &'a mut [u8]) -> Option<&'a [u8]> {
        let path = litchi_odf_common::package::resolve_package_path(href).ok()?;
        self.owned_package().member_prefix(&path, buffer)
    }
}

impl Scene {
    /// Text following the first image's inline data start tag. Consumers
    /// can stop after the header, before scanning a large base64 payload.
    #[doc(hidden)]
    pub fn inline_picture<'a>(&self, xml: &'a str, object: &Object) -> Option<&'a [u8]> {
        let mut reader = NsReader::from_str(xml.get(object.range())?);
        for (prefix, uri) in [
            (&self.prefixes.draw, DRAWNS),
            (&self.prefixes.office, OFFICENS),
        ] {
            if let Some(p) = prefix {
                reader
                    .resolver_mut()
                    .add(
                        PrefixDeclaration::Named(p.as_bytes()),
                        Namespace(uri.as_bytes()),
                    )
                    .ok()?;
            }
        }
        let mut depth = 0usize;
        let mut image = false;
        loop {
            let (ns, event) = reader.read_resolved_event().ok()?;
            match event {
                Event::Start(tag) => {
                    if depth == 1
                        && tag.local_name().as_ref() == b"image"
                        && matches!(ns, ResolveResult::Bound(n) if n.as_ref()==DRAWNS.as_bytes())
                    {
                        image = true;
                    }
                    if image
                        && depth == 2
                        && tag.local_name().as_ref() == b"binary-data"
                        && matches!(ns, ResolveResult::Bound(n) if n.as_ref()==OFFICENS.as_bytes())
                    {
                        return Some(reader.get_ref());
                    }
                    depth += 1;
                },
                Event::End(_) if image && depth == 2 => return None,
                Event::End(_) => depth = depth.checked_sub(1)?,
                Event::Eof => return None,
                _ => {},
            }
        }
    }
}
