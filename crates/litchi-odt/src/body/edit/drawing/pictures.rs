//! Stage frame image sources and publish only the affected package members.
use super::{
    BodyEdits, Claim, Kind, Node, Ns, Result, direct_children, invalid, start_tag_range, tag, xml,
};
use crate::body::Attribute;
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_odf_common::{
    core::OwnedPackage,
    media::authoring::{allocate_picture_path_from, validate_payload},
    package::edit::{append_pictures, prune_pictures},
};
use std::ops::Range;

#[derive(Debug, Default)]
pub(in crate::body::edit) struct Pictures {
    additions: Vec<(String, Vec<u8>)>,
    staged: std::collections::HashSet<String>,
    removed: Vec<String>,
    next: [u32; 3],
    pub(in crate::body::edit) objects:
        Vec<crate::package::resource_gc::EmbeddedResourceGcCandidate>,
}

impl Pictures {
    pub(in crate::body::edit) fn removed(&mut self, target: Node<'_>) {
        if let Some(href) = target.attribute(Attribute::Href) {
            self.removed.push(href.into_owned());
        }
    }

    #[cold]
    #[inline(never)]
    pub(in crate::body::edit) fn publish(self, mut bytes: Vec<u8>) -> Result<Vec<u8>> {
        if !self.additions.is_empty() {
            let additions: Vec<_> = self
                .additions
                .iter()
                .map(|(path, data)| (path.as_str(), data.as_slice()))
                .collect();
            bytes = append_pictures(&OwnedPackage::from_bytes(bytes)?, &additions)?;
        }
        let bytes = prune_pictures(bytes, &self.removed)?;
        if self.objects.is_empty() {
            return Ok(bytes);
        }
        let package = crate::Package::from_vec(bytes)?;
        let doc = package.document()?;
        let plan = crate::package::resource_gc::plan_for(package, &self.objects, true)?;
        if !plan.is_applicable() {
            return Err(litchi_core::Error::Unsupported("the embedded object or preview may still be in use or protected. Check package references and protection in Writer".into()));
        }
        plan.apply_to_package(doc.transaction_package())
    }
}

impl Node<'_> {
    fn binary(self) -> Option<Range<usize>> {
        if self.kind() != Kind::Image || self.is_empty_element() {
            return None;
        }
        let range = self.content_range();
        let raw = &self.body.content()[range.clone()];
        let (_, r) = direct_children(raw).ok()?.into_iter().find(|(name, _)| {
            self.body
                .prefixes()
                .is(name.as_bytes(), Ns::Office, "binary-data")
        })?;
        let tag = &raw[r.clone()];
        let start = xml::tag_end(tag.as_bytes(), 0)?;
        Some(range.start + r.start + start..range.start + r.start + tag.rfind("</")?)
    }

    #[doc(hidden)]
    pub fn inline_picture(self) -> Option<Vec<u8>> {
        let data = &self.body.content()[self.binary()?];
        let data: Vec<_> = data.bytes().filter(|b| !b.is_ascii_whitespace()).collect();
        STANDARD.decode(data).ok()
    }
}

impl BodyEdits {
    pub(crate) fn detached_objects(
        &mut self,
        candidates: Vec<crate::package::resource_gc::EmbeddedResourceGcCandidate>,
    ) {
        self.pictures
            .get_or_insert_with(Box::default)
            .objects
            .extend(candidates);
    }

    pub(in crate::body::edit) fn removed_pictures(&mut self, target: Node<'_>) {
        // Descendants occupy consecutive slots in the body index.
        let end = target.range().end;
        let mut index = target.id().index();
        while let Some(node) = target.body().node(crate::body::NodeId(index as u32)) {
            if node.range().start >= end {
                break;
            }
            if node.kind() == Kind::Image && node.attribute(Attribute::Href).is_some() {
                self.pictures.get_or_insert_with(Box::default).removed(node);
            }
            index += 1;
        }
    }

    #[cold]
    #[inline(never)]
    pub(super) fn reuse_picture(
        &self,
        source: &OwnedPackage,
        body: super::Body<'_>,
        path: &str,
    ) -> Result<String> {
        let archive = source.package()?;
        let staged = self
            .pictures
            .as_ref()
            .is_some_and(|media| media.staged.contains(path));
        if self.styles.shared
            || !path.starts_with("Pictures/")
            || litchi_odf_common::package::resolve_package_path(path)? != path
            || !(staged
                || archive.has_file(path)
                    && archive
                        .manifest()
                        .get_media_type(path)
                        .is_some_and(|s| s.starts_with("image/")))
        {
            return Err(invalid("unknown ODT picture resource"));
        }
        Ok(image_element(
            body,
            &litchi_odf_common::drawing::style::escape_attribute(path),
        ))
    }

    #[cold]
    #[inline(never)]
    pub(super) fn stage_picture(
        &mut self,
        source: &OwnedPackage,
        body: super::Body<'_>,
        bytes: Vec<u8>,
        child: Option<Node<'_>>,
    ) -> Result<String> {
        let format = validate_payload(&bytes)?;
        let p = body.prefixes();
        let draw = p.prefix(Ns::Draw);

        let office = p.prefix(Ns::Office);
        if child.is_some_and(|c| c.kind() != Kind::Image) {
            return Err(invalid("expected an image"));
        }
        if let Some(image) = child
            && image.raw_attribute(Ns::Draw, "mime-type").is_some()
        {
            self.edit_mut(image.id()).attributes.push((
                Ns::Draw,
                "mime-type",
                Some(format.media_type().to_owned()),
            ));
        }
        if let Some(image) = child
            && let Some(range) = image.binary()
        {
            self.claim(body, image.id(), range.clone(), Claim::Whole)?;
            self.fields.push((range, STANDARD.encode(bytes)));
            return Ok(String::new());
        }
        if self.styles.shared {
            if child.is_some() {
                return Err(invalid("expected inline picture data"));
            }
            let mut out = String::new();
            tag(&mut out, "<", draw, "image><");
            tag(&mut out, "", office, "binary-data>");
            STANDARD.encode_string(bytes, &mut out);
            tag(&mut out, "</", office, "binary-data>");
            tag(&mut out, "</", draw, "image>");
            return Ok(out);
        }
        let media = self.pictures.get_or_insert_with(Box::default);
        let archive = source.package()?;
        let path = allocate_picture_path_from(
            format.extension(),
            &mut media.next[format as usize],
            |name| archive.has_file(name) || archive.manifest().entries.contains_key(name),
        )?;
        media.staged.insert(path.clone());
        media.additions.push((path.clone(), bytes));
        if let Some(image) = child {
            media.removed(image);
            self.claim(body, image.id(), start_tag_range(image), Claim::StartTag)?;
            self.edit_mut(image.id())
                .attributes
                .push((Ns::Xlink, "href", Some(path)));
            Ok(String::new())
        } else {
            Ok(image_element(body, &path))
        }
    }
}

fn image_element(body: super::Body<'_>, path: &str) -> String {
    let draw = body.prefixes().prefix(Ns::Draw);
    let x = body.prefixes().prefix(Ns::Xlink);
    format!(
        r#"<{draw}:image {x}:href="{path}" {x}:type="simple" {x}:show="embed" {x}:actuate="onLoad"/>"#
    )
}
