//! Emit at most one primary image per frame. Subsequent uses reference the
//! package member allocated by the first replayed add.
use super::super::{Command, ElementKind, Node, Out, Result};
use crate::format::odt::write::drawing;
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_odf_common::media::authoring::Format;
use std::collections::HashMap;

#[derive(Default)]
pub(in crate::batch::dump) struct Frames {
    seen: HashMap<String, String>,
    pub(super) nested: bool,
    next: [usize; 3],
    emitted: bool,
    warned: bool,
    payload: usize,
}

impl Frames {
    #[inline(never)]
    fn source(&mut self, node: &Node<'_>) -> Option<String> {
        let native = node.as_odt()?;
        let child = native.leaf()?;
        let path = child
            .attribute(litchi_odt::body::Attribute::Href)
            .and_then(|s| litchi_odf_common::package::resolve_package_path(&s).ok());
        if let Some(src) = path.as_ref().and_then(|p| self.seen.get(p)) {
            return (!src.is_empty()).then(|| src.clone());
        }
        // Avoid inflating the same unusable image for each occurrence.
        if let Some(path) = &path {
            self.seen.insert(path.clone(), String::new());
        }
        let bytes = drawing::picture_data(native)?;
        let format = Format::sniff(&bytes)?;
        if bytes.len() > 2 * 1024 * 1024
            || self.payload + bytes.len() > 8 * 1024 * 1024
            || crate::format::odf_picture::dimensions(&bytes).is_err()
        {
            return None;
        }
        self.payload += bytes.len();
        let n = &mut self.next[format as usize];
        *n += 1;
        if let Some(path) = path {
            self.seen.insert(
                path,
                format!("odf:Pictures/image{n}.{}", format.extension()),
            );
        }
        Some(format!(
            "data:{};base64,{}",
            format.media_type(),
            STANDARD.encode(bytes)
        ))
    }
}

fn warn(out: &mut Out) {
    if !out.frames.warned {
        out.frames.warned = true;
        out.warnings.push(crate::Error::new(
            crate::Code::UnsupportedElement,
            "dump skipped unsupported ODT frame content or frames above replay limits",
        ));
    }
}

#[inline(never)]
pub(in crate::batch::dump) fn emit(out: &mut Out, frame: &Node<'_>, path: &str) -> Result<()> {
    let mut added = false;
    for child in super::super::children(frame) {
        let child = child?;
        let kind = child.kind();
        if added || !matches!(kind, ElementKind::Picture | ElementKind::TextBox) {
            warn(out);
            continue;
        }
        let mut props = out.props(&child, kind, Command::Add, &["src", "text"])?;
        if kind == ElementKind::TextBox {
            let text = super::super::text(&child)?;
            if child
                .as_odt()
                .and_then(|n| n.leaf())
                .is_some_and(|n| n.xml().contains(":frame"))
            {
                warn(out);
            }
            props.push(crate::Key::wire("text"), text);
        }
        if props.iter().any(|(key, v)| {
            v.as_text().is_some_and(|text| {
                text.len() > 256 * 1024
                    || (matches!(key.as_str(), "width" | "height")
                        && crate::value::Length::parse(text).is_ok_and(|n| n.emu() <= 0))
            })
        }) {
            warn(out);
            continue;
        }
        if kind == ElementKind::Picture {
            let Some(src) = out.frames.source(&child) else {
                warn(out);
                continue;
            };
            props.push(crate::Key::wire("src"), src);
        }
        out.add(path, kind, props);
        added = true;
        out.frames.emitted = true;
        out.frames.nested |= !path.starts_with("/body/p[");
    }
    if !added {
        warn(out);
    }
    Ok(())
}

pub(in crate::batch::dump) fn budget(out: &mut Out, blank: &crate::File) -> Result<()> {
    if out.frames.emitted {
        let limits = crate::transaction::SemanticLimits::default();
        if out.items.len() >= limits.max_operations()
            || !super::history::fits(out, blank, 0, limits.max_snapshot_bytes())?
        {
            out.items
                .retain(|item| !matches!(item.kind.as_deref(), Some("picture" | "textbox")));
            out.frames.nested = false;
            warn(out);
        }
    }
    Ok(())
}
