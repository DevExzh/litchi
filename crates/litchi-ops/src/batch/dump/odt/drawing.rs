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
    added: Vec<String>,
    emitted: bool,
    warned: bool,
    partial: bool,
    payload: usize,
}

impl Frames {
    pub(super) fn checkpoint(&self) -> (usize, [usize; 3], usize) {
        (self.added.len(), self.next, self.payload)
    }

    pub(super) fn rollback(&mut self, (added, next, payload): (usize, [usize; 3], usize)) {
        for key in self.added.drain(added..) {
            self.seen.remove(&key);
        }
        self.next = next;
        self.payload = payload;
    }

    #[inline(never)]
    fn source(&mut self, node: &Node<'_>, deferred: bool) -> Option<String> {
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
            if deferred {
                self.added.push(path.clone());
            }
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

pub(super) fn warn(out: &mut Out) {
    if !out.frames.warned {
        out.frames.warned = true;
        out.warnings.push(crate::Error::new(
            crate::Code::UnsupportedElement,
            "dump skipped linked pictures, unsupported ODT frame content or frames above replay limits",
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
        let Some((format, partial)) = child.as_odt().and_then(drawing::dump_format) else {
            out.skip(frame);
            return Ok(());
        };
        let mut props =
            out.props_from(&child, kind, Command::Add, &["src", "text"], Some(format))?;
        if kind == ElementKind::TextBox {
            props.push(crate::Key::wire("text"), super::super::text(&child)?);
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
            let Some(src) = out.frames.source(&child, out.marks.blocks.writing) else {
                warn(out);
                continue;
            };
            props.push(crate::Key::wire("src"), src);
        }
        if partial && !std::mem::replace(&mut out.frames.partial, true) {
            out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedProperty,
                "dump left out borders, spacing, fills, crop, reference areas or other formatting of ODT frames",
            ));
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
    if !fits(out, blank)? {
        out.items
            .retain(|item| !matches!(item.kind.as_deref(), Some("picture" | "textbox")));
        out.frames.nested = false;
        if std::mem::take(&mut out.frames.emitted) {
            out.frames.seen.clear();
            out.frames.next = [0; 3];
            out.frames.payload = 0;
            warn(out);
        }
        if !fits(out, blank)? {
            super::marks::remove(out);
        }
    }
    Ok(())
}

/// Whether the batch has frames or marks, which a lack of room removes.
pub(super) fn gives_way(out: &Out) -> bool {
    out.frames.emitted || out.marks.emitted
}

/// Whether the batch stays within the replay limits. Without frames and marks
/// it is the plain text, which has its own checks.
fn fits(out: &mut Out, blank: &crate::File) -> Result<bool> {
    if !gives_way(out) {
        return Ok(true);
    }
    let limits = crate::transaction::SemanticLimits::default();
    Ok(out.items.len() < limits.max_operations()
        && super::history::fits(out, blank, 0, limits.max_snapshot_bytes())?)
}
