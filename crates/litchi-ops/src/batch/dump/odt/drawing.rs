//! Emit at most one primary image per frame. Subsequent uses reference the
//! package member allocated by the first replayed add.
use super::super::{BatchItem, Command, ElementKind, Node, Out, Result};
use crate::format::odt::write::drawing;
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_odf_common::media::authoring::Format;
use litchi_odt::body::Attribute;
use std::collections::HashMap;

const MAX_PAYLOAD: usize = 8 * 1024 * 1024;

enum Picture {
    Unsupported,
    Member(String),
    Pending(Format, usize, String),
}

#[derive(Default)]
pub(in crate::batch::dump) struct Frames {
    seen: HashMap<String, Picture>,
    pub(super) nested: bool,
    next: [usize; 3],
    added: Vec<(String, Format, usize, usize)>,
    cached: usize,
    emitted: bool,
    warned: bool,
    warned_object: bool,
    partial: bool,
    payload: usize,
}

impl Frames {
    pub(super) fn checkpoint(&self) -> (usize, [usize; 3], usize) {
        (self.added.len(), self.next, self.payload)
    }

    pub(super) fn rollback(
        &mut self,
        (added, next, payload): (usize, [usize; 3], usize),
        items: &mut [BatchItem<'static>],
    ) {
        for (key, format, len, at) in self.added.drain(added..) {
            self.seen.remove(&key);
            // Move the encoded payload out of the discarded command. Bound
            // the cache independently of the pictures retained in the dump.
            if self.cached + len <= MAX_PAYLOAD
                && let Some(props) = items[at].props.take()
            {
                for (name, value) in props {
                    if name.as_str() == "src"
                        && let crate::PropValue::Text(text) = value
                    {
                        self.cached += len;
                        self.seen
                            .insert(key, Picture::Pending(format, len, text.into_owned()));
                        break;
                    }
                }
            }
        }
        self.next = next;
        self.payload = payload;
    }

    #[inline(never)]
    fn source(&mut self, node: &Node<'_>, deferred: Option<usize>) -> Option<String> {
        let native = node.as_odt()?;
        let child = native.leaf()?;
        let path = child
            .attribute(Attribute::Href)
            .and_then(|s| litchi_odf_common::package::resolve_package_path(&s).ok());
        let (format, len, src) = match path.as_ref().and_then(|p| self.seen.get_mut(p)) {
            Some(Picture::Unsupported) => return None,
            Some(Picture::Member(src)) => return Some(src.clone()),
            Some(Picture::Pending(format, len, src)) => {
                if self.payload + *len > MAX_PAYLOAD {
                    return None;
                }
                self.cached -= *len;
                (*format, *len, std::mem::take(src))
            },
            None => {
                // Avoid inflating the same unusable image for each occurrence.
                if let Some(path) = &path {
                    self.seen.insert(path.clone(), Picture::Unsupported);
                }
                #[cfg(test)]
                READS.set(READS.get() + 1);
                let bytes = drawing::picture_data(native)?;
                let format = Format::sniff(&bytes)?;
                if bytes.len() > 2 * 1024 * 1024
                    || self.payload + bytes.len() > MAX_PAYLOAD
                    || crate::format::odf_picture::dimensions(&bytes).is_err()
                {
                    return None;
                }
                (
                    format,
                    bytes.len(),
                    format!(
                        "data:{};base64,{}",
                        format.media_type(),
                        STANDARD.encode(bytes)
                    ),
                )
            },
        };
        self.payload += len;
        let n = &mut self.next[format as usize];
        *n += 1;
        if let Some(path) = path {
            if let Some(at) = deferred {
                self.added.push((path.clone(), format, len, at));
            }
            self.seen.insert(
                path,
                Picture::Member(format!("odf:Pictures/image{n}.{}", format.extension())),
            );
        }
        Some(src)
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
        let (format, partial) = if let Some((format, partial)) =
            child.as_odt().and_then(drawing::dump_format)
        {
            (Some(format), partial)
        } else if out.marks.blocks.heading_inlines
            && kind == ElementKind::TextBox
            && let Some(leaf) = child.as_odt().and_then(|n| n.leaf())
            && let Some(parent) = leaf.parent()
            && !parent.needs_frame_context()
            && match parent.attribute(Attribute::AnchorType).as_deref() {
                Some("as-char") => !parent.relative_extent(true) && !parent.relative_extent(false),
                // Word also marks fixed-size text boxes as scalable.
                // Preserve their explicit size and paragraph anchor.
                Some("paragraph") => {
                    parent.attribute(Attribute::Width).is_some()
                        && parent.attribute(Attribute::Height).is_some()
                        && !parent.frame_style().missing
                },
                _ => false,
            }
        {
            super::metadata::warn(
                out,
                "dump kept the text box in an ODT heading without its internal structure, relative sizing or full formatting",
                None,
            );
            (None, false)
        } else {
            out.skip(frame);
            return Ok(());
        };
        let mut props = out.props_from(&child, kind, Command::Add, &["src", "text"], format)?;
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
            let Some(src) = out
                .frames
                .source(&child, out.marks.blocks.writing.then_some(out.items.len()))
            else {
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
    } else if !out.frames.warned_object
        && frame
            .as_odt()
            .and_then(|n| n.leaf())
            .is_some_and(|f| f.has_embedded_object())
    {
        out.frames.warned_object = true;
        out.warnings.push(crate::Error::new(
            crate::Code::UnsupportedElement,
            "dump kept a preview but omitted the embedded ODT object or chart. Save the object separately before replay",
        ));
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

#[cfg(test)]
thread_local! {
    static READS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[cfg(test)]
#[test]
fn a_shared_picture_is_read_once_even_if_its_first_section_gives_way() {
    use crate::{Key, NewNode, create};
    use litchi_core::FileFormat;
    let blank = create(FileFormat::Odt).unwrap();
    let section = |file: &crate::File, name: &str| {
        file.add(
            "/body",
            NewNode::wire("section").prop(Key::wire("name"), name.to_owned()),
        )
        .unwrap()
        .file
    };
    let first = section(&blank, "first");
    let png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";
    let pic = NewNode::wire("picture").prop(Key::wire("src"), png);
    let first = first.add("/body/section[1]/p[1]", pic).unwrap().file;
    let member = first
        .get("/body/section[1]/p[1]/frame[1]/picture[1]")
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == "src")
        .unwrap()
        .to_string();
    let second = section(&first, "second")
        .add(
            "/body/section[2]/p[1]",
            NewNode::wire("picture").prop(Key::wire("src"), format!("odf:{member}")),
        )
        .unwrap()
        .file;
    let mut out = Out::new(FileFormat::Odt);
    out.marks.blocks.writing = true;
    let before = out.frames.checkpoint();
    READS.set(0);
    for i in 1..=2 {
        let path = format!("/body/section[{i}]/p[1]");
        emit(
            &mut out,
            &second.get(&format!("{path}/frame[1]")).unwrap(),
            &path,
        )
        .unwrap();
        if i == 1 {
            out.frames.rollback(before, &mut out.items);
            out.items.clear();
        }
    }
    assert_eq!(READS.get(), 1);
    assert_eq!(
        out.items[0]
            .props
            .as_ref()
            .unwrap()
            .get(Key::wire("src"))
            .unwrap()
            .as_text(),
        Some(png)
    );
}
