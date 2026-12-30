//! Duplicate complete note and comment entries. Keep Word's comment thread
//! and durable identifiers in step with the copied paragraphs.
use crate::picture_spans::{attribute_named, with_attribute};
use crate::{Error, Result, document::substitute::StoryKind, part_scan};
use std::collections::HashMap;

fn damaged() -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "copy annotation",
        "repair the missing or ambiguous note, comment or reply in Word",
    )
}

fn set(tag: &mut Vec<u8>, key: &str, value: &str) -> Result<()> {
    let name = attribute_named(tag, key).ok_or_else(damaged)?;
    *tag = with_attribute(tag, &name, value).ok_or_else(damaged)?;
    Ok(())
}

impl super::Edit {
    /// Copy the note and comment entries of one main document fragment.
    ///
    /// # Errors
    /// Refuses missing entries or an incomplete comment thread.
    #[doc(hidden)]
    #[inline(never)]
    pub fn copy_annotations(
        &mut self,
        references: &HashMap<(StoryKind, u32), (u32, u8)>,
        next: &mut dyn FnMut() -> Option<u32>,
    ) -> Result<usize> {
        use StoryKind::{Comments, Endnotes, Footnotes};
        let mut paragraphs = HashMap::<String, String>::new();
        let mut durable = HashMap::<String, String>::new();
        let mut bytes = 0usize;
        for (suffix, element, kind) in [
            ("/footnotes", "footnote", Footnotes),
            ("/endnotes", "endnote", Endnotes),
            ("/comments", "comment", Comments),
            ("/commentsExtended", "commentEx", Comments),
            ("/commentsIds", "commentId", Comments),
            ("/commentsExtensible", "commentExtensible", Comments),
        ] {
            let count = references.keys().filter(|(k, _)| *k == kind).count();
            if count == 0 {
                continue;
            }
            let core = matches!(element, "footnote" | "endnote" | "comment");
            let name = {
                let main = self.package().main_document_part()?;
                let mut parts = main
                    .rels()
                    .iter()
                    .filter(|r| r.reltype().ends_with(suffix) && !r.is_external());
                let Some(rel) = parts.next() else {
                    if core {
                        return Err(damaged());
                    }
                    continue;
                };
                if parts.next().is_some() {
                    return Err(damaged());
                }
                rel.target_partname()?
            };
            let before = self.package().get_part(&name)?.blob_arc();
            let tree = part_scan::scan(&before, 1)?;
            let mut added = Vec::new();
            let mut found = std::collections::HashSet::new();
            // The modern comment parts are outside the Word story inventory.
            let mut reserved = std::collections::HashSet::new();
            if element == "commentId" {
                for child in tree.children(0) {
                    if let Some(id) = tree.elements[child].attribute(b"durableId") {
                        reserved.insert(u32::from_str_radix(id, 16).map_err(|_| damaged())?);
                    }
                }
            }
            let mut fresh = || {
                loop {
                    let id = next().ok_or_else(damaged)?;
                    if !reserved.contains(&id) {
                        return Ok::<u32, Error>(id);
                    }
                }
            };
            for child in tree.children(0) {
                let e = &tree.elements[child];
                if !e.is(element.as_bytes()) {
                    continue;
                }
                let mut tag = before[e.start..e.tag_end].to_vec();
                if core {
                    let Some(id) = e
                        .attribute(b"id")
                        .and_then(|s| s.trim().parse::<u32>().ok())
                    else {
                        continue;
                    };
                    let Some((new, _)) = references.get(&(kind, id)) else {
                        continue;
                    };
                    if !found.insert(id) || e.attribute(b"type").is_some_and(|v| v != "normal") {
                        return Err(damaged());
                    }
                    set(&mut tag, "id", &new.to_string())?;
                } else if element == "commentExtensible" {
                    let Some(new) = e.attribute(b"durableId").and_then(|k| durable.get(k)) else {
                        continue;
                    };
                    set(&mut tag, "durableId", new)?;
                } else {
                    let Some(new) = e.attribute(b"paraId").and_then(|k| paragraphs.get(k)) else {
                        continue;
                    };
                    set(&mut tag, "paraId", new)?;
                    if let Some(parent) = e.attribute(b"paraIdParent") {
                        set(
                            &mut tag,
                            "paraIdParent",
                            paragraphs.get(parent).ok_or_else(damaged)?,
                        )?;
                    }
                    if let Some(old) = e.attribute(b"durableId") {
                        let new = format!("{:08X}", fresh()?);
                        set(&mut tag, "durableId", &new)?;
                        durable.insert(old.to_owned(), new);
                    }
                }
                added.extend(tag);
                let mut cursor = e.tag_end;
                if core {
                    let inner = &before[e.start..e.end];
                    let body = part_scan::scan(inner, 256)?;
                    for item in body.elements.iter().skip(1) {
                        if matches!(item.local.as_ref(), b"object" | b"chart" | b"sdt" | b"pict")
                            || item.attribute(b"id").is_some()
                                && !matches!(
                                    item.local.as_ref(),
                                    b"docPr" | b"cNvPr" | b"hyperlink"
                                )
                        {
                            return Err(Error::refused(
                                litchi_core::edit::RefusalKind::UnsupportedContent,
                                "copy annotation",
                                "copy notes or comments with nested objects or ranges in Word",
                            ));
                        }
                        if item.attributes.is_empty() {
                            continue;
                        }
                        let mut tag = inner[item.start..item.tag_end].to_vec();
                        for (key, local) in [
                            ("paraId", b"paraId".as_slice()),
                            ("textId", b"textId"),
                            ("anchorId", b"anchorId"),
                            ("editId", b"editId"),
                        ] {
                            if let Some(old) = item.attribute(local) {
                                let new = format!("{:08X}", fresh()?);
                                set(&mut tag, key, &new)?;
                                if kind == Comments && key == "paraId" {
                                    paragraphs.insert(old.to_owned(), new);
                                }
                            }
                        }
                        if item.is(b"docPr") {
                            set(&mut tag, "id", &fresh()?.to_string())?;
                        }
                        added.extend_from_slice(&before[cursor..e.start + item.start]);
                        added.extend(tag);
                        cursor = e.start + item.tag_end;
                    }
                }
                added.extend_from_slice(&before[cursor..e.end]);
            }
            if core && found.len() != count {
                return Err(damaged());
            }
            if !added.is_empty() {
                let at = tree.root()?.close;
                let after = part_scan::splice(&before, at, at, &added);
                bytes += before.len() + after.len();
                self.package_mut().get_part_mut(&name)?.set_blob(after);
            }
        }
        Ok(bytes)
    }
}
