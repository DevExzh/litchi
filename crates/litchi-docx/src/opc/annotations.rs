//! Duplicate complete note and comment entries. Keep Word's comment thread
//! and durable identifiers in step with the copied paragraphs.
use crate::picture_spans::{attribute_named, with_attribute};
use crate::{Error, Result, document::substitute::StoryKind, part_scan};
use std::collections::{HashMap, HashSet};

#[cold]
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

// IDs are refreshed both in a story and in the extensions keyed by it.
#[inline(never)]
fn fresh(next: &mut dyn FnMut() -> Option<u32>, reserved: &HashSet<u32>) -> Result<u32> {
    loop {
        let id = next().ok_or_else(damaged)?;
        if !reserved.contains(&id) {
            return Ok(id);
        }
    }
}

#[inline(never)]
fn mapped<'a>(ids: &'a HashMap<String, String>, id: &str) -> Option<&'a str> {
    ids.get(id).map(String::as_str)
}

#[inline(never)]
fn copy_body(
    inner: &[u8],
    out: &mut Vec<u8>,
    next: &mut dyn FnMut() -> Option<u32>,
    paragraphs: &mut HashMap<String, String>,
    comment: bool,
) -> Result<()> {
    let body = part_scan::scan(inner, 256)?;
    let mut cursor = body.root()?.tag_end;
    for item in body.elements.iter().skip(1) {
        if matches!(item.local.as_ref(), b"object" | b"chart" | b"sdt" | b"pict")
            || item.attribute(b"id").is_some()
                && !matches!(item.local.as_ref(), b"docPr" | b"cNvPr" | b"hyperlink")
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
        for (name, old) in &item.attributes {
            let key = match name.as_ref() {
                b"paraId" => "paraId",
                b"textId" => "textId",
                b"anchorId" => "anchorId",
                b"editId" => "editId",
                b"id" if item.is(b"docPr") => "id",
                _ => continue,
            };
            let id = next().ok_or_else(damaged)?;
            let value = if key == "id" {
                id.to_string()
            } else {
                format!("{id:08X}")
            };
            if comment && key == "paraId" {
                paragraphs.insert(old.clone(), value.clone());
            }
            set(&mut tag, key, &value)?;
        }
        out.extend_from_slice(&inner[cursor..item.start]);
        out.extend(tag);
        cursor = item.tag_end;
    }
    out.extend_from_slice(&inner[cursor..]);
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
            let mut found = HashSet::new();
            // The modern comment parts are outside the Word story inventory.
            let mut reserved = HashSet::new();
            if element == "commentId" {
                for child in tree.children(0) {
                    if let Some(id) = tree.elements[child].attribute(b"durableId") {
                        reserved.insert(u32::from_str_radix(id, 16).map_err(|_| damaged())?);
                    }
                }
            }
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
                    let Some(new) = e.attribute(b"durableId").and_then(|k| mapped(&durable, k))
                    else {
                        continue;
                    };
                    set(&mut tag, "durableId", new)?;
                } else {
                    let Some(new) = e.attribute(b"paraId").and_then(|k| mapped(&paragraphs, k))
                    else {
                        continue;
                    };
                    set(&mut tag, "paraId", new)?;
                    if let Some(parent) = e.attribute(b"paraIdParent") {
                        set(
                            &mut tag,
                            "paraIdParent",
                            mapped(&paragraphs, parent).ok_or_else(damaged)?,
                        )?;
                    }
                    if let Some(old) = e.attribute(b"durableId") {
                        let new = format!("{:08X}", fresh(next, &reserved)?);
                        set(&mut tag, "durableId", &new)?;
                        durable.insert(old.to_owned(), new);
                    }
                }
                added.extend(tag);
                if core {
                    copy_body(
                        &before[e.start..e.end],
                        &mut added,
                        next,
                        &mut paragraphs,
                        kind == Comments,
                    )?;
                } else {
                    added.extend_from_slice(&before[e.tag_end..e.end]);
                }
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
