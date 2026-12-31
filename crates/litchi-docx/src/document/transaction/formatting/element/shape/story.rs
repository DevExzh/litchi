//! Text replacement in a DrawingML or VML text story.

use super::{
    Edits, Error, Properties, Result, Tree, check, escape, only_child, refusal, unsupported,
    validate_authored_text,
};

use super::super::super::super::scan_story_text_owner;
use super::super::{rewrite_text_owner, staging_add};
use crate::part_scan::{Bindings, wrap};
use litchi_ooxml_common::mce::{InScopeNamespaces, Limits};

// Reuse the paragraph text splice independently on the two stories. Prefixes,
// run boundaries and formatting can differ even when the text is identical.
pub(super) fn rewrite(
    xml: &[u8],
    tree: &Tree,
    owner: usize,
    w: &str,
    text: &str,
    edits: &mut Edits,
) -> Result<bool> {
    let story = only_child(tree, owner, b"txbxContent", w)?;
    let el = &tree.elements;
    let e = &el[story];
    let mut lines = text.split('\n').peekable();
    let mut last = None;
    let mut after = Vec::new();
    let mut cursor = e.tag_end;
    for i in tree.children(story) {
        last = Some(i);
        let p = &el[i];
        if !p.is(b"p") {
            return Err(unsupported());
        }
        check(tree, i, w)?;
        for (j, descendant) in el
            .iter()
            .enumerate()
            .skip(i + 1)
            .take_while(|(_, d)| d.depth > p.depth)
        {
            if matches!(&*descendant.local, b"r" | b"t" | b"br" | b"cr" | b"tab") {
                check(tree, j, w)?;
            }
        }
        after.extend_from_slice(&xml[cursor..p.start]);
        cursor = p.end;
        let old = &xml[p.start..p.end];
        let Some(line) = lines.next() else {
            super::super::paragraph_dependencies(old, &tree.bindings(i))
                .refuse(super::super::Removal::Delete)
                .map_err(refusal)?;
            if !super::super::is_plain_text_block(old) {
                return Err(unsupported());
            }
            continue;
        };
        validate_authored_text(line).map_err(refusal)?;
        match scan_story_text_owner(old) {
            Ok(mut current) => {
                // LF represents both a paragraph boundary and a soft break.
                // Keep as many of this paragraph's line breaks as the input
                // supplies. Distribute each line over its own formatted runs.
                let mut value = std::borrow::Cow::Borrowed(line);
                let mut start = 0;
                let mut chars = line.chars().count();
                for end in 0..current.slots.len() {
                    if !matches!(current.slots[end].local_name.as_slice(), b"br" | b"cr") {
                        continue;
                    }
                    let Some(next) = lines.next() else { break };
                    validate_authored_text(next).map_err(refusal)?;
                    if let Some((last, prior)) = current.slots[start..end].split_last_mut() {
                        for slot in prior {
                            slot.characters = slot.characters.min(chars);
                            chars -= slot.characters;
                        }
                        last.characters = chars;
                    } else {
                        current.slots[end].characters = chars + 1;
                    }
                    value.to_mut().push('\n');
                    value.to_mut().push_str(next);
                    chars = next.chars().count();
                    start = end + 1;
                }
                if current.text == value {
                    after.extend_from_slice(old);
                } else {
                    after.extend_from_slice(&rewrite_text_owner(old, &current, &value)?);
                }
            },
            Err(_)
                if super::super::is_plain_text_block(old)
                    && !crate::part_scan::holds_any(old, &[b"t", b"tab", b"br", b"cr"])
                        .map_err(Error::Document)? =>
            {
                if line.is_empty() && !p.empty {
                    after.extend_from_slice(old);
                } else {
                    let run = format!(
                        r#"<w:r xmlns:w="{w}"><w:t xml:space="preserve">{}</w:t></w:r>"#,
                        escape(line)
                    );
                    if p.empty {
                        let mut properties = Properties::new(old)?;
                        properties.set(&["r"], run.into_bytes())?;
                        after.extend_from_slice(&properties.finish(&["r"])?);
                    } else {
                        after.extend_from_slice(&xml[p.start..p.close]);
                        after.extend_from_slice(run.as_bytes());
                        after.extend_from_slice(&xml[p.close..p.end]);
                    }
                }
            },
            Err(reason) => return Err(refusal(reason)),
        }
    }
    if e.empty {
        return Err(unsupported());
    }
    if lines.peek().is_some() {
        let mut template = format!(r#"<w:p xmlns:w="{w}">"#).into_bytes();
        if let Some(i) = last {
            copy_properties(xml, tree, i, b"pPr", w, &mut template)?;
        }
        template.extend_from_slice(b"<w:r>");
        if let Some(run) = last.and_then(|i| tree.children(i).filter(|&r| el[r].is(b"r")).last()) {
            copy_properties(xml, tree, run, b"rPr", w, &mut template)?;
        }
        for line in lines {
            validate_authored_text(line).map_err(refusal)?;
            staging_add(after.len(), template.len())?;
            after.extend_from_slice(&template);
            after.extend_from_slice(
                format!(
                    r#"<w:t xml:space="preserve">{}</w:t></w:r></w:p>"#,
                    escape(line)
                )
                .as_bytes(),
            );
        }
    }
    after.extend_from_slice(&xml[cursor..e.close]);
    let changed = xml[e.tag_end..e.close] != after;
    if changed {
        // Validate just the rewritten story. The selector has already walked
        // the document's text boxes to find the drawing.
        let content = wrap(&e.prefix, "txbxContent", &after);
        let drawing = wrap(&e.prefix, "drawing", &content);
        let fragment = scoped(tree.bindings(story), &drawing)?;
        let boxes = crate::textbox::load_text_boxes(&fragment).map_err(Error::Document)?;
        if !matches!(boxes.as_slice(), [item] if item.text()==text) {
            return Err(unsupported());
        }
        edits.push((e.tag_end..e.close, after));
    }
    Ok(changed)
}

fn scoped(bindings: Bindings, xml: &[u8]) -> Result<std::borrow::Cow<'_, [u8]>> {
    let scope = InScopeNamespaces::from_declarations(
        bindings
            .into_iter()
            .map(|(name, uri)| {
                (
                    name.unwrap_or_default().into_boxed_slice(),
                    uri.into_boxed_slice(),
                )
            })
            .collect(),
    );
    scope
        .make_self_contained(xml, &Limits::default())
        .map_err(|_| unsupported())
}

// Copy only paragraph and final run formatting. Duplicating the paragraph
// itself would also duplicate its identifiers, range marks and content.
fn copy_properties(
    xml: &[u8],
    tree: &Tree,
    parent: usize,
    name: &[u8],
    w: &str,
    out: &mut Vec<u8>,
) -> Result<()> {
    if let Some(i) = tree.child(parent, name) {
        check(tree, i, w)?;
        let el = &tree.elements;
        let props = &el[i];
        if el[i + 1..]
            .iter()
            .take_while(|e| e.depth > props.depth)
            .any(|e| {
                matches!(
                    e.local.as_ref(),
                    b"sectPr"
                        | b"pPrChange"
                        | b"rPrChange"
                        | b"ins"
                        | b"del"
                        | b"moveFrom"
                        | b"moveTo"
                )
            })
        {
            return Err(unsupported());
        }
        let mut bindings = el[parent].declarations.clone();
        if name == b"rPr"
            && let Some(p) = el[parent].parent
        {
            for decl in &el[p].declarations {
                if !bindings.iter().any(|(prefix, _)| *prefix == decl.0) {
                    bindings.push(decl.clone());
                }
            }
        }
        out.extend_from_slice(&scoped(bindings, &xml[props.start..props.end])?);
    }
    Ok(())
}

// Give the ordinary paragraph operations a temporary body with this branch's
// own namespace scope. Only the edited body contents go back into the source.
pub(super) fn edit_content(
    xml: &[u8],
    tree: &Tree,
    owner: usize,
    w: &str,
    edit: super::StoryEdit<'_>,
    edits: &mut Edits,
) -> Result<(Vec<String>, usize)> {
    let story = only_child(tree, owner, b"txbxContent", w)?;
    let e = &tree.elements[story];
    if e.empty {
        return Err(unsupported());
    }
    for child in tree.children(story) {
        if !tree.elements[child].is(b"p") && !tree.elements[child].is(b"tbl") {
            return Err(unsupported());
        }
        check(tree, child, w)?;
    }
    let range = e.tag_end..e.close;
    let body = wrap(&e.prefix, "body", &xml[range.clone()]);
    let wrapper = wrap(&e.prefix, "document", &body);
    let source = scoped(tree.bindings(story), &wrapper)?;
    let snapshot = crate::document::Snapshot::from_xml(source.into_owned())?;
    let mut staged = snapshot.edit();
    edit(&mut staged)?;
    let output = staged.projected();
    let text = (0..output.paragraph_count())
        .map(|i| {
            Ok(output
                .paragraph(litchi_core::Position::new(i))
                .ok_or_else(unsupported)?
                .text()?)
        })
        .collect::<Result<Vec<_>>>()?;
    if text.is_empty() && output.table_count() == 0 {
        return Err(unsupported());
    }
    let after = output.xml_bytes();
    let scan = crate::part_scan::scan(after, 1).map_err(Error::Document)?;
    let inner = &scan.elements[only_child(&scan, 0, b"body", w)?];
    let bytes = &after[inner.tag_end..inner.close];
    if xml[range.clone()] != *bytes {
        edits.push((range, bytes.to_vec()));
    }
    Ok((text, output.table_count()))
}
