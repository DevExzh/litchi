//! Text replacement in a DrawingML or VML text story.

use super::{
    Child, Edits, Error, Properties, Result, Tree, check, escape, only_child, refusal, unsupported,
    validate_authored_text,
};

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
    let mut lines = text.split('\n');
    let mut after = Vec::new();
    let mut cursor = e.tag_end;
    for i in tree.children(story) {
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
        match super::super::scan_paragraph_text_owner(old) {
            Ok(owner) if owner.text == line => after.extend_from_slice(old),
            Ok(owner) => {
                after.extend_from_slice(&super::super::rewrite_text_owner(old, &owner, line)?)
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
    for line in lines {
        validate_authored_text(line).map_err(refusal)?;
        after.extend_from_slice(
            format!(
                r#"<w:p xmlns:w="{w}"><w:r><w:t xml:space="preserve">{}</w:t></w:r></w:p>"#,
                escape(line)
            )
            .as_bytes(),
        );
    }
    after.extend_from_slice(&xml[cursor..e.close]);
    let changed = xml[e.tag_end..e.close] != after;
    edits.push((e.tag_end..e.close, after));
    Ok(changed)
}
