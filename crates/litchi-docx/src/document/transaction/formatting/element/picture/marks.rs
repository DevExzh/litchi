//! The marks of a picture that its drawing properties and its image carry
//! in extension lists: whether it is decorative, its click link, and the SVG
//! image that newer readers show in place of the raster one.

use std::ops::Range;

use super::super::{Conformance, Result, relationships_namespace};
use super::{invalid, namespaces};
use crate::part_scan::Tree;
use crate::picture_spans::{PictureSpan, with_attribute};

/// The extension that marks a drawing as decorative, as Word writes it.
const DECORATIVE_URI: &str = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}";
const DECORATIVE: &str = "http://schemas.microsoft.com/office/drawing/2017/decorative";
/// The extension of `a:blip` that names an SVG image.
const SVG_URI: &str = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";
/// Deep enough for pictures inside groups.
const DEPTH: usize = 64;

type Edits = Vec<(Range<usize>, Vec<u8>)>;

fn decorative_extension(main: &str) -> String {
    format!(
        r#"<a:ext xmlns:a="{main}" uri="{DECORATIVE_URI}"><adec:decorative xmlns:adec="{DECORATIVE}" val="1"/></a:ext>"#
    )
}

/// The children of a new picture's `wp:docPr` or `pic:cNvPr`: its click link
/// by relationship, then the extension list.
pub(in super::super) fn property_children(
    conformance: Conformance,
    link: Option<&str>,
    decorative: bool,
) -> String {
    let main = namespaces(conformance).1;
    let mut children = String::new();
    if let Some(id) = link {
        let relationships = relationships_namespace(conformance);
        children =
            format!(r#"<a:hlinkClick xmlns:a="{main}" xmlns:r="{relationships}" r:id="{id}"/>"#);
    }
    if decorative {
        children.push_str(&format!(
            r#"<a:extLst xmlns:a="{main}">{}</a:extLst>"#,
            decorative_extension(main)
        ));
    }
    children
}

/// The extension list of a new picture's `a:blip` that names the SVG image
/// `relationship`. The `a` and `r` prefixes are bound where it is used.
pub(in super::super) fn svg_extension(relationship: &str) -> String {
    let namespace = litchi_drawingml::svg_blip::NAMESPACE;
    format!(
        r#"<a:extLst><a:ext uri="{SVG_URI}"><asvg:svgBlip xmlns:asvg="{namespace}" r:embed="{relationship}"/></a:ext></a:extLst>"#
    )
}

/// Mark the picture as decorative, or remove the mark.
pub(in super::super) fn set_decorative(
    before: &[u8],
    span: &PictureSpan,
    decorative: bool,
    conformance: Conformance,
    edits: &mut Edits,
) -> Result<()> {
    let (tree, owner) = owner(before, span, span.properties.as_ref())?;
    let base = span.drawing.start;
    let element = |index: usize| &tree.elements[index];
    let list = tree.child(owner, b"extLst");
    let mark = list.and_then(|list| marked(&tree, list, b"decorative"));
    if let Some((_, mark)) = mark {
        let mark = element(mark);
        let on = mark
            .attribute(b"val")
            .and_then(litchi_drawingml::lexical::on_off)
            == Some(true);
        if decorative && !on {
            let range = base + mark.start..base + mark.tag_end;
            let tag = with_attribute(&before[range.clone()], "val", "1").ok_or_else(invalid)?;
            edits.push((range, tag));
        }
    }
    if !decorative {
        remove_extension(before, base, &tree, owner, b"decorative", edits);
        return Ok(());
    }
    if mark.is_some() {
        return Ok(());
    }
    let main = namespaces(conformance).1;
    let (parent, content) = match list {
        Some(list) => (list, decorative_extension(main)),
        None => (owner, property_children(conformance, None, true)),
    };
    let parent = element(parent);
    if parent.empty {
        let range = base + parent.start..base + parent.end;
        let mut tag = before[range.clone()].to_vec();
        tag.truncate(tag.len().checked_sub(2).ok_or_else(invalid)?);
        tag.push(b'>');
        tag.extend_from_slice(content.as_bytes());
        tag.extend_from_slice(b"</");
        if !parent.prefix.is_empty() {
            tag.extend_from_slice(&parent.prefix);
            tag.push(b':');
        }
        tag.extend_from_slice(&parent.local);
        tag.push(b'>');
        edits.push((range, tag));
    } else {
        let at = base + parent.close;
        edits.push((at..at, content.into_bytes()));
    }
    Ok(())
}

/// Remove the SVG image of the picture, which newer readers would show
/// instead of a new raster image.
pub(in super::super) fn remove_svg(
    before: &[u8],
    span: &PictureSpan,
    edits: &mut Edits,
) -> Result<()> {
    let (tree, blip) = owner(before, span, span.blip.as_ref())?;
    remove_extension(before, span.drawing.start, &tree, blip, b"svgBlip", edits);
    Ok(())
}

/// The drawing's elements, and the one whose start tag is `tag`.
fn owner(before: &[u8], span: &PictureSpan, tag: Option<&Range<usize>>) -> Result<(Tree, usize)> {
    let start = tag.ok_or_else(invalid)?.start;
    let tree = crate::part_scan::scan(&before[span.drawing.clone()], DEPTH)
        .map_err(super::Error::Document)?;
    let owner = tree
        .elements
        .iter()
        .position(|element| span.drawing.start + element.start == start)
        .ok_or_else(invalid)?;
    Ok((tree, owner))
}

/// The extension of `list` that holds an element `name`, and that element.
fn marked(tree: &Tree, list: usize, name: &[u8]) -> Option<(usize, usize)> {
    tree.children(list)
        .find_map(|extension| Some((extension, tree.child(extension, name)?)))
}

/// Remove the element `name` from the extension list of `owner`, with the
/// extension and the list when nothing else is in them. `owner` becomes an
/// empty element again when it held nothing else.
fn remove_extension(
    before: &[u8],
    base: usize,
    tree: &Tree,
    owner: usize,
    name: &[u8],
    edits: &mut Edits,
) {
    let Some(list) = tree.child(owner, b"extLst") else {
        return;
    };
    let Some((extension, mark)) = marked(tree, list, name) else {
        return;
    };
    let mut gone = mark;
    for parent in [extension, list, owner] {
        let element = &tree.elements[parent];
        let left = [
            element.tag_end..tree.elements[gone].start,
            tree.elements[gone].end..element.close,
        ];
        if left.into_iter().any(|range| {
            !before[base + range.start..base + range.end]
                .trim_ascii()
                .is_empty()
        }) {
            break;
        }
        if parent == owner {
            // The start tag's `>` through the end tag.
            edits.push((
                base + element.tag_end - 1..base + element.end,
                b"/>".to_vec(),
            ));
            return;
        }
        gone = parent;
    }
    let gone = &tree.elements[gone];
    edits.push((base + gone.start..base + gone.end, Vec::new()));
}
