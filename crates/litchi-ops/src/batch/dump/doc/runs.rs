//! The run formatting of DOC paragraphs.
use super::super::{Command, ElementKind, children, text};
use super::{Code, Error, Node, Out, PropValue, Props, one_effect};
use crate::error::Result;

pub(super) type Fonts = [Option<u16>; 5];

/// The formatting of `child`, a run of `paragraph`, and its font records.
pub(super) fn properties<'f>(
    out: &mut Out,
    paragraph: &Node<'f>,
    child: &Node<'f>,
    path: &str,
    styles: &[String],
) -> Result<(Props<'static>, Fonts)> {
    let props = out.props(child, ElementKind::Run, Command::Set, &["text"])?;
    let mut props = out.known_styles(child, props, styles);
    let Some(node) = child.as_doc() else {
        return Ok((props, [None; 5]));
    };
    one_effect(out, child, &mut props, &|pair| {
        node.last_effect(paragraph.as_doc(), pair)
    });
    let (slots, loss) = node.dump_run_fonts(&mut props)?;
    if loss {
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                format!("DOC replay cannot preserve all font modifiers at {path}"),
            )
            .with_property_wire("font"),
        );
    }
    Ok((props, slots))
}

/// Include only records referenced by this assignment. A scalar carries a
/// single name even on the warned, best-effort path.
pub(super) fn record_fonts(out: &mut Out, props: &Props<'_>, index: &Fonts) {
    match props.get(crate::Key::wire("font")) {
        Some(PropValue::List(_)) => out.doc_font_indices.extend(index.iter().flatten()),
        Some(_) => out.doc_font_indices.extend(index[1]),
        None => {},
    }
    for (needed, slot) in out.doc_inherited_slots.iter_mut().zip(&index[1..]) {
        *needed |= slot.is_none();
    }
}

/// A format whose paragraphs are added with their text (DOC): the first
/// run takes the run formatting; a paragraph whose runs differ loses the
/// formatting of the others, reported.
pub(in crate::batch::dump) fn first(
    out: &mut Out,
    paragraph: &Node<'_>,
    path: &str,
    styles: &[String],
) -> Result<bool> {
    let mut first: Option<(Props<'static>, Fonts)> = None;
    for child in children(paragraph) {
        let child = child?;
        if child.kind() != ElementKind::Run {
            out.skip(&child);
            continue;
        }
        let (props, index) = properties(out, paragraph, &child, path, styles)?;
        match &first {
            None => first = Some((props, index)),
            Some((first, font)) if *first == props && *font == index => {},
            Some(_) => out.warnings.push(Error::new(
                Code::UnsupportedProperty,
                format!(
                    "dump kept the first run's formatting only for the {} at {}",
                    paragraph.kind(),
                    paragraph.positional_path()
                ),
            )),
        }
    }
    // An empty paragraph is added without a run to format.
    let Some((props, font_index)) = first else {
        return Ok(false);
    };
    let content = text(paragraph)?;
    if content.is_empty() {
        return Ok(false);
    }
    record_fonts(out, &props, &font_index);
    if props.is_empty() {
        return Ok(false);
    }
    // DOC replay inserts the whole text as one run, including ordinary
    // tabs. Group the override on that reconstructed run even if the source
    // split it across several runs. Preserve the loss warning above.
    let groupable = !content.chars().any(|ch| ch.is_control() && ch != '\t')
        && props.iter().all(|(key, _)| {
            if crate::format::doc::run_effect_key(key.as_str()) {
                return true;
            }
            matches!(
                key.as_str(),
                "bold" | "italic" | "underline" | "size" | "color" | "font"
            )
        });
    out.set(&format!("{path}/r[1]"), props);
    Ok(groupable)
}
