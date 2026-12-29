//! Emit named definitions before the body that refers to them.
use super::super::{Command, ElementKind, Node, Out, children};
use crate::format::rtf::{Rtf, write::styles::valid_name};
use crate::{Code, Error, Key, Result};
use std::collections::HashSet;

pub(in crate::batch::dump) fn styles(
    out: &mut Out,
    sheet: &Node<'_>,
    file: &Rtf,
    names: &mut Vec<String>,
) -> Result<()> {
    let package = file.package();
    let mut seen = HashSet::new();
    let mut omitted = false;
    // Each add retains the growing stylesheet. Leave the original body
    // sequence intact when the definitions alone could fill the history.
    if file.near_replay_limit() || package.styles().len() > 256 {
        omitted = true;
    } else {
        for (node, style) in children(sheet).zip(package.styles()) {
            let name = style.name.as_ref();
            if !(style.is_paragraph_style() || style.is_character_style())
                || !valid_name(name)
                || !seen.insert(name.to_ascii_lowercase())
            {
                omitted = true;
                continue;
            }
            let mut props = out.props(
                &node?,
                ElementKind::Style,
                Command::Add,
                &[
                    "id",
                    "basedOn",
                    "next",
                    "hangingIndent",
                    "numId",
                    "numLevel",
                ],
            )?;
            let shading = props.get(Key::wire("shd")).is_some();
            let latin = props.get(Key::wire("font.latin")).is_some()
                || props.get(Key::wire("font.ascii")).is_some();
            props.retain(&mut |key, _| {
                !key.ends_with("Theme") && !(latin && key == "font") && !(shading && key == "fill")
            });
            names.push(name.to_owned());
            out.add("/styles", ElementKind::Style, props);
            omitted |= style.based_on.is_some()
                || style.linked_style.is_some()
                || style.next_style.is_some();
        }
    }
    if omitted {
        out.omitted_paragraph_properties = true;
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                "dump omitted RTF style relationships or definitions outside replay limits",
            )
            .with_property_wire("style"),
        );
    }
    Ok(())
}
