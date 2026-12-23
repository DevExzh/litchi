//! Settings that can be restored to the one section on a blank DOC.
use super::{Code, Command, ElementKind, Error, FileFormat, Node, Out, Props, Result};
use crate::format::{doc, ole_metadata};
use crate::transaction::SemanticLimits;

pub(super) fn settings(out: &mut Out, root: &Node<'_>, source: &doc::Doc) -> Result<()> {
    let mut metadata = Props::new();
    let mut target = litchi_ole_common::property_set::SummaryProperties::new();
    let mut layout = Props::new();
    let mut skipped = false;
    for (key, value) in out.props(root, ElementKind::Document, Command::Set, &[])? {
        match key.as_str() {
            // A fresh OLE container has the producer already.
            "extended.application" if value.as_text() == Some(litchi_core::producer::NAME) => {
                continue;
            },
            "mirrorMargins" | "autoHyphenation" | "evenAndOddHeaders" => {
                if matches!(value, crate::PropValue::Bool(true)) {
                    layout.push(key, value);
                }
                continue;
            },
            "defaultTabStop" => {
                match value.to_string().parse::<u16>() {
                    Ok(0) => {},
                    Ok(1..=32767) => layout.push(key, value),
                    _ => skipped = true,
                }
                continue;
            },
            "docGrid.type" | "docGrid.charSpace" | "docGrid.linePitch" => {
                if !matches!(value, crate::PropValue::Int(0)) && value.as_text() != Some("default")
                {
                    layout.push(key, value);
                }
                continue;
            },
            _ => {},
        }
        let name = if key.as_str() == "extended.application" {
            "application"
        } else {
            key.as_str()
        };
        let assignment = Props::new().with(crate::Key::wire(name), value.reborrow());
        if ole_metadata::apply(&mut target, &assignment, FileFormat::Doc).is_ok() {
            metadata.push(key, value);
        } else {
            skipped = true;
        }
    }
    if skipped {
        warn(
            out,
            "dump skipped DOC properties outside the OLE writer's range",
        );
    }
    let (section, skipped) = doc::replay_section(source);
    if skipped {
        warn(
            out,
            "dump skipped section settings that a single new DOC section cannot reproduce",
        );
    }
    for (path, props) in [("/section[1]", section), ("/", layout), ("/", metadata)] {
        if props.is_empty() {
            continue;
        }
        if out.items.len() >= SemanticLimits::default().max_operations() {
            warn(out, "dump skipped DOC settings at the batch item limit");
            break;
        }
        // Keep body edits together. In particular, an OLE metadata edit
        // before a long paragraph can constrain its replacement size.
        out.set(path, props);
    }
    Ok(())
}

fn warn(out: &mut Out, message: &'static str) {
    out.warnings
        .push(Error::new(Code::UnsupportedProperty, message).with_format(FileFormat::Doc));
}
