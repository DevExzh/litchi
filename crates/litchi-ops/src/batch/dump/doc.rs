//! Settings that can be restored to the one section on a blank DOC.
use super::{Code, Command, ElementKind, Error, FileFormat, Node, Out, Props, Result};
use crate::format::{doc, ole_metadata};
use crate::transaction::SemanticLimits;

pub(super) fn settings(out: &mut Out, root: &Node<'_>, source: &doc::Doc) -> Result<()> {
    let mut document = Props::new();
    let mut target = litchi_ole_common::property_set::SummaryProperties::new();
    let mut skipped = false;
    for (key, value) in out.props(root, ElementKind::Document, Command::Set, &[])? {
        match key.as_str() {
            // A fresh OLE container has the producer already.
            "extended.application" if value.as_text() == Some(litchi_core::producer::NAME) => {
                continue;
            },
            "mirrorMargins" | "autoHyphenation" | "evenAndOddHeaders" => {
                if matches!(value, crate::PropValue::Bool(true)) {
                    document.push(key, value);
                }
                continue;
            },
            "defaultTabStop" => {
                match value.to_string().parse::<u16>() {
                    Ok(0) => {},
                    Ok(1..=32767) => document.push(key, value),
                    _ => skipped = true,
                }
                continue;
            },
            "docGrid.type" | "docGrid.charSpace" | "docGrid.linePitch" => {
                if !matches!(value, crate::PropValue::Int(0)) && value.as_text() != Some("default")
                {
                    document.push(key, value);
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
            document.push(key, value);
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
            "dump skipped DOC section settings that the replay does not reproduce",
        );
    }
    let added = usize::from(!document.is_empty()) + usize::from(!section.is_empty());
    if added == 0 {
        return Ok(());
    }
    let limits = SemanticLimits::default();
    if out.items.len() + added > limits.max_operations() {
        warn(out, "dump skipped DOC settings at the batch item limit");
    } else if estimated_history(out, &document, &limits) > limits.max_snapshot_bytes() {
        warn(
            out,
            "dump skipped DOC settings to keep replay within the snapshot budget",
        );
    } else {
        // Keep the font declaration first. Settings then share endpoints
        // on the small template and never split an append or layout run.
        out.set("/", document);
        out.set("/section[1]", section);
        out.items[1..].rotate_right(added);
    }
    Ok(())
}

/// Estimate an upper working size from the emitted text, without reading
/// the source again. Charge both endpoints of each replay edit and room
/// for CFB allocation, formatting records and retained text descriptors.
fn estimated_history(out: &Out, document: &Props<'_>, limits: &SemanticLimits) -> usize {
    let mut image =
        65536usize.saturating_add(out.items[0].doc_fonts.as_deref().map_or(0, str::len));
    for (_, v) in document.iter() {
        let bytes = match v {
            crate::PropValue::List(strings) => strings.iter().map(String::len).sum(),
            _ => v.as_text().map_or(0, str::len),
        };
        image = image.saturating_add(bytes.saturating_mul(2));
    }
    let settings = image.saturating_mul(4);
    let mut groups = 0usize;
    let mut append = 0;
    let mut layout = false;
    let mut following_add = false;
    for item in &out.items[1..] {
        let props = item.props.as_ref();
        let count = props.map_or(0, Props::len);
        let text = props
            .and_then(|p| p.get(crate::Key::wire("text")))
            .and_then(|v| v.as_text());
        image = image
            .saturating_add(text.map_or(0, str::len).saturating_mul(2))
            .saturating_add(192);
        let path = item.path.as_deref().unwrap_or_default();
        let add = item.parent.as_deref() == Some("/body")
            && item.kind.as_deref() == Some("paragraph")
            && count == usize::from(text.is_some());
        let run =
            following_add && path.ends_with("/r[1]") && append + count <= limits.max_operations();
        following_add = add && text.is_some_and(|s| !s.is_empty());
        if add || run {
            if append == 0 || append >= limits.max_operations() {
                groups += 1;
                append = 0;
            }
            append += if add { 1 } else { count };
            layout = false;
        } else {
            let direct = path.starts_with("/body/p[")
                && path.ends_with(']')
                && props.is_some_and(|p| p.iter().all(|(key, _)| super::doc_layout(key.as_str())));
            if !layout || !direct {
                groups += 1;
            }
            layout = direct;
            append = 0;
        }
    }
    settings.saturating_add(image.saturating_mul(groups.saturating_mul(2).saturating_add(2)))
}

fn warn(out: &mut Out, message: &'static str) {
    out.warnings
        .push(Error::new(Code::UnsupportedProperty, message).with_format(FileFormat::Doc));
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{BatchItem, File, create};

    #[test]
    fn settings_never_displace_body_commands_at_either_limit() {
        let file = create(FileFormat::Doc)
            .unwrap()
            .set(
                "/",
                Props::from_wire([("title", "Large"), ("defaultTabStop", "520")]),
            )
            .unwrap()
            .set(
                "/section[1]",
                Props::from_wire([("lineNumberCountBy", "9")]),
            )
            .unwrap();
        let File::Doc(doc) = &file else {
            unreachable!()
        };
        let root = file.get("/").unwrap();
        for message in ["snapshot budget", "batch item limit"] {
            let mut out = Out::new(FileFormat::Doc);
            out.items.push(BatchItem::new("meta"));
            if message == "snapshot budget" {
                out.set(
                    "/body/p[1]",
                    Props::from_wire([("text", "x".repeat(2 * 1024 * 1024))]),
                );
                for i in 1..40 {
                    out.set(
                        &format!("/body/p[{i}]/r[1]"),
                        Props::from_wire([("font", "Arial")]),
                    );
                }
            } else {
                out.items
                    .resize_with(SemanticLimits::default().max_operations() - 1, || {
                        BatchItem::new("add")
                    });
            }
            let before = out.items.clone();
            settings(&mut out, &root, doc).unwrap();
            assert_eq!(out.items, before);
            assert_eq!(out.warnings.len(), 1);
            assert!(out.warnings[0].message().contains(message));
        }
    }
}
