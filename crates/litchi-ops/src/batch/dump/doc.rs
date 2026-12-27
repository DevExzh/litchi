//! Settings that can be restored to the one section on a blank DOC.
use super::{Code, Error, FileFormat, Node, Out, PropValue, Props};
use crate::Key;
use crate::format::doc;
use crate::transaction::SemanticLimits;
use litchi_doc::body_text::CharacterEffect;

pub(super) mod lists;
pub(super) mod marks;
mod paragraphs;
pub(super) mod runs;
mod sections;

pub(super) fn settings(out: &mut Out, source: &doc::Doc) {
    let (document, skipped) = doc::replay_document(source);
    if source.loses_default_spacing() {
        warn_key(
            out,
            "DOC replay cannot preserve every root style's line spacing".to_owned(),
            "docDefaults.lineSpacing",
        );
    }
    if skipped {
        warn(
            out,
            "dump skipped DOC properties that cannot be replayed on a blank document",
        );
    }
    let (section, skipped) = if source.parsed().sections().len() > 1 {
        marks::final_layout(out, source);
        (Props::new(), false)
    } else {
        doc::replay_section(source, 0)
    };
    if skipped {
        warn(
            out,
            "dump skipped DOC section settings that the replay does not reproduce",
        );
    }
    let added = usize::from(!document.is_empty()) + usize::from(!section.is_empty());
    if added == 0 {
        return;
    }
    let limits = SemanticLimits::default();
    if out.items.len() + added > limits.max_operations() {
        warn(out, "dump skipped DOC settings at the batch item limit");
    } else if estimated_history(out, &document, &limits).bytes > limits.max_snapshot_bytes() {
        warn(
            out,
            "dump skipped DOC settings to keep replay within the snapshot budget",
        );
    } else {
        // Keep the font declaration first. Settings then share endpoints
        // on the small template and never split an append or layout run.
        out.set("/section[1]", section);
        out.set("/", document);
        out.items[1..].rotate_right(added);
    }
}

struct History {
    bytes: usize,
    image: usize,
    operations: usize,
}

/// The snapshot budget for commands that can stay out of a dump. A best-effort
/// replay keeps more history than the estimate, so they leave it some room.
fn room(limits: &SemanticLimits) -> usize {
    limits.max_snapshot_bytes() / 16 * 15
}

/// Estimate an upper working size from the emitted text, without reading
/// the source again. Charge both endpoints of each replay edit and room
/// for CFB allocation, formatting records and retained text descriptors.
fn estimated_history(out: &Out, document: &Props<'_>, limits: &SemanticLimits) -> History {
    let mut image =
        65536usize.saturating_add(out.items[0].doc_fonts.as_deref().map_or(0, str::len));
    for (_, v) in document.iter() {
        let bytes = match v {
            PropValue::List(strings) => strings.iter().map(String::len).sum(),
            _ => v.as_text().map_or(0, str::len),
        };
        image = image.saturating_add(bytes.saturating_mul(2));
    }
    // Styles are staged before any body text and share one publication.
    // The settings precede them on the template, so styles never decide
    // whether the settings fit.
    let settings = image.saturating_mul(4);
    let mut groups = 0usize;
    let mut operations = 0usize;
    let mut append = 0;
    let mut layout = false;
    let mut following_add = false;
    let mut section_group = false;
    for item in &out.items[1..] {
        let path = item.path.as_deref().unwrap_or_default();
        let targets = if path.starts_with("/body/p[") {
            path.matches(", ").count() + 1
        } else {
            1
        };
        operations = operations.saturating_add(
            targets.saturating_mul(item.props.as_ref().map_or(1, Props::len).max(1)),
        );
        let parent = item.parent.as_deref().unwrap_or_default();
        if parent == "/styles"
            || parent.starts_with("/numbering")
            || item
                .path
                .as_deref()
                .is_some_and(|path| path.starts_with("/styles/"))
        {
            continue;
        }
        let props = item.props.as_ref();
        let count = props.map_or(0, Props::len);
        let text = props
            .and_then(|p| p.get(Key::wire("text")))
            .and_then(|v| v.as_text());
        image = image
            .saturating_add(text.map_or(0, str::len).saturating_mul(2))
            .saturating_add(192);
        let section = parent == "/body" && item.kind.as_deref() == Some("section");
        if section && section_group {
            continue;
        }
        section_group = section;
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
    History {
        bytes: settings
            .saturating_add(image.saturating_mul(groups.saturating_mul(2).saturating_add(2))),
        image,
        operations,
    }
}

/// A style or run can store both effects of an exclusive pair, but no
/// assignment sets both. Keep the one that is shown. The other is switched
/// off where `last` finds it as the one that the styles of a run show.
pub(super) fn one_effect(
    out: &mut Out,
    node: &Node<'_>,
    props: &mut Props<'static>,
    last: &dyn Fn([CharacterEffect; 2]) -> ([Option<CharacterEffect>; 2], bool),
) {
    use CharacterEffect as E;
    // Word stores the second of each pair after the first.
    for (pair, keys) in [
        ([E::Strike, E::DoubleStrike], ["strike", "dstrike"]),
        ([E::SmallCaps, E::Caps], ["smallCaps", "caps"]),
    ] {
        let on = |name: &'static str| props.get(Key::wire(name)) == Some(&PropValue::Bool(true));
        if !keys.into_iter().all(on) {
            continue;
        }
        let ([shown, inherited], both) = last(pair);
        let hidden = usize::from(shown == Some(pair[0]));
        let [lost, kept] = [keys[hidden], keys[1 - hidden]];
        // A style and its base can each supply one effect. No assignment to
        // a run is possible then, and the text shows the one of its styles.
        let warned = if both { kept } else { lost };
        if !both || shown != inherited {
            let message = format!(
                "dump skipped `{warned}` of the {} at {}, which excludes `{}`",
                node.kind(),
                node.positional_path(),
                if both { lost } else { kept }
            );
            warn_key(out, message, warned);
        }
        props.retain(&mut |key, value| {
            if key.eq_ignore_ascii_case(lost) {
                *value = PropValue::Bool(false);
                !both && inherited == Some(pair[hidden])
            } else {
                !both || !key.eq_ignore_ascii_case(kept)
            }
        });
    }
}

#[cold]
#[inline(never)]
pub(super) fn warn_key(out: &mut Out, message: String, key: &'static str) {
    out.warnings.push(
        Error::new(Code::UnsupportedProperty, message)
            .with_property_wire(key)
            .with_format(FileFormat::Doc),
    );
}

#[cold]
#[inline(never)]
pub(super) fn warn(out: &mut Out, message: &'static str) {
    out.warnings
        .push(Error::new(Code::UnsupportedProperty, message).with_format(FileFormat::Doc));
}

// A run that previously needed no assignment can now consume the last
// batch item. Drop only such extra items when the body reaches the limit.
pub(super) fn limit_run_settings(out: &mut Out) {
    let mut excess = out
        .items
        .len()
        .saturating_sub(SemanticLimits::default().max_operations());
    if excess == 0 {
        return;
    }
    let original = excess;
    out.items.retain(|item| {
        if excess != 0
            && item.path.as_deref().is_some_and(|p| p.ends_with("r[1]"))
            && item.props.as_ref().is_some_and(|props| {
                props.iter().all(|(k, _)| {
                    matches!(
                        k.as_str(),
                        "font.hint"
                            | "lang.latin"
                            | "lang.ea"
                            | "lang.cs"
                            | "underline.color"
                            | "scale"
                            | "em"
                            | "bdr"
                            | "snapToGrid"
                            | "shading"
                    )
                })
            })
        {
            excess -= 1;
            return false;
        }
        true
    });
    if excess != original {
        warn(out, "dump skipped DOC run settings at the batch item limit");
    }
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
            settings(&mut out, doc);
            assert_eq!(out.items, before);
            assert_eq!(out.warnings.len(), 1);
            assert!(out.warnings[0].message().contains(message));
        }
    }
}
