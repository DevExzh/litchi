//! Settings that can be restored to the one section on a blank DOC.
use super::{Code, Error, FileFormat, Node, Out, PropValue, Props};
use crate::format::doc;
use crate::transaction::SemanticLimits;
use litchi_doc::body_text::CharacterEffect;

pub(super) fn settings(out: &mut Out, source: &doc::Doc) {
    let (document, skipped) = doc::replay_document(source);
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
        return;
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
        out.set("/section[1]", section);
        out.set("/", document);
        out.items[1..].rotate_right(added);
    }
}

/// Estimate an upper working size from the emitted text, without reading
/// the source again. Charge both endpoints of each replay edit and room
/// for CFB allocation, formatting records and retained text descriptors.
fn estimated_history(out: &Out, document: &Props<'_>, limits: &SemanticLimits) -> usize {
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
    let mut append = 0;
    let mut layout = false;
    let mut following_add = false;
    for item in &out.items[1..] {
        if item.parent.as_deref() == Some("/styles")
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

#[cold]
#[inline(never)]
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
    let skipped = |out: &mut Out, key: &str, kept| {
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                format!(
                    "dump skipped `{key}` of the {} at {}, which excludes `{kept}`",
                    node.kind(),
                    node.positional_path()
                ),
            )
            .with_property_wire(key)
            .with_format(FileFormat::Doc),
        );
    };
    // Word stores the second of each pair after the first.
    for (pair, keys) in [
        ([E::Strike, E::DoubleStrike], ["strike", "dstrike"]),
        ([E::SmallCaps, E::Caps], ["smallCaps", "caps"]),
    ] {
        let on = |name: &str| {
            (props.iter()).position(|(key, value)| {
                key.as_str().eq_ignore_ascii_case(name) && *value == PropValue::Bool(true)
            })
        };
        let (Some(first), Some(second)) = (on(keys[0]), on(keys[1])) else {
            continue;
        };
        let ([shown, inherited], both) = last(pair);
        // A style and its base can each supply one effect. No assignment to
        // a run is possible then, and the text shows the one of its styles.
        if both {
            if shown != inherited {
                let first = usize::from(shown != Some(pair[0]));
                skipped(out, keys[first], keys[1 - first]);
            }
            *props = std::mem::take(props)
                .into_iter()
                .filter(|(key, _)| !keys.iter().any(|k| key.as_str().eq_ignore_ascii_case(k)))
                .collect();
            continue;
        }
        let (at, kept, hidden) = if shown == Some(pair[0]) {
            (second, keys[0], pair[1])
        } else {
            (first, keys[1], pair[0])
        };
        *props = (std::mem::take(props).into_iter().enumerate())
            .filter_map(|(i, (key, value))| {
                if i != at {
                    return Some((key, value));
                }
                skipped(out, key.as_str(), kept);
                (inherited == Some(hidden)).then_some((key, PropValue::Bool(false)))
            })
            .collect();
    }
}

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
