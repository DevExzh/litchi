//! Seed each line with one run, then insert the other runs before the
//! following break. Both an explicit break and a newline inside a run
//! start another line in the paragraph writer.
use super::{ElementKind, Out};
use crate::Key;
use crate::format::pptx::TextLoss;
use litchi_drawingml::text::body::{Paragraph, Run};

pub(super) fn emit(
    out: &mut Out,
    path: &str,
    paragraph: &Paragraph,
    loss: &mut TextLoss,
    mut click: Option<&mut dyn FnMut(&Run, usize)>,
) -> Option<String> {
    let mut seed = String::new();
    let mut first = true;
    let mut ordinal = 0;
    let mut line = 1;
    let breaks: usize = paragraph
        .runs
        .iter()
        .map(|r| r.text.matches('\n').count())
        .sum();
    for run in &paragraph.runs {
        for (i, part) in run.text.split('\n').enumerate() {
            if i != 0 {
                // Replacing a shape body seeds an empty run for a blank
                // line. A table paragraph has just the two breaks.
                ordinal += usize::from(first && click.is_some());
                seed.push(if click.is_some() { '\u{b}' } else { '\n' });
                first = true;
                line += 1;
            }
            let part = part.strip_suffix('\r').unwrap_or(part);
            if part.is_empty() {
                continue;
            }
            if out.items.len() > crate::transaction::SemanticLimits::default().max_operations() {
                return None;
            }
            ordinal += 1;
            if let Some(defer) = click.as_mut() {
                defer(run, ordinal);
            }
            let mut props = crate::format::pptx::run_props(run, loss);
            if first {
                seed.push_str(part);
                first = false;
                out.set(&format!("{path}/run[{ordinal}]"), props);
            } else {
                if part.contains('\r') {
                    return None;
                }
                props.push(Key::wire("text"), part.to_owned());
                out.add(path, ElementKind::Run, props);
                if line <= breaks
                    && let Some(item) = out.items.last_mut()
                {
                    item.before = Some(format!("{path}/linebreak[{line}]").into());
                }
            }
        }
    }
    Some(seed)
}

/// Restore what the paragraphs and runs of a box do not share. These
/// commands precede grouping, but click targets use their final paths.
pub(super) fn shape(
    out: &mut Out,
    loss: &mut super::Omissions,
    node: &super::Node<'_>,
    props: &mut super::Props<'static>,
    text: &mut String,
    live: (&str, usize),
    address: std::fmt::Arguments<'_>,
) {
    let own = super::paragraphs::shape(loss, node, props, text);
    characters(out, loss, node, props, text, live, address);
    loss.rich |= !own.is_empty();
    for (number, props) in own {
        out.set(
            &format!("{}/shape[{}]/paragraph[{number}]", live.0, live.1),
            props,
        );
    }
}

fn characters(
    out: &mut Out,
    loss: &mut super::Omissions,
    node: &super::Node<'_>,
    props: &mut super::Props<'static>,
    text: &mut String,
    live: (&str, usize),
    address: std::fmt::Arguments<'_>,
) {
    let Some(owner) = node.as_pptx() else { return };
    let paragraphs = owner.cached_shape_paragraphs().unwrap_or_default();
    let mut first = None;
    let mut mixed = false;
    let mut clicks = false;
    for run in paragraphs
        .iter()
        .flat_map(|p| &p.runs)
        .filter(|r| r.is_text())
    {
        let mark = &run.properties;
        mixed |= *first.get_or_insert(mark) != mark;
        clicks |= mark.hyperlink.is_some();
    }
    if !(mixed || clicks) || text.is_empty() {
        loss.frame(node, props, text, address);
        return;
    }
    if !loss.extras {
        // The box takes the look and the click of its first run.
        let mut runs = paragraphs.iter().flat_map(|p| &p.runs);
        let run = runs.find(|r| r.is_text());
        if let Some(click) = run.and_then(|run| owner.run_click(run)) {
            let link = Key::wire("link");
            if props.get(link.clone()).is_none() {
                for (key, value) in click {
                    props.push(key, value);
                }
            } else {
                mixed |= props.get(link.clone()) != click.get(link);
            }
        }
        if mixed {
            loss.note(node, "individual runs");
        }
        loss.frame(node, props, text, address);
        return;
    }
    if mixed {
        props.retain(&mut |key, _| {
            key != "font"
                && !crate::format::pptx::RUN_FIELDS
                    .iter()
                    .any(|spec| spec.name == key && !matches!(key, "link" | "tooltip"))
        });
    }
    let mut wide = super::Props::new();
    for key in ["link", "tooltip"] {
        let key = Key::wire(key);
        if let Some(value) = props.get(key.clone()) {
            wide.push(key, value.clone());
        }
    }
    loss.frame(node, props, text, address);
    if !mixed && !wide.is_empty() {
        // A shape action already writes all identical run clicks.
        if let Some(run) = paragraphs
            .iter()
            .flat_map(|p| &p.runs)
            .find(|r| r.is_text())
            && owner.run_click(run).is_some_and(|v| v == wide)
        {
            return;
        }
    }
    let final_path = address.to_string();
    let mut seed = String::new();
    let mut partial = TextLoss::default();
    let start = out.items.len();
    let links = loss.links.len();
    for (i, para) in paragraphs.iter().enumerate() {
        let p = i + 1;
        if i > 0 {
            seed.push('\n');
        }
        let path = format!("{}/shape[{}]/paragraph[{p}]", live.0, live.1);
        let mut missing = false;
        let mut defer = |run: &Run, n| {
            if run.properties.hyperlink.is_none() {
                return;
            }
            let Some(mut click) = owner.run_click(run) else {
                missing = true;
                return;
            };
            if click != wide {
                loss.frame(
                    node,
                    &mut click,
                    "",
                    format_args!("{final_path}/paragraph[{p}]/run[{n}]"),
                );
            }
        };
        let Some(line) = emit(out, &path, para, &mut partial, Some(&mut defer)) else {
            out.items.truncate(start);
            loss.links.truncate(links);
            loss.note(node, "individual runs");
            return;
        };
        partial.formatting |= missing;
        seed.push_str(&line);
    }
    if partial.colors {
        loss.note(node, "theme or system text color");
    }
    if partial.formatting {
        loss.note(node, "run formatting or clicks");
    }
    *text = seed;
    loss.rich |= out.items.len() != start;
}
