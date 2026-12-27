//! Seed each line with one run, then insert the other runs before the
//! following break. Both an explicit break and a newline inside a run
//! start another line in the paragraph writer.
use super::{ElementKind, Out};
use crate::Key;
use litchi_drawingml::text::body::Paragraph;

pub(super) fn emit(
    out: &mut Out,
    path: &str,
    paragraph: &Paragraph,
    loss: &mut bool,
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
                seed.push('\n');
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
