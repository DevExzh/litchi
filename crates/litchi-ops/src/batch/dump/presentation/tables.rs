//! Add the rectangular grid, then replay cell formats and merge anchors.
use super::{Command, ElementKind, Node, Out, Props, Result, children};
use crate::Key;
use litchi_drawingml::text::body::RunKind;

pub(super) fn write(
    out: &mut Out,
    node: &Node<'_>,
    slide: &str,
    index: usize,
    loss: &mut bool,
) -> Result<bool> {
    let mut add = out.props(
        node,
        ElementKind::Table,
        Command::Add,
        &[
            "zorder",
            "border.all",
            "border.horizontal",
            "border.vertical",
            "border.top",
            "border.bottom",
            "border.left",
            "border.right",
        ],
    )?;
    let Some(table) = node.as_pptx() else {
        return Ok(false);
    };
    let Some((rows, cols)) = table.replay_table(&mut add, loss) else {
        return Ok(false);
    };
    let uniform = add.get(Key::wire("rowHeight")).is_some();
    let path = format!("{slide}/table[{index}]");
    let mut data = String::new();
    let mut covered_until = vec![0; cols];
    let max_items = crate::transaction::SemanticLimits::default().max_operations();
    let mut formats = Vec::new();
    let mut merges = Vec::new();
    let start = out.items.len();
    if let Some(shape) = table.shape()
        && let Some(alt) = shape.view().description()?
        && !alt.is_empty()
    {
        if alt.len() <= 65536 {
            out.set(&path, Props::new().with(Key::wire("alt"), alt.into_owned()));
        } else {
            *loss = true;
        }
    }
    for (r, row) in children(node).enumerate() {
        let row = row?;
        let tr = format!("{path}/tr[{}]", r + 1);
        if !uniform {
            let props = out.props(&row, ElementKind::Tr, Command::Set, &[])?;
            out.set(&tr, props);
        }
        for (c, cell) in children(&row).enumerate() {
            let cell = cell?;
            let tc = format!("{tr}/tc[{}]", c + 1);
            if c > 0 {
                data.push(',');
            } else if r > 0 {
                data.push(';');
            }
            let Some(source) = cell.as_pptx() else {
                return Ok(false);
            };
            let Some(cell) = source.replay_cell(&mut data, loss)? else {
                return Ok(false);
            };
            if data.len() > litchi_pptx::opened::Limits::DEFAULT.max_text_bytes() {
                return Ok(false);
            }
            if out.items.len() > max_items {
                return Ok(false);
            }
            for (i, para) in cell.paragraphs.iter().enumerate() {
                if out.items.len() > max_items {
                    return Ok(false);
                }
                let path = format!("{tc}/paragraph[{}]", i + 1);
                let (props, text) = cell.paragraph(para, loss);
                if i == 0 {
                    // Replacing the seeded paragraph's text is a separate
                    // operation from setting its indent or bullet list.
                    out.set(&path, Props::new().with(Key::wire("text"), text));
                    out.set(&path, props)
                } else {
                    out.add(
                        &tc,
                        ElementKind::Paragraph,
                        props.with(Key::wire("text"), text),
                    )
                }
                let mut n = 0;
                let mut lines = para
                    .runs
                    .split(|r| r.kind == RunKind::Break)
                    .enumerate()
                    .peekable();
                while let Some((line, runs)) = lines.next() {
                    for (j, run) in runs.iter().filter(|r| !r.text.is_empty()).enumerate() {
                        if out.items.len() > max_items {
                            return Ok(false);
                        }
                        n += 1;
                        let mut props = cell.run(run, loss);
                        if j == 0 {
                            out.set(&format!("{path}/run[{n}]"), props);
                        } else {
                            if run.text.contains(['\n', '\r']) {
                                return Ok(false);
                            }
                            props.push(Key::wire("text"), run.text.clone());
                            out.add(&path, ElementKind::Run, props);
                            if lines.peek().is_some()
                                && let Some(item) = out.items.last_mut()
                            {
                                item.before =
                                    Some(format!("{path}/linebreak[{}]", line + 1).into());
                            }
                        }
                    }
                }
            }
            if let Some((w, h)) = cell.span {
                // Reject overlapping rectangles before emitting a merge
                // that would target a continuation on replay.
                if w > cols - c
                    || h > rows - r
                    || covered_until[c..c + w].iter().any(|&end| end > r)
                {
                    return Ok(false);
                }
                covered_until[c..c + w].fill(r + h);
                let span = Props::new()
                    .with(Key::wire("colspan"), w as i64)
                    .with(Key::wire("rowspan"), h as i64);
                merges.push((tc.clone(), span));
            }
            // Text replacement cannot share an item with borders or wrap.
            if let Some(text) = cell.text {
                out.set(&tc, Props::new().with(Key::wire("text"), text));
            }
            if !cell.props.is_empty() {
                formats.push((tc, cell.props));
            }
        }
    }
    add.push(Key::wire("data"), data);
    out.add(slide, ElementKind::Table, add);
    out.items[start..].rotate_right(1);
    // Consecutive cell assignments share a native edit. Merging changes the
    // addressed cells, so wait until all their text and styles are in place.
    if out.items.len() + formats.len() + merges.len() > max_items {
        *loss = true;
        formats.clear();
        merges.clear();
    }
    for (path, props) in formats.into_iter().chain(merges) {
        out.set(&path, props);
    }
    Ok(true)
}
