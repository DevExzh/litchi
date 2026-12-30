//! An independent table at the end of a blank slide changes just that
//! slide. Later slide additions retain the catalog but never the grid.
use super::{BatchItem, Key, Props};
use crate::value::{Length, LengthContext};

/// The eager blank retains both catalog images and the new slide. A
/// reopened blank charges less until the first table promotes it. Each
/// extra digit occurs six times in later patches, and only on the new
/// side (plus the part name) at the boundary. The first free rId is 4.
fn slide_bytes(n: usize) -> usize {
    let mut bytes = 16_817 + 1096 * n - 12 * usize::from(n == 1);
    for (start, first) in [(7, 3), (10, 5), (97, 3), (100, 5)] {
        if n >= start {
            bytes += first + 6 * (n - start);
        }
    }
    bytes
}

/// A slide retains the catalog twice. Each table retains its slide twice,
/// including earlier tables on the same slide, and its own frame once.
/// Price the XML just once; only the lengths participate in the rank search.
pub(super) fn prefix(
    items: &[BatchItem<'static>],
    ranks: &[u32],
    count: usize,
) -> Option<(usize, bool, usize)> {
    let mut steps = Vec::with_capacity(items.len());
    let mut slides = 0;
    let mut skipped = 0;
    let mut catalog = 0;
    let mut separate = 0;
    let mut bytes = 0;
    let mut source = true;
    let mut commands = items.iter().zip(ranks);
    while let Some((item, &rank)) = commands.next() {
        if item.dump_version.is_some() {
            continue;
        }
        let props = item.props.as_ref()?;
        match item.kind.as_deref() {
            Some("slide")
                if props.len() == 1 && props.get(Key::wire("layout"))?.as_text()? == "Blank" =>
            {
                let (set, _) = commands.next()?;
                let name = set.props.as_ref()?;
                if set.command != "set" || name.len() != 1 {
                    return None;
                }
                let name = name.get(Key::wire("name"))?.as_text()?;
                if name.is_empty() || name.len() > 1024 || name.contains(['\n', '\r', '\t']) {
                    return None;
                }
                slides += 1;
                let len = escaped(name);
                let charge = slide_bytes(slides) - "Slide 256".len() + len;
                catalog += charge;
                if super::history::over(catalog) {
                    skipped += 1;
                }
                // Price the additional name assignment separately. Until
                // promotion it can retain another copy of the catalog.
                let patch = 497 + digits(slides) + 2 * (463 + len);
                separate += if source {
                    charge + patch
                } else if name == format!("Slide {}", slides + 255) {
                    42
                } else {
                    patch + 2 * "Slide 256".len()
                };
                steps.push((0, patch));
                bytes = 0;
            },
            Some("table") if rank != 0 && slides > 0 => {
                source = false;
                let frame = grid(props)?;
                // Leave space for the slide's decoded names and namespaces.
                bytes += frame;
                if bytes > 1024 * 1024 {
                    return None;
                }
                steps.push((rank as usize, frame));
            },
            _ => return None,
        }
    }
    if skipped != 0 {
        return Some((0, true, skipped));
    }
    let history = |kept| {
        let mut total = catalog;
        let mut before = 0;
        let mut id = 1;
        for &(rank, bytes) in &steps {
            if rank == 0 {
                before = bytes;
                id = 1;
            } else if rank <= kept {
                id += 1;
                let frame = bytes + digits(id);
                total += before + frame;
                before += 2 * frame;
            }
        }
        total
    };
    let all = history(count);
    if !super::history::over(all) {
        return Some((count, super::history::over(all + separate), 0));
    }
    let kept = super::taken(count, &mut |index| {
        !super::history::over(history(index + 1))
    });
    Some((kept, true, 0))
}

fn digits(n: usize) -> usize {
    n.checked_ilog10().unwrap_or(0) as usize + 1
}

fn escaped(text: &str) -> usize {
    text.len()
        + text
            .bytes()
            .map(|b| match b {
                b'&' | b'\r' => 4,
                b'<' | b'>' => 3,
                b'"' | b'\'' => 5,
                _ => 0,
            })
            .sum::<usize>()
}

/// The independent plan contains only the header, blank slides, their
/// names and grids. The slide add can set the name in the same
/// native edit, avoiding any separate source-backed name patch.
pub(super) fn join_names(items: &mut Vec<BatchItem<'static>>) {
    for i in 1..items.len() {
        let (before, after) = items.split_at_mut(i);
        if after[0].kind.is_none()
            && let Some(add) = before[i - 1].props.as_mut()
            && let Some(name) = after[0].props.take()
        {
            add.extend(name);
        }
    }
    items.retain(|item| item.dump_version.is_some() || item.kind.is_some());
}

/// Length of the frame produced by table_fragment and the subsequent
/// property edits, excluding the shape ID assigned in final slide order.
fn grid(props: &Props<'_>) -> Option<usize> {
    let text = |key| props.get(Key::wire(key))?.as_text();
    let emu = |s: &str| Some(Length::parse_in(s, LengthContext::Emu).ok()?.emu());
    let data = text("data")?;
    let height = usize::try_from(emu(text("rowHeight")?)?).ok()?;
    let rows = 1 + data.matches(';').count();
    let cells = rows + data.matches(',').count();
    if cells > 5000 || height == 0 {
        return None;
    }
    // The writer removes disabled switches from tblPr, including the
    // default firstRow and bandRow. An enabled switch adds ' key="1"'.
    let mut attributes = 0;
    let mut switches = 0;
    for (key, value) in props.iter() {
        let name = match key.as_str() {
            "firstRow" | "firstCol" | "lastRow" | "lastCol" => key.as_str(),
            "bandedRows" => "bandRow",
            "bandedCols" => "bandCol",
            _ => continue,
        };
        let crate::PropValue::Bool(on) = value else {
            return None;
        };
        switches += 1;
        if *on {
            attributes += 5 + name.len();
        }
    }
    if props.len() != 10 + switches {
        return None;
    }
    let mut cols = 0;
    let mut width = 0;
    let mut grid = 0;
    for size in text("colWidths")?.split(',') {
        let w = usize::try_from(emu(size)?).ok()?;
        grid += r#"<a:gridCol w=""/>"#.len() + digits(w);
        cols += 1;
        width += w;
    }
    if rows * cols != cells {
        return None;
    }
    let empty = data.split([',', ';']).filter(|s| s.is_empty()).count();
    let body = 100 * cells + 15 * empty + (18 + digits(height)) * rows;
    // The width and height follow the final grid.
    let mut frame =
        480 + attributes + escaped(text("name")?) + digits(width) + digits(rows * height);
    for key in ["x", "y"] {
        let n = emu(text(key)?)?;
        frame += digits(n.unsigned_abs() as usize) + usize::from(n < 0);
    }
    Some(frame + grid + body + escaped(data) - (cells - 1))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::batch::dump::Out;
    use crate::{BatchMode, ElementKind, create};
    use litchi_core::FileFormat;

    fn slide(out: &mut Out, n: usize) {
        out.add(
            "/",
            ElementKind::Slide,
            Props::from_wire([("layout", "Blank")]),
        );
        out.set(
            &format!("/slide[{n}]"),
            Props::new().with(Key::wire("name"), format!("Slide {}", n + 255)),
        );
    }

    fn table(out: &mut Out, n: usize, data: &str) {
        let rows = 1 + data.matches(';').count();
        let cols = 1 + data.split(';').next().unwrap().matches(',').count();
        let props = Props::from_wire([
            ("name", "Table 1"),
            ("rowHeight", "0.5pt"),
            ("x", "1.27cm"),
            ("y", "126pt"),
            ("width", "8.33cm"),
            ("height", "225pt"),
        ])
        .with(Key::wire("rows"), rows as i64)
        .with(Key::wire("cols"), cols as i64)
        .with(Key::wire("firstRow"), true)
        .with(Key::wire("bandedRows"), true)
        .with(Key::wire("colWidths"), vec!["300000emu"; cols].join(","))
        .with(Key::wire("data"), data.to_owned());
        out.add(&format!("/slide[{n}]"), ElementKind::Table, props);
    }

    #[test]
    fn table_cost_matches_both_native_charges() {
        let blank = create(FileFormat::Pptx).unwrap();
        let large = vec![["x"; 10].join(","); 450].join(";");
        for data in ["a,b;c,d", ",;,", "A & B,λ;C,D", &large] {
            let mut out = Out::new(FileFormat::Pptx);
            slide(&mut out, 1);
            table(&mut out, 1, data);
            let frame = grid(out.items[2].props.as_ref().unwrap()).unwrap() + 1;
            table(&mut out, 1, data);
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let cost = |n| {
                    blank
                        .batch(&out.items[..n], mode)
                        .unwrap()
                        .diagnostics()
                        .snapshot_bytes()
                };
                let slide = cost(2);
                let full = cost(3);
                assert_eq!(slide, slide_bytes(1) + 42);
                assert_eq!(full, slide + 1442 + frame);
                assert_eq!(cost(4), full + 1442 + 3 * frame);
            }
        }
    }

    #[test]
    fn a_reopened_blank_retains_the_catalog_for_separate_names() {
        let blank = create(FileFormat::Pptx).unwrap();
        let opened = crate::open_bytes(blank.to_bytes().unwrap()).unwrap();
        let mut out = Out::new(FileFormat::Pptx);
        out.items.push(crate::batch::dump::meta());
        for n in 1..=4 {
            slide(&mut out, n);
        }
        table(&mut out, 4, "a,b");
        let mode = BatchMode::Atomic;
        let charge = |file: &crate::File, items: &[BatchItem<'static>]| {
            file.batch(items, mode)
                .unwrap()
                .diagnostics()
                .snapshot_bytes()
        };
        let budget = charge(&blank, &out.items);
        assert!(charge(&opened, &out.items) > budget);
        join_names(&mut out.items);
        assert_eq!(out.items.len(), 6);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = opened.batch(&out.items, mode).unwrap();
            assert!(replay.diagnostics().snapshot_bytes() <= budget);
            assert!(replay.file().get("/slide[4]/table[1]").is_ok());
        }
    }

    #[test]
    fn table_switches_use_their_actual_frame_size() {
        let blank = create(FileFormat::Pptx).unwrap();
        for (first, banded, last) in [
            (false, true, false),
            (false, false, true),
            (true, false, true),
        ] {
            let mut out = Out::new(FileFormat::Pptx);
            slide(&mut out, 1);
            table(&mut out, 1, "a,b;c,d");
            let props = out.items[2].props.as_mut().unwrap();
            props.retain(&mut |k, _| k != "firstRow" && k != "bandedRows");
            props.push(Key::wire("firstRow"), first);
            props.push(Key::wire("bandedRows"), banded);
            if last {
                props.push(Key::wire("lastCol"), true);
                props.push(Key::wire("bandedCols"), true);
            }
            let frame = grid(props).unwrap() + 1;
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let cost = blank
                    .batch(&out.items, mode)
                    .unwrap()
                    .diagnostics()
                    .snapshot_bytes();
                assert_eq!(cost, slide_bytes(1) + 42 + 1442 + frame);
            }
        }
    }

    #[test]
    fn the_catalog_alone_can_fill_the_history() {
        let mut out = Out::new(FileFormat::Pptx);
        out.items.push(crate::batch::dump::meta());
        for n in 1..=690 {
            slide(&mut out, n);
        }
        super::super::Tables::default().finish(&mut out);
        assert_eq!(out.items.len(), 679);
        assert_eq!(out.warnings.len(), 1);
        assert!(out.warnings[0].message().contains("/slide[679]"));
        assert!(out.warnings[0].message().contains("/slide[690]"));
    }

    #[test]
    fn only_cut_when_the_next_grid_cannot_fit() {
        let mut out = Out::new(FileFormat::Pptx);
        let data = vec![["x"; 10].join(","); 450].join(";");
        let mut ranks = Vec::new();
        for n in 1..=400 {
            slide(&mut out, n);
            table(&mut out, n, &data);
            ranks.extend([0, 0, 401 - n as u32]);
        }
        assert_eq!(prefix(&out.items, &ranks, 400), Some((369, true, 0)));
        out.items[1].props = Some(Props::from_wire([("name", "Renamed")]));
        assert_eq!(prefix(&out.items, &ranks, 400), Some((369, true, 0)));
    }
}
