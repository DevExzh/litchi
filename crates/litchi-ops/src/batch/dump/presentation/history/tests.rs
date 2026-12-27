use super::*;
use crate::vocab::ElementKind;
use litchi_core::FileFormat;

/// A dump of slides that hold `shapes` text boxes each.
fn dump(count: usize, shapes: usize, effects: usize) -> bool {
    let mut out = Out::new(FileFormat::Pptx);
    let mut slides = Vec::new();
    let props = |keys: &[&'static str]| {
        keys.iter().fold(Props::new(), |props, key| {
            props.with(crate::Key::wire(*key), "Title and Content")
        })
    };
    for i in 1..=count {
        slides.push(Slide {
            first: out.items.len(),
            content: 1900,
            timing: effects * 800,
            effects,
            placeholders: 0,
        });
        out.add("/", ElementKind::Slide, props(&["layout"]));
        let path = format!("/slide[{i}]");
        out.set(&path, props(&["name"]));
        for shape in 1..=shapes {
            out.add(&path, ElementKind::Shape, props(&["name", "x", "y"]));
            out.set(&format!("{path}/shape[{shape}]"), props(&["text"]));
        }
    }
    fits(&out, &slides)
}

#[test]
fn animations_yield_to_a_deck_near_the_history_limit() {
    assert!(dump(1, 1, 2000));
    assert!(dump(300, 1, 10));
    assert!(dump(500, 1, 15));
    // The slides alone replay up to 675; a dump of 640 has room for more.
    assert!(dump(640, 1, 9));
    assert!(!dump(670, 1, 9));
    // Each text of a crowded slide retains the whole slide twice.
    assert!(dump(1, 400, 9));
    assert!(!dump(1, 1000, 9));
}

/// Boxes of every property, with lines, links and placeholders: the bound
/// holds against the replay, also for each property on its own.
#[test]
fn bounds_cover_the_replay_of_every_text_box_property() {
    const VALUES: &[(&str, &[&str])] = &[
        ("name", &["Box", "a & \"b\" <c>"]),
        ("bold", &["true", "false"]),
        ("italic", &["true"]),
        ("size", &["18pt", "4000pt"]),
        ("underline", &["single", "wavyDbl"]),
        ("strike", &["single", "double"]),
        ("spacing", &["1.5"]),
        ("kern", &["12"]),
        ("cap", &["all", "small"]),
        ("lang", &["de-DE", "es-ES_tradnl"]),
        ("align", &["center", "justify"]),
        ("indent", &["-40.5pt"]),
        ("marginLeft", &["40.5pt"]),
        ("marginRight", &["22.5pt"]),
        ("direction", &["rtl"]),
        ("font", &["Arial", "A & B"]),
        ("font.latin", &["Times New Roman"]),
        ("font.ea", &["MS Gothic"]),
        ("font.cs", &["Arial"]),
        ("color", &["#336699", "#33669980"]),
        ("highlight", &["#FFFF00"]),
        ("lineSpacing", &["1.5x", "14pt"]),
        ("spaceBefore", &["12pt"]),
        ("spaceAfter", &["3pt"]),
        ("list", &["bullet", "numbered", "-"]),
        (
            "link",
            &["https://example.org/?a=1&b=2", "slide[1]", "nextslide"],
        ),
        ("textFill", &["red-blue", "#102030", "none"]),
        ("textOutline", &["1pt:#FF0000", "#FF0000"]),
        ("superscript", &["true"]),
        ("textWarp", &["textArchUp"]),
        ("wrap", &["false"]),
        ("valign", &["middle"]),
        ("rotation", &["90"]),
        ("flipH", &["true"]),
        ("flipV", &["true"]),
        ("fill", &["none", "#FF0000", "#FF000080"]),
        ("line", &["none", "#00FF00"]),
        ("lineWidth", &["0.75pt"]),
        ("lineCap", &["flat"]),
        ("lineAlign", &["ctr"]),
        ("cmpd", &["dbl"]),
        ("lineJoin", &["round", "miter"]),
        ("miterLimit", &["800000"]),
        ("lineDash", &["dash", "sysDashDotDot"]),
        ("headEnd", &["triangle"]),
        ("tailEnd", &["stealth"]),
        ("textDirection", &["vert270", "horizontal"]),
        ("columns", &["3"]),
        ("margin", &["0.25cm,45000emu,0.25cm,45000emu"]),
        ("autoFit", &["none", "shape", "normal"]),
        ("fontScale", &["90"]),
        ("lnSpcReduction", &["10"]),
        ("geometry", &["snip2SameRect", "ellipse"]),
        ("adj", &["adj:val 25000"]),
        ("gradient", &["red-blue", "linear;tx2;bg1;90"]),
        ("lineGradient", &["red-blue"]),
        ("pattern", &["pct5:FF0000:0000FF"]),
        ("shadow", &["tx1-11-56-34-100", "true"]),
        ("innerShadow", &["true"]),
        ("glow", &["accent1-0-40"]),
        ("softEdge", &["18pt"]),
        ("reflection", &["half"]),
        ("bevel", &["circle"]),
        ("bevelBottom", &["slope-3-4"]),
        ("depth", &["12"]),
        ("material", &["translucentPowder"]),
        ("lighting", &["legacyHarsh1"]),
    ];
    let texts = [
        "",
        "x",
        "x\n",
        "x\ny\nz\n\n",
        "p\u{b}q\u{b}\u{b}",
        "a & b\n<c>\t\"d\"",
    ];
    let mut seed = 7usize;
    let mut random = |n: usize| {
        seed = seed
            .wrapping_mul(6_364_136_223_846_793_005)
            .wrapping_add(1_442_695_040_888_963_407);
        (seed >> 33) % n
    };
    let mut accepted = Vec::new();
    let check = |boxes: &[(Vec<(&'static str, &'static str)>, &str)], layout: &'static str| {
        let mut out = Out::new(FileFormat::Pptx);
        let layout = Props::new().with(crate::Key::wire("layout"), layout);
        out.add("/", ElementKind::Slide, layout);
        for (i, (props, text)) in boxes.iter().enumerate() {
            let mut add = Props::new()
                .with(crate::Key::wire("width"), "3in")
                .with(crate::Key::wire("height"), "1in");
            for &(key, value) in props {
                add.push(crate::Key::wire(key), value);
            }
            let text = Props::new().with(crate::Key::wire("text"), (*text).to_owned());
            out.add("/slide[1]", ElementKind::Shape, add);
            out.set(&format!("/slide[1]/shape[{}]", i + 1), text);
        }
        let slides = [blank_slide()];
        let order = vec![None; out.items.len()];
        let Some(measured) = measure::slide(&out, &slides, 0) else {
            return false;
        };
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let bound = Charge::read(&out, &slides, 0, &order, None, mode);
            let exact = Charge::read(&out, &slides, 0, &order, Some(&measured), mode);
            assert!(
                bound.bytes >= exact.bytes,
                "{boxes:?}: {} bytes",
                exact.bytes
            );
            assert!(
                bound.strings >= exact.strings,
                "{boxes:?}: {} strings, bound {}",
                exact.strings,
                bound.strings
            );
            assert!(
                bound.history >= exact.history,
                "{boxes:?}: {} history",
                exact.history
            );
            assert!(
                bound.commits >= exact.commits,
                "{boxes:?}: {} commits",
                exact.commits
            );
        }
        true
    };
    let mut refused = Vec::new();
    for &(key, values) in VALUES {
        for &value in values {
            let props = match key {
                "adj" => vec![("geometry", "roundRect"), (key, value)],
                "fontScale" | "lnSpcReduction" => vec![("autoFit", "normal"), (key, value)],
                _ => vec![(key, value)],
            };
            let boxes = texts.map(|text| (props.clone(), text));
            if check(&boxes, "Blank") {
                accepted.push((key, value));
            } else {
                refused.push((key, value));
            }
        }
    }
    assert!(refused.is_empty(), "{refused:?}");
    for _ in 0..25 {
        let boxes: Vec<_> = (0..1 + random(12))
            .map(|_| {
                let mut props: Vec<(&str, &str)> = Vec::new();
                for _ in 0..random(7) {
                    let one = accepted[random(accepted.len())];
                    if props.iter().all(|p| p.0 != one.0) {
                        props.push(one);
                    }
                }
                (props, texts[random(texts.len())])
            })
            .collect();
        check(&boxes, "Blank");
    }
}

/// The history retains every line of a box twice for each later table.
#[test]
fn tables_after_a_long_formatted_box_yield_to_the_history_limit() {
    let mut out = Out::new(FileFormat::Pptx);
    let wire = crate::Key::wire;
    let slide = Props::new().with(wire("layout"), "Blank");
    out.add("/", ElementKind::Slide, slide);
    let shape = Props::new()
        .with(wire("width"), "3in")
        .with(wire("height"), "1in")
        .with(wire("font"), "Arial")
        .with(wire("color"), "336699");
    out.add("/slide[1]", ElementKind::Shape, shape);
    let text = Props::new().with(wire("text"), vec!["x"; 2000].join("\n"));
    out.set("/slide[1]/shape[1]", text);
    for _ in 0..300 {
        let data = Props::new().with(wire("data"), "x");
        out.add("/slide[1]", ElementKind::Table, data);
    }
    let slides = [blank_slide()];
    let order = vec![None; out.items.len()];
    let keep = select(&out, &slides, 0, &order);
    let exact = measure::slide(&out, &slides, 0).unwrap();
    let written = exact.rest + exact.boxes[0];
    let kept = keep.iter().filter(|k| **k).count() - 3;
    let limit = SemanticLimits::default().max_snapshot_bytes();
    assert!(kept < 300 && 2 * kept * written < limit);
    assert!(2 * (kept + 1) * (written + 1200 * kept) > limit);
}

fn blank_slide() -> Slide {
    Slide {
        first: 0,
        content: 0,
        timing: 0,
        effects: 0,
        placeholders: 0,
    }
}

fn props(pairs: &[(&'static str, &str)]) -> Props<'static> {
    pairs.iter().fold(Props::new(), |props, (key, value)| {
        let value = match *value {
            "true" => crate::PropValue::Bool(true),
            text => text.to_owned().into(),
        };
        props.with(crate::Key::wire(*key), value)
    })
}

/// The figures of tables and boxes are those of the replay itself.
#[test]
fn tables_and_boxes_cost_what_the_replay_retains() {
    const BOX: [(&str, &str); 2] = [("width", "3in"), ("height", "1in")];
    let long = vec!["x"; 40].join("\n");
    let mut out = Out::new(FileFormat::Pptx);
    // Later slides have longer names.
    let mut slides = Vec::new();
    for first in 0..12 {
        out.add("/", ElementKind::Slide, props(&[("layout", "Blank")]));
        slides.push(Slide {
            first,
            ..blank_slide()
        });
    }
    let shape = |out: &mut Out, more: &[(&'static str, &str)]| {
        out.add(
            "/slide[12]",
            ElementKind::Shape,
            props(&[&BOX[..], more].concat()),
        );
    };
    shape(&mut out, &[("text", "a"), ("name", "One")]);
    shape(&mut out, &[("font", "Arial"), ("name", "Two")]);
    out.set("/slide[12]/shape[2]", props(&[("text", &long)]));
    let tables: [&[(&str, &str)]; 5] = [
        &[
            ("data", "a,b;c,d"),
            ("name", "A & \"B\""),
            ("bandedRows", "true"),
        ],
        &[
            ("data", "a,;,"),
            ("name", "T"),
            ("colWidths", "3cm,40000emu"),
        ],
        &[
            ("data", "<&>,'\""),
            ("name", "T"),
            ("rowHeight", "3cm"),
            ("firstCol", "true"),
        ],
        &[
            ("data", "λ"),
            ("name", "T"),
            ("x", "-3cm"),
            ("y", "0emu"),
            ("height", "7emu"),
        ],
        &[
            ("data", "1;2;3"),
            ("name", "T"),
            ("height", "1000001emu"),
            ("style", "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"),
        ],
    ];
    for (i, table) in tables.iter().enumerate() {
        let mut table = props(table);
        // A dump always writes the flags that default to true.
        for flag in ["firstRow", "bandedRows"] {
            let key = crate::Key::wire(flag);
            if table.get(key.clone()).is_none() {
                table.push(key, crate::PropValue::Bool(false));
            }
        }
        out.add("/slide[12]", ElementKind::Table, table);
        if i % 2 == 0 {
            out.set(
                &format!("/slide[12]/table[{}]", i + 1),
                props(&[("alt", "é & \"")]),
            );
        }
        shape(&mut out, &[("text", "b"), ("name", "Next")]);
        shape(&mut out, &[("text", "c"), ("name", "Next")]);
    }
    let order = vec![None; out.items.len()];
    let costs: Vec<_> = (0..12)
        .map(|i| {
            let exact = measure::slide(&out, &slides, i).unwrap();
            Charge::read(&out, &slides, i, &order, Some(&exact), BatchMode::Atomic)
        })
        .collect();
    let cost = &costs[11];
    let grids = cost
        .grids
        .iter()
        .map(|g| g.bytes + g.alt.unwrap_or_default());
    let bytes = cost.bytes + grids.sum::<usize>();
    let strings: usize = cost.grids.iter().filter_map(|g| g.strings).sum();
    // The identities are 4, 7, 10, 13 and 16.
    let strings = strings + 8 + cost.strings;
    let plan = admit(&out, &costs, 0);
    assert!(plan.keep.iter().all(|k| *k));

    let blank = crate::create(FileFormat::Pptx).unwrap();
    let commit = blank.batch(out.items.clone(), BatchMode::Atomic).unwrap();
    let node = commit.file().get("/slide[12]").unwrap();
    let xml = node.as_pptx().unwrap().slide_xml().unwrap();
    // The bytes reserve five digits for the identity of a table.
    assert_eq!(bytes, xml.len() + 5 * 5 - 8);
    let text = std::str::from_utf8(xml).unwrap();
    let last = text.rfind("<p:sp ").unwrap()..text.rfind("</p:sp>").unwrap() + 7;
    let before = [&xml[..last.start], &xml[last.end..]].concat();
    let read = litchi_pptx::media_parts::strings::slide(&before).unwrap();
    assert_eq!(strings, read);
    let actual = commit.diagnostics().snapshot_bytes();
    assert!(plan.history >= actual, "{} {actual}", plan.history);
    // Each slide that is added has a reserve.
    assert!(
        plan.history - actual < 12 * 700,
        "{} {actual}",
        plan.history
    );

    // Best effort commits each of the adjacent boxes.
    let costs: Vec<_> = (0..12)
        .map(|i| {
            let exact = measure::slide(&out, &slides, i).unwrap();
            let mode = BatchMode::BestEffort;
            Charge::read(&out, &slides, i, &order, Some(&exact), mode)
        })
        .collect();
    let plan = admit(&out, &costs, 0).history;
    let blank = crate::create(FileFormat::Pptx).unwrap();
    let commit = blank
        .batch(out.items.clone(), BatchMode::BestEffort)
        .unwrap();
    let actual = commit.diagnostics().snapshot_bytes();
    assert!(
        plan >= actual && plan - actual < 12 * 700,
        "{plan} {actual}"
    );
}

/// A link on each slide back to the first must not make the measuring of
/// later slides add all slides before them.
#[test]
fn a_slide_with_jumps_is_measured_on_a_deck_of_one_slide() {
    let mut out = Out::new(FileFormat::Pptx);
    let mut slides = Vec::new();
    for i in 1..=12 {
        let slide = format!("/slide[{i}]");
        slides.push(Slide {
            first: out.items.len(),
            ..blank_slide()
        });
        out.add("/", ElementKind::Slide, props(&[("layout", "Blank")]));
        // The last slide jumps to each of them.
        let mut links = vec!["slide[1]".to_owned(), format!("slide[{i}]")];
        if i == 12 {
            links.extend((1..=12).map(|k| format!("slide[{k}]")));
            links.push("https://example.org/".to_owned());
            links.push("slide[1]".to_owned());
        }
        for link in links {
            let shape = [
                ("width", "3in"),
                ("height", "1in"),
                ("text", "Back\nand on"),
                ("link", &link),
            ];
            out.add(&slide, ElementKind::Shape, props(&shape));
        }
    }
    let order = vec![None; out.items.len()];
    let mut costs: Vec<_> = (0..12)
        .map(|i| {
            let items = &out.items[range(&out, &slides, i)];
            let commit = measure::replay(&out, items, &vec![true; items.len()]).unwrap();
            assert!(commit.file().get("/slide[2]").is_err());
            let exact = measure::slide(&out, &slides, i).unwrap();
            Charge::read(
                &out,
                &slides,
                i,
                &order,
                Some(&exact),
                BatchMode::BestEffort,
            )
        })
        .collect();
    let blank = crate::create(FileFormat::Pptx).unwrap();
    let commit = blank
        .batch(out.items.clone(), BatchMode::BestEffort)
        .unwrap();
    assert!(admit(&out, &costs, 0).history >= commit.diagnostics().snapshot_bytes());
    let node = commit.file().get("/slide[12]").unwrap();
    let xml = node.as_pptx().unwrap().slide_xml().unwrap();
    let text = std::str::from_utf8(xml).unwrap();
    assert!(costs[11].bytes >= xml.len());
    let last = text.rfind("<p:sp ").unwrap()..text.rfind("</p:sp>").unwrap() + 7;
    let before = [&xml[..last.start], &xml[last.end..]].concat();
    let read = litchi_pptx::media_parts::strings::slide(&before).unwrap();
    assert!((read..read + 100).contains(&costs[11].strings), "{read}");

    // The patch of each table holds all relationships of its slide.
    for _ in 0..40 {
        let mut table = props(&[("data", "x")]);
        for flag in ["firstRow", "bandedRows"] {
            table.push(crate::Key::wire(flag), crate::PropValue::Bool(false));
        }
        out.add("/slide[12]", ElementKind::Table, table);
    }
    let order = vec![None; out.items.len()];
    let exact = measure::slide(&out, &slides, 11).unwrap();
    costs[11] = Charge::read(
        &out,
        &slides,
        11,
        &order,
        Some(&exact),
        BatchMode::BestEffort,
    );
    let blank = crate::create(FileFormat::Pptx).unwrap();
    let commit = blank
        .batch(out.items.clone(), BatchMode::BestEffort)
        .unwrap();
    let actual = commit.diagnostics().snapshot_bytes();
    let plan = admit(&out, &costs, 0).history;
    assert!(
        plan >= actual && plan - actual < actual / 20,
        "{plan} {actual}"
    );
}
