//! Reference lines remain independent of ordinary data series.
use super::*;
use std::io::{Cursor, Read};

pub(super) fn xml(file: &File) -> String {
    let mut zip = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut text = String::new();
    let name = zip
        .file_names()
        .flatten()
        .find(|n| n.ends_with("/charts/chart1.xml"))
        .unwrap()
        .into_owned();
    zip.by_name(&name)
        .unwrap()
        .read_to_string(&mut text)
        .unwrap();
    text
}

#[test]
fn targets_follow_the_categories_without_becoming_data() {
    for (format, root, child) in [
        (FileFormat::Xlsx, "/Sheet1", None),
        (FileFormat::Xlsb, "/Sheet1", None),
        (
            FileFormat::Pptx,
            "/slide[1]",
            Some(("/", "slide", "layout")),
        ),
        (
            FileFormat::Docx,
            "/body/p[1]",
            Some(("/body", "paragraph", "text")),
        ),
    ] {
        let mut blank = create(format).unwrap();
        if let Some((parent, kind, key)) = child {
            blank = blank
                .add(parent, NewNode::wire(kind).prop(Key::wire(key), "Blank"))
                .unwrap()
                .file;
        }
        for kind in ["column", "line", "area"] {
            let chart = NewNode::wire("chart")
                .prop(Key::wire("chartType"), kind)
                .prop(Key::wire("categories"), "A,B,C")
                .prop(Key::wire("data"), "Sales:1,4,2;Plan:3,3,3")
                .prop(Key::wire("referenceLine"), "5:FF0000:Target:dash");
            let added = blank
                .add(root, chart)
                .unwrap_or_else(|e| panic!("{format:?} {kind}: {e}"));
            let path = added.path.to_string();
            let bytes = added.file.to_bytes().unwrap();
            let file = open_bytes(bytes.clone()).unwrap();
            let chart = file.get(path.as_str()).unwrap();
            let prop = chart
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == "referenceline")
                .unwrap();
            assert_eq!(prop.value().to_string(), "5:FF0000:Target:dash");
            assert_eq!(file.query("series").unwrap().count(), 2);
            assert_eq!(file.query("chart[referenceline]").unwrap().count(), 1);
            assert_eq!(xml(&file).matches("<c:v>5</c:v>").count(), 3);
            let reset = set(&path, &[("targetline", "5:Target:FF0000:dash")]);
            let adjust = set(&path, &[("refline", "-2:#11223380:Cost & Tax:solid")]);
            assert!(file.apply(&reset).unwrap().file().to_bytes().unwrap() == bytes);
            let changed = file.apply(&adjust).unwrap();
            let part = xml(changed.file());
            assert!(part.contains("Cost &amp; Tax") && part.contains("112233"));
            assert!(!changed.file().apply(&adjust).unwrap().value().changed);
            assert!(
                changed
                    .patch()
                    .inverse()
                    .apply(changed.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
            let grow = set(
                &path,
                &[
                    ("categories", "A,B,C,D"),
                    ("data", "Sales:1,4,2,6;Plan:3,3,3,3"),
                ],
            );
            let grown = file.apply(&grow).unwrap();
            assert_eq!(xml(grown.file()).matches("<c:v>5</c:v>").count(), 4);
            let removed = file.apply(set(&path, &[("refline", "none")])).unwrap();
            assert!(!xml(removed.file()).contains("Target"));
            assert_eq!(removed.file().query("series").unwrap().count(), 2);
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let restored = file.batch([&adjust, &reset], mode).unwrap();
                assert_eq!(xml(restored.file()), xml(&file));
                if child.is_none() {
                    let dump = file.dump().unwrap();
                    assert!(
                        dump.warnings().is_empty(),
                        "{format:?} {kind} {:?}",
                        dump.warnings()
                    );
                    assert_eq!(
                        xml(blank.batch(dump.items(), mode).unwrap().file()),
                        xml(&file)
                    );
                }
            }
        }
    }
}

#[test]
fn duplicate_or_unavailable_lines_name_the_assignment() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let base = NewNode::wire("chart").prop(Key::wire("data"), "Plan:1,2,3");
    for fields in [
        [("chartType", "pie"), ("TargetLine", "2")],
        [("TargetLine", "2"), ("chartType", "pie")],
    ] {
        let err = blank
            .add(
                "/Sheet1",
                base.clone().with_props(Props::from_wire(fields)).unwrap(),
            )
            .unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::UnsupportedProperty, Some("TargetLine"))
        );
    }
    let file = blank.add("/Sheet1", base).unwrap().file;
    for bad in [
        "NaN",
        "eight",
        "0:FF0000:test:unknown",
        "4:00ABCD:t:dash:extra",
    ] {
        let err = file
            .apply(set("/Sheet1/chart[1]", &[("RefLine", bad)]))
            .unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::InvalidValue, Some("RefLine"))
        );
    }
    assert!(
        file.apply(set(
            "/Sheet1/chart[1]",
            &[("targetline", "3"), ("RefLine", "2")]
        ))
        .is_err()
    );
}

#[test]
fn a_warning_skips_the_alias_and_still_changes_the_title() {
    use litchi_ops::ItemResult;
    use litchi_ops::batch::{Options, Unsupported};
    let blank = create(FileFormat::Xlsx).unwrap();
    let path = "/Sheet1/chart[1]";
    let key = "TargetLine";
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (kind, data) in [("pie", "A:1,2,3"), ("column", "A:1")] {
        let chart = NewNode::wire("chart")
            .prop(Key::wire("chartType"), kind)
            .prop(Key::wire("data"), data);
        let file = blank.add("/Sheet1", chart).unwrap().file;
        let command = set(path, &[(key, "2"), ("title", "Updated")]);
        let one = file.apply_with(&command, &warn).unwrap();
        assert_eq!(one.value().warnings[0].property_wire(), Some(key));
        check(one.file(), path, &[("title", "Updated")]);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch_with([&command], &warn.mode(mode)).unwrap();
            let ItemResult::Applied(applied) = &batch.value()[0] else {
                panic!("title change missing from {kind}")
            };
            assert_eq!(applied.warnings[0].property_wire(), Some(key));
            assert_eq!(xml(batch.file()), xml(one.file()));
        }
    }
}

pub(super) fn replace_xml(file: &File, change: impl Fn(&str) -> String) -> File {
    replace_part(file, "/charts/chart1.xml", change)
}

pub(super) fn replace_part(file: &File, suffix: &str, change: impl Fn(&str) -> String) -> File {
    use std::io::Write;
    let mut input = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..input.len() {
        let mut part = input.by_index(i).unwrap();
        let name = part.name().unwrap().into_owned();
        if name.ends_with(suffix) {
            let mut xml = String::new();
            part.read_to_string(&mut xml).unwrap();
            output
                .start_file(name, zip::write::SimpleFileOptions::default())
                .unwrap();
            output.write_all(change(&xml).as_bytes()).unwrap();
        } else {
            output.raw_copy_file(part).unwrap();
        }
    }
    open_bytes(output.finish().unwrap().into_inner()).unwrap()
}

pub(super) fn column(format: FileFormat) -> (File, String) {
    let mut blank = create(format).unwrap();
    let parent = match format {
        FileFormat::Pptx => {
            blank = blank
                .add(
                    "/",
                    NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
                )
                .unwrap()
                .file;
            "/slide[1]"
        },
        FileFormat::Docx => {
            blank = blank
                .add(
                    "/body",
                    NewNode::wire("paragraph").prop(Key::wire("text"), "Sales"),
                )
                .unwrap()
                .file;
            "/body/p[1]"
        },
        _ => "/Sheet1",
    };
    let added = blank
        .add(
            parent,
            NewNode::wire("chart")
                .prop(Key::wire("categories"), "A,B,C")
                .prop(Key::wire("data"), "Sales:1,4,2"),
        )
        .unwrap();
    (added.file, added.path.to_string())
}

const HOSTS: [FileFormat; 4] = [
    FileFormat::Xlsx,
    FileFormat::Xlsb,
    FileFormat::Docx,
    FileFormat::Pptx,
];

#[test]
fn target_reuses_signed_plot_axes() {
    let signed =
        open_bytes(include_bytes!("../../../../test-data/ooxml/pptx/line-chart.pptx").to_vec())
            .unwrap();
    let original = xml(&signed);
    let ids = original
        .split("<c:axId val=\"")
        .skip(1)
        .take(2)
        .map(|s| s.split_once('"').unwrap().0)
        .collect::<Vec<_>>();
    assert!(ids.iter().all(|v| v.starts_with('-')));
    let check_axes = |file: &File| {
        let text = xml(file);
        for id in &ids {
            assert_eq!(
                text.matches(&format!("<c:axId val=\"{id}\"")).count(),
                3,
                "{id}"
            );
        }
    };
    let target = |path: &str| set(path, &[("refline", "3")]);
    check_axes(signed.apply(target("/slide[1]/chart[1]")).unwrap().file());
    // Other signed-axis examples use unsupported plot families. Never
    // create a line with dangling identifiers in these files either.
    for bytes in [
        include_bytes!("../../../../test-data/ooxml/pptx/radar-chart.pptx").as_slice(),
        include_bytes!("../../../../test-data/ooxml/pptx/scatter-chart.pptx").as_slice(),
    ] {
        let file = open_bytes(bytes.to_vec()).unwrap();
        let err = file.apply(target("/slide[1]/chart[1]")).unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::UnsupportedProperty, Some("refline"))
        );
    }
    for format in HOSTS {
        let (file, path) = column(format);
        let source = replace_xml(&file, |x| {
            x.replace("500000001", ids[0]).replace("500000002", ids[1])
        });
        let added = source.apply(target(&path)).unwrap();
        check_axes(added.file());
        let updated = added
            .file()
            .apply(set(&path, &[("series1.values", "4,5,6")]))
            .unwrap();
        check_axes(updated.file());
        let plain = source
            .apply(set(&path, &[("series1.values", "4,5,6")]))
            .unwrap();
        assert_eq!(
            xml(updated
                .file()
                .apply(set(&path, &[("refline", "none")]))
                .unwrap()
                .file()),
            xml(plain.file())
        );
    }
}

#[test]
fn target_spans_blank_positions() {
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let mut file = create(format).unwrap();
        for (at, v) in [
            ("A1", "Region"),
            ("B1", "Sales"),
            ("A2", "First"),
            ("A9", "Last"),
            ("B3", "4"),
        ] {
            file = file
                .apply(set(&format!("/Sheet1/{at}"), &[("value", v)]))
                .unwrap()
                .file()
                .clone();
        }
        for file in [
            file.clone(),
            file.apply(set("/Sheet1/B9", &[("value", "6")]))
                .unwrap()
                .file()
                .clone(),
            file.apply(set("/Sheet1/A4", &[("value", "Other")]))
                .unwrap()
                .file()
                .clone(),
        ] {
            for (key, range) in [
                ("series1.values", "Sheet1!$B$2:$B$9"),
                ("dataRange", "Sheet1!A1:B9"),
            ] {
                let chart = NewNode::wire("chart").prop(Key::wire(key), range);
                let added = file
                    .add("/Sheet1", chart.clone().prop(Key::wire("refline"), "20"))
                    .unwrap();
                let plain = file.add("/Sheet1", chart).unwrap();
                let edited = plain
                    .file
                    .apply(set("/Sheet1/chart[1]", &[("targetLine", "20")]))
                    .unwrap();
                for f in [&added.file, edited.file()] {
                    assert_eq!(
                        xml(f).matches("<c:v>20</c:v>").count(),
                        8,
                        "{format:?} {key}"
                    );
                }
            }
        }
    }
}

#[test]
fn uncached_chart_uses_its_cell_range() {
    let uncached = open_bytes(
        include_bytes!("../../../../test-data/ooxml/defined-names/chart-usershape.xlsx").to_vec(),
    )
    .unwrap();
    let edited = uncached
        .apply(set("/sheet[1]/chart[1]", &[("refline", "20")]))
        .unwrap();
    assert_eq!(xml(edited.file()).matches("<c:v>20</c:v>").count(), 5);
}

fn read_line(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == "referenceline")
        .unwrap()
        .value()
        .to_string()
}

#[test]
fn numeric_labels_and_widths_are_unambiguous() {
    for format in HOSTS {
        let (file, path) = column(format);
        let line = |v: &str| set(&path, &[("referenceLine", v)]);
        let mut current = file;
        for (v, width, label) in [
            ("50:114477:2.5:dash", 31750, "Ref (50)"),
            ("50:114477:2:dash:Target", 25400, "Target"),
            ("50:114477::dash:Name : Q1 : Q2", 19050, "Name : Q1 : Q2"),
            ("50:114477:12", 19050, "12"),
            ("50:114477:2:solid:5", 25400, "5"),
            ("50:114477:Actual", 19050, "Actual"),
        ] {
            let change = current.apply(line(v)).unwrap();
            let chart = xml(change.file());
            let group = chart.split_once("<c:lineChart").unwrap().1;
            assert!(
                group.contains(&format!("w=\"{width}\""))
                    && group.contains(&format!("<c:v>{label}</c:v>")),
                "{v}: {group}"
            );
            let key = read_line(change.file(), &path);
            let bytes = change.file().to_bytes().unwrap();
            assert!(
                change
                    .file()
                    .apply(line(&key))
                    .unwrap()
                    .file()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
            if matches!(format, FileFormat::Xlsx | FileFormat::Xlsb) {
                let dump = change.file().dump().unwrap();
                assert!(dump.warnings().is_empty(), "{v} {:?}", dump.warnings());
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    assert_eq!(
                        xml(create(format)
                            .unwrap()
                            .batch(dump.items(), mode)
                            .unwrap()
                            .file()),
                        chart
                    );
                }
            }
            current = open_bytes(bytes).unwrap();
        }
        for bad in [
            "50:FF0000:-3:dash",
            "50:FF0000:0:dash:T",
            "50:FF0000:101:dot",
            "50:FF0000:NaN:solid",
        ] {
            let err = current.apply(line(bad)).unwrap_err();
            assert_eq!(err.code(), Code::InvalidValue);
            assert!(err.message().contains("width"), "{err}");
        }
    }
}

#[test]
fn named_colors_and_dash_aliases_are_not_labels() {
    let (file, path) = column(FileFormat::Xlsx);
    for (v, color, dash) in [
        ("50:blue", "0000FF", "sysDash"),
        ("50:#F00", "FF0000", "sysDash"),
        ("50:#11223380::dot", "112233", "sysDot"),
        ("50:008800::sysdash_dot", "008800", "sysDashDot"),
    ] {
        let edit = file.apply(set(&path, &[("refline", v)])).unwrap();
        let part = xml(edit.file());
        assert!(
            part.contains("<c:v>Ref (50)</c:v>")
                && part.contains(color)
                && part.contains(&format!("prstDash val=\"{dash}\"")),
            "{v}: {part}"
        );
        let reported = read_line(edit.file(), &path);
        assert!(
            !edit
                .file()
                .apply(set(&path, &[("targetline", &reported)]))
                .unwrap()
                .value()
                .changed
        );
    }
}

#[test]
fn unsupported_line_forms_are_named_and_skipped() {
    let (file, path) = column(FileFormat::Xlsx);
    for v in ["50:accent1", "50;80:00FF00:B"] {
        let cmd = set(&path, &[("RefLine", v), ("title", "Updated")]);
        let err = file.apply(&cmd).unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::UnsupportedProperty, Some("RefLine"))
        );
        use litchi_ops::batch::{Options, Unsupported};
        let applied = file
            .apply_with(&cmd, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(applied.value().warnings[0].property_wire(), Some("RefLine"));
        check(applied.file(), &path, &[("title", "Updated")]);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file
                .batch_with(
                    [&cmd],
                    &Options::new().unsupported(Unsupported::Warn).mode(mode),
                )
                .unwrap();
            assert_eq!(xml(applied.file()), xml(batch.file()));
        }
    }
}

#[test]
fn percent_scale_warning_keeps_the_line() {
    let (file, path) = column(FileFormat::Xlsx);
    for value in ["50", "0.5"] {
        let mut add = BatchItem::new("add");
        add.parent = Some("/Sheet1".into());
        add.kind = Some("chart".into());
        add.props = Some(Props::from_wire([
            ("chartType", "percentStackedLine"),
            ("data", "S:1,2"),
            ("targetline", value),
        ]));
        let created = create(FileFormat::Xlsx).unwrap().apply(add).unwrap();
        assert_eq!(created.value().warnings.len(), usize::from(value == "50"));
        let command = set(
            &path,
            &[("RefLine", value), ("chartType", "columnPercentStacked")],
        );
        let edit = file.apply(command).unwrap();
        assert_eq!(edit.value().warnings.len(), usize::from(value == "50"));
        if let Some(w) = edit.value().warnings.first() {
            assert!(w.message().contains("axis"));
            assert_eq!(w.property_wire(), Some("RefLine"));
        }
        assert!(read_line(edit.file(), &path).starts_with(value));
    }
}

#[test]
fn office_plot_markup_survives_data_and_style_edits() {
    for format in HOSTS {
        let (plain, path) = column(format);
        let original = plain
            .apply(set(&path, &[("refline", "9:008800:Goal")]))
            .unwrap();
        let saved = replace_xml(original.file(), |s| {
            s.replace("<c:marker val=\"0\"/>", "<c:marker val=\"1\"/>")
                .replace(
                    "<c:smooth val=\"0\"/><c:extLst",
                    "<c:smooth val=\"0\"/><!--retained--><c:extLst",
                )
                .replace("w=\"19050\"", "w=\"25400\"")
        });
        let group = |s: &str| {
            s.split_once("<c:lineChart")
                .unwrap()
                .1
                .split_once("</c:lineChart>")
                .unwrap()
                .0
                .to_owned()
        };
        let before = group(&xml(&saved));
        assert!(before.contains("retained"));
        for change in [
            "series1.values",
            "categories",
            "preset",
            "lineWidth",
            "lineDash",
        ] {
            let input = match change {
                "series1.values" => "8,6,1",
                "categories" => "D,E,F",
                "preset" => "dark",
                "lineWidth" => "3",
                _ => "dot",
            };
            let command = set(&path, &[(change, input)]);
            let control = plain.apply(&command).unwrap();
            let edit = saved
                .apply(&command)
                .unwrap_or_else(|e| panic!("{format:?} {change}: {e}"));
            assert_eq!(group(&xml(edit.file())), before);
            let removed = edit
                .file()
                .apply(set(&path, &[("refline", "none")]))
                .unwrap();
            assert_eq!(
                xml(removed.file()),
                xml(control.file()),
                "{format:?} {change}"
            );
        }
        let grow = set(
            &path,
            &[("categories", "A,B,C,D"), ("data", "Sales:1,4,2,7")],
        );
        let grown = saved.apply(&grow).unwrap();
        let after = group(&xml(grown.file()));
        assert_eq!(after.matches("<c:v>9</c:v>").count(), 4);
        assert!(after.contains("retained") && after.contains("w=\"25400\""));
    }
}

#[test]
fn officecli_line_is_replaced_and_removed_without_touching_data() {
    for format in HOSTS {
        let (plain, path) = column(format);
        let original = plain
            .apply(set(&path, &[("refline", "5:FF0000:Plan")]))
            .unwrap();
        let untagged = replace_xml(original.file(), |s| {
            let (head, rest) = s.split_once("<c:extLst").unwrap();
            format!("{head}{}", rest.split_once("</c:extLst>").unwrap().1)
        });
        let remove = set(&path, &[("refline", "none")]);
        let removed = untagged.apply(&remove).unwrap();
        assert!(removed.value().changed);
        assert_eq!(xml(removed.file()), xml(&plain));
        assert_eq!(untagged.query("series").unwrap().count(), 1);
        let replaced = untagged
            .apply(set(&path, &[("refline", "7:00AA00:New")]))
            .unwrap();
        assert_eq!(xml(replaced.file()).matches("<c:ser>").count(), 2);
        assert!(read_line(replaced.file(), &path).contains(":New:"));
        let ambiguous = replace_xml(&untagged, |s| {
            let at = s.find("<c:lineChart").unwrap();
            let end = s.find("</c:lineChart>").unwrap() + "</c:lineChart>".len();
            format!("{}{}{}", &s[..end], &s[at..end], &s[end..])
        });
        let err = ambiguous.apply(&remove).unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::UnsupportedProperty, Some("refline"))
        );
        let data = replace_xml(&untagged, |s| {
            s.replace("</c:marker><c:val><c:numLit>", "</c:marker><c:cat><c:strLit><c:ptCount val=\"3\"/></c:strLit></c:cat><c:val><c:numLit>")
        });
        assert_eq!(data.query("series").unwrap().count(), 2);
        assert!(!data.apply(&remove).unwrap().value().changed);
    }
}

#[test]
fn fewer_series_keep_a_replayable_target() {
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let book = create(format).unwrap();
        let source = book
            .add(
                "/Sheet1",
                NewNode::wire("chart")
                    .prop(Key::wire("data"), "Sales:3,5,4;Plan:4,4,4")
                    .prop(Key::wire("categories"), "A,B,C")
                    .prop(Key::wire("refline"), "6:FF0000:2:dash:Goal"),
            )
            .unwrap();
        let trimmed = source
            .file
            .apply(set(
                "/Sheet1/chart[1]",
                &[("data", "Sales:1,2"), ("categories", "A,B")],
            ))
            .unwrap();
        let dump = trimmed.file().dump().unwrap();
        assert!(
            dump.warnings().is_empty(),
            "{format:?} {:?}",
            dump.warnings()
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            assert_eq!(
                xml(book.batch(dump.items(), mode).unwrap().file()),
                xml(trimmed.file())
            );
        }
    }
}

#[test]
fn a_line_inserted_under_other_namespace_prefixes_remains_editable() {
    let (plain, path) = column(FileFormat::Xlsx);
    let source = replace_xml(&plain, |s| {
        s.replace("xmlns:c=", "xmlns:plot=")
            .replace("<c:", "<plot:")
            .replace("</c:", "</plot:")
            .replace("xmlns:a=", "xmlns:art=")
            .replace("<a:", "<art:")
            .replace("</a:", "</art:")
    });
    let added = source.apply(set(&path, &[("refline", "5")])).unwrap();
    let changed = added
        .file()
        .apply(set(&path, &[("targetline", "7:FF0000:2:dot:Test")]))
        .unwrap();
    assert_eq!(read_line(changed.file(), &path), "7:FF0000:2:dot:Test");
    let removed = changed
        .file()
        .apply(set(&path, &[("refline", "none")]))
        .unwrap();
    assert_eq!(xml(removed.file()), xml(&source));
}

#[test]
fn hidden_plot_markers_and_linked_values_are_distinct() {
    let (plain, path) = column(FileFormat::Xlsx);
    let original = plain.apply(set(&path, &[("refline", "6")])).unwrap();
    let inherited = replace_xml(original.file(), |s| {
        let (before, rest) = s.split_once("<c:extLst").unwrap();
        let before = before.replace(r#"<c:marker><c:symbol val="none"/></c:marker>"#, "");
        format!("{before}{}", rest.split_once("</c:extLst>").unwrap().1)
    });
    let clear = set(&path, &[("RefLine", "none")]);
    assert_eq!(xml(inherited.apply(&clear).unwrap().file()), xml(&plain));
    let linked = replace_xml(original.file(), |s| {
        let (base, line) = s.split_once("<c:lineChart").unwrap();
        let linked = line
            .replace(
                "<c:numLit>",
                "<c:numRef><c:f>Sheet1!$A$1:$A$3</c:f><c:numCache>",
            )
            .replace("</c:numLit>", "</c:numCache></c:numRef>");
        format!("{base}<c:lineChart{linked}")
    });
    let error = linked.apply(clear).unwrap_err();
    assert_eq!(
        (error.code(), error.property_wire()),
        (Code::UnsupportedProperty, Some("RefLine"))
    );
}

#[test]
fn resizing_preserves_the_remaining_target_point_attributes() {
    let (plain, path) = column(FileFormat::Xlsx);
    let chart = plain.apply(set(&path, &[("refline", "6")])).unwrap();
    let styled = replace_xml(chart.file(), |s| {
        let (base, line) = s.split_once("<c:lineChart").unwrap();
        let line = line
            .replace("General", "0.00%")
            .replace(r#"<c:pt idx="0">"#, r#"<c:pt idx="0" formatCode="0.0%">"#);
        format!("{base}<c:lineChart{line}")
    });
    for (labels, values, n) in [("A,B,C,D", "Sales:1,2,3,4", 4), ("A,B", "Sales:1,2", 2)] {
        let edited = styled
            .apply(set(&path, &[("categories", labels), ("data", values)]))
            .unwrap();
        let part = xml(edited.file());
        let target = part.split_once("<c:lineChart").unwrap().1;
        assert_eq!(target.matches("<c:v>6</c:v>").count(), n);
        assert!(
            target.contains("0.00%") && target.contains("0.0%"),
            "{target}"
        );
    }
}

#[test]
fn embedded_chart_properties_survive_both_replay_modes() {
    for (format, parent, path, child, key) in [
        (FileFormat::Docx, "/body", "/body/p[1]", "paragraph", "text"),
        (FileFormat::Pptx, "/", "/slide[1]", "slide", "layout"),
    ] {
        let blank = create(format).unwrap();
        let page = blank
            .add(parent, NewNode::wire(child).prop(Key::wire(key), "Blank"))
            .unwrap()
            .file;
        for kind in ["column", "line", "area"] {
            let chart = NewNode::wire("chart")
                .prop(Key::wire("chartType"), kind)
                .prop(Key::wire("title"), "Revenue")
                .prop(Key::wire("categories"), "A,B,C")
                .prop(Key::wire("axisTitle"), "USD")
                .prop(Key::wire("catTitle"), "Period")
                .prop(Key::wire("axisMax"), "40")
                .prop(Key::wire("axisMin"), "-20")
                .prop(Key::wire("legend"), "bottom")
                .prop(Key::wire("colors"), "229977,775599")
                .prop(Key::wire("data"), "Sales:-15,4,2;Plan:3,3,3")
                .prop(Key::wire("refline"), "12:FF0000:Goal:dash");
            let file = page.add(path, chart).unwrap().file;
            let file = open_bytes(file.to_bytes().unwrap()).unwrap();
            let dump = file.dump().unwrap();
            assert!(
                dump.items()
                    .iter()
                    .any(|i| i.kind.as_deref() == Some("chart")),
                "{format:?} {kind} {dump:?}"
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let rebuilt = blank.batch(dump.items(), mode).unwrap();
                assert_eq!(
                    xml(rebuilt.file()),
                    xml(&file),
                    "{format:?} {kind} {dump:?}"
                );
            }
        }
    }
}

#[test]
fn stretching_the_percentage_axis_does_not_omit_the_chart() {
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let blank = create(format).unwrap();
        let chart = NewNode::wire("chart")
            .prop(Key::wire("chartType"), "columnPercentStacked")
            .prop(Key::wire("data"), "Budget:1,2,3")
            .prop(Key::wire("refline"), "50");
        let file = blank.add("/Sheet1", chart).unwrap().file;
        let dump = file.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            assert_eq!(
                xml(blank.batch(dump.items(), mode).unwrap().file()),
                xml(&file)
            );
        }
    }
}
