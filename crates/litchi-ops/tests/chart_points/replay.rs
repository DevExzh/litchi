//! Rebuilding an embedded chart must not move a value to another category.
use super::{
    reference::{column, replace_xml, xml},
    *,
};

const EMBEDDED: [FileFormat; 2] = [FileFormat::Docx, FileFormat::Pptx];

#[test]
fn sparse_values_and_categories_never_slide_left() {
    for format in EMBEDDED {
        let (file, _) = column(format);
        for points in [["1", "4", "2"], ["A", "B", "C"]] {
            for missing in [0, 1, 2, 3] {
                let changed = replace_xml(&file, |source| {
                    let mut s = source.to_owned();
                    for (i, v) in points.iter().enumerate() {
                        if i == missing || missing == 3 {
                            let point = format!(r#"<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>"#);
                            assert!(s.contains(&point));
                            s = s.replace(&point, "");
                        }
                    }
                    s
                });
                let dump = changed.dump().unwrap();
                assert!(
                    dump.warnings()
                        .iter()
                        .any(|w| w.message().contains("chart")),
                    "{format:?} {points:?} {missing}"
                );
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let blank = create(format).unwrap();
                    let replay = blank.batch(dump.items(), mode).unwrap();
                    assert_eq!(
                        replay.file().query("chart").unwrap().count(),
                        0,
                        "{format:?} {points:?} {missing}"
                    );
                }
            }
        }
    }
}

#[test]
fn automatic_chart_title_keeps_the_series_name() {
    for format in EMBEDDED {
        let (file, _) = column(format);
        let changed = replace_xml(&file, |s| {
            s.replace(
                r#"<c:autoTitleDeleted val="1"/>"#,
                r#"<c:title><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>"#,
            )
        });
        let dump = changed.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(format).unwrap().batch(dump.items(), mode).unwrap();
            assert!(
                xml(replay.file()).contains("<a:t>Sales</a:t>"),
                "{format:?}"
            );
        }
    }
}

#[test]
fn losses_name_chart_content_and_axis_settings() {
    for format in EMBEDDED {
        let (file, _) = column(format);
        for (before, after, loss) in [
            (
                "<c:cat>",
                r#"<c:dLbls><c:dLbl><c:idx val="0"/><c:tx><c:rich><a:p><a:r><a:t>Named</a:t></a:r></a:p></c:rich></c:tx></c:dLbl><c:showVal val="1"/></c:dLbls><c:cat>"#,
                "data labels",
            ),
            (
                r#"<c:orientation val="minMax"/>"#,
                r#"<c:orientation val="maxMin"/>"#,
                "reversed",
            ),
            (
                "<c:cat>",
                r#"<c:spPr><a:solidFill><a:schemeClr val="accent3"/></a:solidFill></c:spPr><c:cat>"#,
                "theme",
            ),
            (
                "<c:legend>",
                r#"<c:legend><c:legendEntry><c:idx val="0"/><c:delete val="1"/></c:legendEntry>"#,
                "legend",
            ),
        ] {
            let changed = replace_xml(&file, |s| {
                assert!(s.contains(before));
                s.replacen(before, after, 1)
            });
            let dump = changed.dump().unwrap();
            assert!(
                dump.warnings().iter().any(|w| w.message().contains(loss)),
                "{format:?} {loss} {:?}",
                dump.warnings()
            );
        }
    }
}

#[test]
fn series_labels_replay_and_rule_exceptions_are_named() {
    for format in EMBEDDED {
        let (file, path) = column(format);
        let labels = replace_xml(&file, |s| {
            s.replace(
                "<c:cat>",
                r#"<c:dLbls><c:showVal val="1"/><c:showCatName val="1"/></c:dLbls><c:cat>"#,
            )
        });
        let dump = labels.dump().unwrap();
        let replay = create(format)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        let chart = xml(replay.file());
        assert!(
            chart.contains(r#"<c:showVal val="1""#) && chart.contains(r#"<c:showCatName val="1""#)
        );
        let painted = file
            .apply(set(&path, &[("colorRule", "2:FF0000:00FF00")]))
            .unwrap();
        let manual = painted
            .file()
            .apply(set(&path, &[("point1.color", "0000FF")]))
            .unwrap();
        assert!(
            manual
                .file()
                .dump()
                .unwrap()
                .warnings()
                .iter()
                .any(|w| w.message().contains("manual point"))
        );
    }
}

#[test]
fn empty_series_does_not_block_its_populated_neighbour() {
    for format in EMBEDDED {
        let (file, path) = column(format);
        let changed = replace_xml(&file, |s| {
            let series = &s[s.find("<c:ser>").unwrap()..s.find("</c:ser>").unwrap() + 8];
            let mut empty = series.replace(r#"val="0""#, r#"val="1""#);
            empty.replace_range(
                empty.find("<c:pt idx=\"0\"><c:v>1").unwrap()..empty.find("</c:numCache>").unwrap(),
                "",
            );
            s.replace("</c:ser>", &format!("</c:ser>{empty}"))
        });
        let edit = changed
            .apply(set(&path, &[("colorRule", "2:FF0000:00FF00")]))
            .unwrap();
        assert_eq!(xml(edit.file()).matches("<c:dPt>").count(), 3);
    }
}

#[test]
fn clearing_a_rule_restores_the_plot_and_allows_type_changes() {
    for format in [
        FileFormat::Docx,
        FileFormat::Pptx,
        FileFormat::Xlsx,
        FileFormat::Xlsb,
    ] {
        let (file, path) = column(format);
        let rule = set(&path, &[("colorRule", "2:FF0000:00FF00")]);
        let changed = file.apply(&rule).unwrap().into_file();
        let line = set(&path, &[("chartType", "line")]);
        let err = changed.apply(&line).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert!(err.message().contains("colorRule"));
        let mut clear = set(&path, &[]);
        clear.props =
            Some(Props::new().with(Key::wire("conditionalcolor"), litchi_ops::PropValue::Null));
        for reset in [clear, set(&path, &[("colorRule", "none")])] {
            let removed = changed.apply(&reset).unwrap();
            assert_eq!(xml(removed.file()), xml(&file));
            assert!(!removed.file().apply(&reset).unwrap().value().changed);
            let undo = removed.patch().inverse().apply(removed.file()).unwrap();
            assert_eq!(xml(&undo), xml(&changed));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let final_file = changed.batch([&reset, &line], mode).unwrap();
                assert!(xml(final_file.file()).contains("<c:lineChart>"));
            }
        }
    }
}

#[test]
fn clear_uses_original_values_and_leaves_other_point_styles_alone() {
    let (file, path) = column(FileFormat::Xlsx);
    let painted = file
        .apply(set(&path, &[("colorRule", "2:FF0000:00FF00")]))
        .unwrap();
    let custom = painted
        .file()
        .apply(set(
            &path,
            &[("point2.color", "333333"), ("point1.line", "0000FF")],
        ))
        .unwrap();
    for fields in [
        [("colorRule", "none"), ("series1.values", "4,3,1")],
        [("series1.values", "4,3,1"), ("colorRule", "none")],
    ] {
        let cleared = custom.file().apply(set(&path, &fields)).unwrap();
        let data = xml(cleared.file());
        assert!(
            !data.contains("colorRule") && !data.contains("FF0000") && !data.contains("00FF00")
        );
        check(
            cleared.file(),
            &path,
            &[("point2.color", "333333"), ("point1.line", "0000FF")],
        );
    }
}

#[test]
fn word_chart_position_uses_the_drawing_not_its_name() {
    let (file, path) = column(FileFormat::Docx);
    let with_text = file
        .set(
            "/body/p[1]/r[1]",
            Props::from_wire([("text", "This is a chart:")]),
        )
        .unwrap();
    assert!(with_text.get(path.as_str()).is_ok());
    assert!(
        !with_text
            .dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.message().contains("moved"))
    );
    for text in ["\t", "\n"] {
        let later = file
            .add(
                "/body/p[1]",
                NewNode::wire("run").prop(Key::wire("text"), text),
            )
            .unwrap()
            .file;
        assert!(
            later
                .dump()
                .unwrap()
                .warnings()
                .iter()
                .any(|w| w.message().contains("moved"))
        );
    }
}

#[test]
fn floating_charts_name_wrapping_and_page_breaks_change_order() {
    let (file, _) = column(FileFormat::Docx);
    let with_break = reference::replace_part(&file, "word/document.xml", |s| {
        s.replace("</w:drawing>", "</w:drawing><w:br w:type=\"page\"/>")
    });
    assert!(
        with_break
            .dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.message().contains("moved"))
    );
    let floating = reference::replace_part(&file, "word/document.xml", |s| {
        s.replace("wp:inline", "wp:anchor")
    });
    assert!(
        floating
            .dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.message().contains("text wrapping") && w.message().contains("position"))
    );
}
