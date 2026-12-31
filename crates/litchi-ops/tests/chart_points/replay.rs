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
