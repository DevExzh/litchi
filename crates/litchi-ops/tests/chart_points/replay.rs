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
