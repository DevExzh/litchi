//! File and family views of native iWork packages.

#![cfg(all(
    feature = "markdown",
    any(feature = "numbers", feature = "pages", feature = "keynote")
))]

use std::path::Path;

use litchi_ops::File;
#[cfg(feature = "numbers")]
use litchi_ops::markdown::MarkdownOptions;
use litchi_ops::markdown::ToMarkdown;

fn read(path: &str) -> File {
    litchi_ops::open(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/iwork")
            .join(path),
    )
    .expect("open native fixture")
}

#[cfg(feature = "numbers")]
mod numbers {
    use super::*;

    #[test]
    fn formula_text_and_numbers_come_from_the_stored_results() {
        let file = read("numbers/formula-events-native.numbers");
        let markdown = file.to_markdown().unwrap();
        assert_eq!(file.workbook().unwrap().to_markdown().unwrap(), markdown);
        assert_eq!(
            markdown,
            concat!(
                "# Sheet 1\n\n## shared\\-model\n\n",
                "| Kind | Value | Note |\n|----------|----------|----------|\n",
                "| Number | 42.5 | 6 |\n",
                "| Boolean | true | 北京 |\n",
                "|  | Café北京 | 48.5 |\n\n"
            )
        );
        let file = read("numbers/cell-value-native.numbers");
        let markdown = file.to_markdown().unwrap();
        assert!(markdown.contains("Text Café, \"北京\""));
        assert!(markdown.contains("Text line one<br>line two"));
        assert!(markdown.contains("| Formula | 43.5 | Cached number |"));
        assert!(
            markdown.contains("| Error | ERROR: \\=(1/0) | Cached error |"),
            "{markdown}"
        );
    }

    #[test]
    fn canvas_drawings_and_multiple_grids_use_the_worksheet_names() {
        let file = read("numbers/table-relocation-native-resaved.numbers");
        let markdown = file.to_markdown().unwrap();
        assert_eq!(markdown.matches("# ").count(), 3);
        assert!(
            markdown.starts_with("# Sheet 1\n\n![Image]\n\n"),
            "{markdown}"
        );
        assert!(markdown.contains("# Sheet 2: Destination table\n\n| Destination stays |"));
        assert!(markdown.contains("# Sheet 2: Table 1\n\n| Native relocation saved marker |"));
        let charts = read("numbers/chart-font-size-two-sheet.numbers")
            .to_markdown()
            .unwrap();
        assert_eq!(
            charts,
            "# Primary chart\n\n![Chart]\n\n# Secondary chart\n\n![Chart]\n\n"
        );
    }

    #[test]
    fn a_populated_merge_extends_the_trimmed_grid_and_escapes_html() {
        use litchi_ops::{Key, NewNode, keys, props};

        let file = read("numbers/basic.numbers")
            .set(
                "/sheet[1]/table[1]/D5",
                props! { keys::cell::VALUE => "<Q1> & Q2" },
            )
            .unwrap()
            .add(
                "/sheet[1]/table[1]",
                NewNode::wire("mergeCell").prop(Key::wire("ref"), "D5:E6"),
            )
            .unwrap()
            .into_file();
        let markdown = file.to_markdown().unwrap();
        assert!(markdown.contains("<table>"), "{markdown}");
        assert!(markdown.contains("colspan=\"2\""));
        assert!(markdown.contains("rowspan=\"2\""));
        assert!(markdown.contains("&lt;Q1&gt; &amp; Q2"));
    }

    #[test]
    fn metadata_follows_the_yaml_feature_on_both_routes() {
        let file = read("numbers/basic.numbers");
        let options = MarkdownOptions::default().with_metadata(true);
        let from_file = file.to_markdown_with_options(&options);
        let from_view = file.workbook().unwrap().to_markdown_with_options(&options);
        #[cfg(feature = "yaml")]
        assert_eq!(from_file.unwrap(), from_view.unwrap());
        #[cfg(not(feature = "yaml"))]
        for result in [from_file, from_view] {
            let error = result.unwrap_err();
            assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
            assert_eq!(error.format(), Some(litchi_core::FileFormat::Numbers));
        }
    }
}

#[cfg(feature = "pages")]
mod pages {
    use super::*;

    #[test]
    fn adjacent_footnotes_follow_their_text_and_escape_their_definitions() {
        use litchi_ops::markdown::{LineBreakStyle, MarkdownOptions};
        use litchi_ops::{Key, NewNode};

        let source = read("pages/basic.pages")
            .set(
                "/body/p[2]",
                litchi_ops::props! { litchi_ops::keys::TEXT => "Plan 🎯" },
            )
            .unwrap();
        let first = source
            .add(
                "/body/p[2]",
                NewNode::wire("footnote")
                    .prop(Key::wire("text"), "Table *A*")
                    .prop(Key::wire("mark"), "†"),
            )
            .unwrap()
            .file;
        let file = first
            .add(
                "/body/p[2]",
                NewNode::wire("footnote").prop(Key::wire("text"), "See [2]\u{2028}Continued"),
            )
            .unwrap()
            .file;
        let reopened = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
        let markdown = reopened.to_markdown().unwrap();
        assert_eq!(
            markdown,
            reopened.document().unwrap().to_markdown().unwrap()
        );
        assert!(markdown.contains("Plan 🎯[^fn-1][^fn-2]\n\n"), "{markdown}");
        assert!(
            markdown.ends_with("[^fn-1]: † Table \\*A\\*\n[^fn-2]: See \\[2\\]\n    Continued\n"),
            "{markdown}"
        );
        assert!(!markdown.contains('\u{e}'));
        let options = MarkdownOptions::default().with_line_break_style(LineBreakStyle::Hard);
        let hard = reopened.to_markdown_with_options(&options).unwrap();
        assert!(
            hard.ends_with("[^fn-2]: See \\[2\\]\\\n    Continued\n"),
            "{hard}"
        );
    }

    #[test]
    fn both_endnote_placements_use_endnote_labels() {
        use litchi_ops::{Key, NewNode};

        let source = read("pages/basic.pages");
        for scope in ["section", "document"] {
            let file = source
                .add(
                    "/body/p[2]",
                    NewNode::wire("endnote")
                        .prop(Key::wire("scope"), scope)
                        .prop(Key::wire("text"), "Details"),
                )
                .unwrap()
                .file;
            let markdown = file.to_markdown().unwrap();
            assert!(markdown.contains("verification[^en-1]\n\n"), "{markdown}");
            assert!(markdown.ends_with("[^en-1]: Details\n"), "{markdown}");
            assert_eq!(markdown.matches("Details").count(), 1);
        }
    }

    #[test]
    fn blank_tables_and_the_margins_of_a_single_cell_keep_their_dimensions() {
        let source = read("pages/body-table-catalog-native.pages");
        let empty = source.to_markdown().unwrap();
        let (first, second) = empty.split_once("## Table 2").unwrap();
        assert_eq!(
            first
                .lines()
                .filter(|&line| line == "|  |  |  |  |")
                .count(),
            5
        );
        assert_eq!(second.lines().filter(|&line| line == "|  |  |").count(), 3);

        let edited = source
            .set(
                "/body/tbl[1]/tr[4]/tc[3]",
                litchi_ops::props! { litchi_ops::keys::TEXT => "C4" },
            )
            .unwrap();
        let markdown = edited.to_markdown().unwrap();
        let (first, after) = markdown.split_once("## Table 2").unwrap();
        assert_eq!(after, second);
        assert!(
            first.ends_with(concat!(
                "|  |  |  |  |\n|----------|----------|----------|----------|\n",
                "|  |  |  |  |\n|  |  |  |  |\n|  |  | C4 |  |\n|  |  |  |  |\n\n"
            )),
            "{markdown}"
        );
    }

    #[test]
    fn anchors_preserve_the_order_of_body_text_and_populated_tables() {
        let file = read("pages/body-table-cells-native.pages");
        let markdown = file.to_markdown().unwrap();
        assert_eq!(file.document().unwrap().to_markdown().unwrap(), markdown);
        assert!(
            markdown.starts_with("Pages hidden\\-axis native oracle"),
            "{markdown}"
        );
        let (first, second) = markdown.split_once("2026\\-09\\-09").unwrap();
        assert!(first.contains("| Alpha | 12.5 | TRUE | 北京 |"));
        assert!(first.contains("| Total | 5.5 |"));
        assert!(second.contains("1h 30m"));
        assert!(second.contains("ERROR: \\=(1/0)"));
        assert!(!markdown.contains('\u{fffc}'));
    }

    fn inline_objects(with_table: bool, object: Option<&str>) -> File {
        use litchi_pages::drawable::{Point, Size};
        use litchi_pages::table::{creation::NewTable, values::Value};
        use litchi_pages::{Position, TextPosition};

        let File::Pages(handle) = read("pages/body-table-catalog-native.pages")
            .set(
                "/body/p[1]",
                litchi_ops::props! { litchi_ops::keys::TEXT => "Plan 🎯North" },
            )
            .unwrap()
        else {
            panic!("Pages fixture")
        };
        let package = handle.pages().unwrap();
        let offset = "Plan 🎯".encode_utf16().count();
        let created;
        let package = if with_table {
            created = package
                .edit_body_table_creation()
                .insert(
                    Position::new(offset),
                    NewTable::new(2, 2).with_cell(0, 0, Value::Text("Quarter".into())),
                )
                .unwrap()
                .commit()
                .unwrap();
            created.package()
        } else {
            package
        };
        let mut bytes = Vec::new();
        if let Some(kind) = object {
            let anchor = TextPosition::from_utf16_index(offset + usize::from(with_table)).unwrap();
            let point = Point { x: 20., y: 40. };
            let size = Size {
                width: 90.,
                height: 50.,
            };
            let mut edit = package.edit_body_media();
            match kind {
                "image" => {
                    let image = include_bytes!(
                        "../../../test-data/iwork/keynote/media-replacement-assets/poster.png"
                    );
                    edit.add_image(
                        anchor,
                        "poster.png",
                        image,
                        litchi_pages::image::Options::new(point, size).unwrap(),
                    )
                    .unwrap();
                },
                "box" => {
                    edit.add_text_box(anchor, "Status *A*", point, size)
                        .unwrap();
                },
                _ => panic!("unexpected object"),
            }
            edit.commit()
                .unwrap()
                .package()
                .write_to(&mut bytes)
                .unwrap();
        } else {
            package.write_to(&mut bytes).unwrap();
        }
        litchi_ops::open_bytes(bytes).unwrap()
    }

    #[test]
    fn an_inline_table_splits_the_paragraph_at_the_utf16_offset() {
        let file = inline_objects(true, None);
        let markdown = file.to_markdown().unwrap();
        let (before, after) = markdown.split_once("| Quarter |").unwrap();
        assert!(before.starts_with("Plan 🎯\n\n"), "{markdown}");
        assert!(
            after.starts_with("  |\n|----------|----------|\n|  |  |\n"),
            "{markdown}"
        );
        assert!(after.contains("\n\nNorth\n\n"), "{markdown}");
    }

    #[test]
    fn images_keep_words_separate_and_text_boxes_keep_their_place() {
        use litchi_core::{TextOutputError, TextOutputOptions};

        for (with_table, kind, expected) in [
            (false, "image", "Plan 🎯 North"),
            (true, "image", "Plan 🎯\nQuarter\nNorth"),
            (false, "box", "Plan 🎯\nStatus *A*\nNorth"),
            (true, "box", "Plan 🎯\nQuarter\nStatus *A*\nNorth"),
        ] {
            let file = inline_objects(with_table, Some(kind));
            let text = file.text().unwrap();
            assert_eq!(text.trim_end(), expected);
            let mut buf = Vec::new();
            file.text_to(&mut buf, TextOutputOptions::default())
                .unwrap();
            assert_eq!(buf, text.as_bytes());
            let too_short = TextOutputOptions::new("", "", text.len() as u64 - 1, 1);
            buf.clear();
            assert!(matches!(
                file.text_to(&mut buf, too_short),
                Err(TextOutputError::Limit { .. })
            ));
            assert!(buf.is_empty());
            let markdown = file.to_markdown().unwrap();
            let token = if kind == "image" {
                "![Image]"
            } else {
                r"Status \*A\*"
            };
            let (before, after) = markdown
                .split_once(token)
                .unwrap_or_else(|| panic!("{markdown}"));
            assert_eq!(before.contains("| Quarter |"), with_table);
            assert!(after.starts_with("\n\nNorth\n\n"), "{markdown}");
            assert!(!after.contains(token));
            assert!(!markdown.contains("![Shape]"));
        }
    }

    #[test]
    fn covered_cells_select_html_and_non_table_objects_get_placeholders() {
        let markdown = read("pages/body-table-merges-native.pages")
            .to_markdown()
            .unwrap();
        assert!(markdown.contains("colspan=\"2\""), "{markdown}");
        assert!(markdown.contains("5.5"));
        for (path, token) in [
            ("pages/image-adjustments-native.pages", "![Image]"),
            ("pages/chart-data-native.pages", "![Chart]"),
            ("pages/audio-playback-native.pages", "![Media]"),
        ] {
            let markdown = read(path).to_markdown().unwrap();
            assert_eq!(markdown.matches(token).count(), 1, "{path}: {markdown}");
            assert!(!markdown.contains('\u{fffc}'));
        }
    }
}

#[cfg(feature = "keynote")]
mod keynote {
    use super::*;

    #[test]
    fn a_text_box_after_a_table_keeps_its_reading_position() {
        use litchi_keynote::{SlideSelector, slide::drawable::Geometry};

        let File::Keynote(handle) = read("keynote/slide-table-read-native.key") else {
            panic!("Keynote fixture")
        };
        let package = handle.keynote().unwrap();
        let mut edit = package.edit_slide_drawables();
        edit.add_text_box(
            SlideSelector::index(0),
            Geometry::new(100.0, 900.0, 500.0, 80.0),
            "After table",
        )
        .unwrap();
        let mut bytes = Vec::new();
        edit.commit()
            .unwrap()
            .package()
            .write_to(&mut bytes)
            .unwrap();
        let file = litchi_ops::open_bytes(bytes).unwrap();
        let mut streamed = Vec::new();
        file.text_to(&mut streamed, Default::default()).unwrap();
        let plain = file.text().unwrap();
        assert_eq!(plain.as_bytes(), streamed);
        for text in [plain, file.to_markdown().unwrap()] {
            let (before, after) = text.split_once("13.5").unwrap();
            assert!(before.contains("2026"), "{text}");
            assert!(after.contains("After table"), "{text}");
            assert_eq!(text.matches("After table").count(), 1);
        }
    }

    #[test]
    fn sparse_slide_tables_keep_blank_rows_and_merged_cells() {
        let markdown = read("keynote/table-discovery.key").to_markdown().unwrap();
        assert_eq!(
            markdown
                .lines()
                .filter(|&line| line == "|  |  |  |  |")
                .count(),
            4
        );
        let merged = read("keynote/slide-table-read-native.key")
            .to_markdown()
            .unwrap();
        assert_eq!(merged.matches("<tr>").count(), 5);
        assert!(
            merged.contains("<td colspan=\"2\" rowspan=\"2\"></td>"),
            "{merged}"
        );
    }

    #[test]
    fn title_body_text_boxes_and_tables_appear_once_without_notes() {
        let file = read("keynote/slide-table-read-native.key");
        let markdown = file.to_markdown().unwrap();
        assert_eq!(
            file.presentation().unwrap().to_markdown().unwrap(),
            markdown
        );
        for text in [
            "Litchi native Keynote fixture",
            "Buffa lazy\\-view migration verification",
            "2026\\-08\\-07",
            "Buffa discovery",
            "<td>Café 北京</td><td>12.5</td><td>TRUE</td><td>13.5</td>",
        ] {
            assert_eq!(markdown.matches(text).count(), 1, "{text} in {markdown}");
        }
        let slides = read("keynote/multi-slide.key").to_markdown().unwrap();
        assert_eq!(slides.matches("\n---\n").count(), 4);
        assert!(slides.contains("# Slide 2 Agenda"));
        assert!(slides.contains("# Slide 5 Agenda (continued)"));
        assert!(!slides.contains("Welcome everyone."));
        assert!(!slides.contains("Walk through the agenda."));
    }
}
