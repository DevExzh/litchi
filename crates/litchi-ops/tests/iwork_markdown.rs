//! File and family views of native iWork packages.

#![cfg(all(
    feature = "markdown",
    any(feature = "numbers", feature = "pages", feature = "keynote")
))]

use std::path::Path;

use litchi_ops::File;
use litchi_ops::markdown::{MarkdownOptions, ToMarkdown};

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
            markdown.contains("| Error | \\=(1/0) | Cached error |"),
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
