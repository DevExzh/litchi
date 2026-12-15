//! Unified reads and writes of the Apple iWork formats:
//! Pages documents, Keynote presentations and Numbers
//! workbooks open as `File::Pages`, `File::Keynote` and `File::Numbers`, read
//! through the iWork object-tree adapter and write through the leaves'
//! focused transactions.

#![cfg(any(feature = "pages", feature = "keynote", feature = "numbers"))]
#![cfg_attr(
    not(all(feature = "pages", feature = "keynote", feature = "numbers")),
    allow(dead_code, unused_imports)
)]

use litchi_core::FileFormat;
use litchi_ops::capabilities::{Capabilities, Support, Verb};
use litchi_ops::view::Mode;
use litchi_ops::{Code, File, Placement, create, open, open_bytes, props};

fn fixture(path: &str) -> std::path::PathBuf {
    std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork")
        .join(path)
}

fn read(path: &str) -> File {
    open_bytes(std::fs::read(fixture(path)).expect("read fixture")).expect("open")
}

fn text(file: &File, path: &str) -> Option<String> {
    file.get(path)
        .expect("path")
        .view()
        .text()
        .expect("text")
        .map(std::borrow::Cow::into_owned)
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).expect("path");
    let format = node.view().format().expect("format");
    format
        .into_iter()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.to_string())
}

fn reopen(file: &File) -> File {
    open_bytes(file.to_bytes().expect("publish")).expect("reopen")
}

#[cfg(feature = "pages")]
mod pages {
    use super::*;

    #[test]
    fn opens_as_pages_from_bytes_and_path() {
        let file = read("pages/basic.pages");
        assert!(matches!(file, File::Pages(_)));
        assert_eq!(file.format(), Some(FileFormat::Pages));
        let from_path = open(fixture("pages/basic.pages")).expect("open path");
        assert!(matches!(from_path, File::Pages(_)));
        assert_eq!(from_path.text().unwrap(), file.text().unwrap());
    }

    #[test]
    fn reads_body_paragraphs_and_sections() {
        let file = read("pages/body-sections-unicode.pages");
        assert_eq!(prop(&file, "/", "sectionCount").as_deref(), Some("2"));
        assert_eq!(
            text(&file, "/body/p[1]").as_deref(),
            Some("Pages borrowed body 😀")
        );
        assert_eq!(
            text(&file, "/body/p[3]").as_deref(),
            Some("Second section marker — end.")
        );
        assert_eq!(prop(&file, "/body/p[3]", "section").as_deref(), Some("2"));
        assert_eq!(
            text(&file, "/section[2]").as_deref(),
            Some("Second section marker — end.")
        );
        let paragraphs: Vec<_> = file
            .query("p")
            .expect("query")
            .map(|node| node.expect("node").kind())
            .collect();
        assert_eq!(paragraphs.len(), 3);
        assert_eq!(
            file.get("/body/p[9]").unwrap_err().code(),
            Code::PathNotFound
        );
        let outline = file.view(Mode::Outline).expect("outline");
        assert!(outline.contains("/section[2]"), "{outline}");
    }

    #[test]
    fn sets_paragraph_text_and_round_trips() {
        let file = read("pages/body-sections-unicode.pages");
        let edited = file
            .set(
                "/body/p[2]",
                props! { litchi_ops::Key::wire("text") => "Edited marker ✓" },
            )
            .expect("set");
        let reopened = reopen(&edited);
        assert_eq!(
            text(&reopened, "/body/p[2]").as_deref(),
            Some("Edited marker ✓")
        );
        assert_eq!(
            text(&reopened, "/body/p[1]").as_deref(),
            Some("Pages borrowed body 😀")
        );
        assert_eq!(
            text(&reopened, "/body/p[3]").as_deref(),
            Some("Second section marker — end.")
        );
        // The source snapshot is untouched.
        assert_eq!(
            text(&file, "/body/p[2]").as_deref(),
            Some("First section marker.")
        );
    }

    #[test]
    fn sets_section_text() {
        let file = read("pages/body-sections-unicode.pages");
        let edited = file
            .set(
                "/section[2]",
                props! { litchi_ops::Key::wire("text") => "Replaced section" },
            )
            .expect("set");
        let reopened = reopen(&edited);
        assert_eq!(
            text(&reopened, "/section[2]").as_deref(),
            Some("Replaced section")
        );
    }

    #[test]
    fn refuses_a_newline_in_paragraph_text() {
        let file = read("pages/basic.pages");
        let error = file
            .set(
                "/body/p[1]",
                props! { litchi_ops::Key::wire("text") => "two\nlines" },
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
    }

    #[test]
    fn exact_noop_set_returns_the_same_bytes() {
        let file = read("pages/basic.pages");
        let current = text(&file, "/body/p[1]").expect("text");
        let edited = file
            .set(
                "/body/p[1]",
                props! { litchi_ops::Key::wire("text") => current.as_str() },
            )
            .expect("set");
        assert_eq!(edited.to_bytes().unwrap(), file.to_bytes().unwrap());
    }

    #[test]
    fn section_lifecycle_and_capabilities() {
        // Creation and paragraph structure are supported;
        // so is the section lifecycle.
        assert!(create(FileFormat::Pages).is_ok());
        let file = read("pages/basic.pages");
        let added = file
            .add("/", litchi_ops::NewNode::wire("section"))
            .expect("add a section");
        assert_eq!(added.path.to_string(), "/section[2]");
        // A body table copies the document's first one; this
        // document has none.
        let error = file
            .add(
                "/body",
                litchi_ops::NewNode::wire("tbl")
                    .prop(litchi_ops::Key::wire("rows"), 2)
                    .prop(litchi_ops::Key::wire("cols"), 2),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        let capabilities = Capabilities::of(FileFormat::Pages);
        assert!(capabilities.verb(Verb::Get).is_supported());
        assert!(capabilities.verb(Verb::Set).is_supported());
        assert!(capabilities.verb(Verb::Save).is_supported());
        assert!(!matches!(
            capabilities.verb(Verb::Create),
            Support::Unsupported { .. }
        ));
    }

    #[test]
    fn saves_atomically_to_a_path() {
        let directory = tempfile::tempdir().expect("tempdir");
        let path = directory.path().join("copy.pages");
        std::fs::copy(fixture("pages/basic.pages"), &path).expect("copy");
        let file = open(&path).expect("open");
        let edited = file
            .set(
                "/body/p[1]",
                props! { litchi_ops::Key::wire("text") => "Saved through File" },
            )
            .expect("set");
        edited.save().expect("save");
        let reopened = open(&path).expect("reopen");
        assert_eq!(
            text(&reopened, "/body/p[1]").as_deref(),
            Some("Saved through File")
        );
    }
}

#[cfg(feature = "keynote")]
mod keynote {
    use super::*;

    #[test]
    fn reads_slides_and_placeholders() {
        let file = read("keynote/basic.key");
        assert!(matches!(file, File::Keynote(_)));
        assert_eq!(prop(&file, "/", "slideCount").as_deref(), Some("1"));
        assert_eq!(
            text(&file, "/slide[1]/placeholder[title]").as_deref(),
            Some("Litchi native Keynote fixture")
        );
        assert_eq!(
            text(&file, "/slide[1]/placeholder[body]").as_deref(),
            Some("Buffa lazy-view migration verification")
        );
        assert_eq!(prop(&file, "/slide[1]", "hidden").as_deref(), Some("false"));
    }

    #[test]
    fn sets_title_body_and_hidden() {
        let file = read("keynote/basic.key");
        let edited = file
            .set(
                "/slide[1]/placeholder[title]",
                props! { litchi_ops::Key::wire("text") => "New title" },
            )
            .expect("title")
            .set(
                "/slide[1]/placeholder[body]",
                props! { litchi_ops::Key::wire("text") => "New body" },
            )
            .expect("body")
            .set(
                "/slide[1]",
                props! { litchi_ops::Key::wire("hidden") => true },
            )
            .expect("hidden");
        let reopened = reopen(&edited);
        assert_eq!(
            text(&reopened, "/slide[1]/placeholder[title]").as_deref(),
            Some("New title")
        );
        assert_eq!(
            text(&reopened, "/slide[1]/placeholder[body]").as_deref(),
            Some("New body")
        );
        assert_eq!(
            prop(&reopened, "/slide[1]", "hidden").as_deref(),
            Some("true")
        );
    }

    #[test]
    fn refuses_removing_the_last_slide_and_moves_in_place() {
        let file = read("keynote/basic.key");
        let error = file.remove("/slide[1]").unwrap_err();
        assert_eq!(error.code(), Code::InvalidArgument);
        let error = file
            .move_to(
                "/slide[1]",
                Placement::Position(litchi_core::Position::new(0)),
            )
            .map(|_| ());
        assert!(error.is_ok());
    }
}

#[cfg(feature = "numbers")]
mod numbers {
    use super::*;

    #[test]
    fn reads_sheets_tables_and_cells() {
        let file = read("numbers/basic.numbers");
        assert!(matches!(file, File::Numbers(_)));
        assert_eq!(prop(&file, "/sheet[1]", "name").as_deref(), Some("Sheet 1"));
        assert_eq!(
            prop(&file, "/sheet[1]/table[1]", "rowCount").as_deref(),
            Some("22")
        );
        assert_eq!(
            text(&file, "/sheet[1]/table[1]/B2").as_deref(),
            Some("Litchi native Numbers fixture")
        );
        assert_eq!(
            prop(&file, "/sheet[1]/table[1]/B3", "value").as_deref(),
            Some("42")
        );
        assert_eq!(
            prop(&file, "/sheet[1]/table[1]/B3", "type").as_deref(),
            Some("number")
        );
        let cells = file
            .query("cell")
            .expect("query")
            .collect::<Result<Vec<_>, _>>()
            .expect("cells");
        assert_eq!(cells.len(), 2);
        assert_eq!(cells[0].path().to_string(), "/sheet[1]/table[1]/B2");
    }

    #[test]
    fn reads_typed_formula_results_without_losing_expressions() {
        let file = read("numbers/formula-events-native.numbers");
        let cell = "/sheet[1]/table[1]/B4";
        assert_eq!(
            prop(&file, cell, "cachedValue").as_deref(),
            Some("Café北京")
        );
        assert_eq!(prop(&file, cell, "value"), None);
        assert_eq!(file.query("cell[cachedValue=48.5]").unwrap().count(), 1);
        assert_eq!(file.query("cell[value=48.5]").unwrap().count(), 0);
        assert_eq!(text(&file, cell), prop(&file, cell, "formula"));
        assert_eq!(
            prop(&file, "/sheet[1]/table[1]/C4", "cachedValue").as_deref(),
            Some("48.5")
        );
        assert!(file.text().unwrap().contains("=SUM(B2:C2)\n48.5"));
    }

    #[cfg(feature = "markdown")]
    #[test]
    fn markdown_reads_stored_results_and_apple_seconds() {
        use litchi_ops::markdown::ToMarkdown;
        for (fixture, expected) in [
            ("formula-events-native", "Café北京 | 48.5"),
            ("custom-datetime-native", "2024\\-01\\-02 15:04:05"),
            ("duration-native", "1h 23m 45s"),
        ] {
            let file = read(&format!("numbers/{fixture}.numbers"));
            let md = file.to_markdown().unwrap();
            assert_eq!(md, file.workbook().unwrap().to_markdown().unwrap());
            assert!(md.contains(expected), "{md}");
        }
    }

    #[test]
    fn sets_stored_and_empty_cells() {
        let file = read("numbers/basic.numbers");
        let edited = file
            .set(
                "/sheet[1]/table[1]/B3",
                props! { litchi_ops::Key::wire("value") => 7.5 },
            )
            .expect("number");
        let reopened = reopen(&edited);
        assert_eq!(
            prop(&reopened, "/sheet[1]/table[1]/B3", "value").as_deref(),
            Some("7.5")
        );
        let edited = reopened
            .set(
                "/sheet[1]/table[1]/C4",
                props! { litchi_ops::Key::wire("value") => true },
            )
            .expect("empty cell");
        let reopened = reopen(&edited);
        assert_eq!(
            prop(&reopened, "/sheet[1]/table[1]/C4", "type").as_deref(),
            Some("boolean")
        );
        let error = file
            .set(
                "/sheet[1]/table[1]/Z99",
                props! { litchi_ops::Key::wire("value") => 1 },
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::PathNotFound);
    }
}

/// Package directories and iWork open options.
#[cfg(all(feature = "pages", feature = "keynote", feature = "numbers"))]
mod directories {
    use std::collections::BTreeMap;
    use std::path::Path;

    use litchi_ops::OpenOptions;

    use super::*;

    /// The bundle fixtures, with a path whose text each edit replaces.
    const BUNDLES: [(&str, &str, &str, &str); 3] = [
        (
            "directory/pages/basic.pages",
            "pages/basic.pages",
            "/body/p[1]",
            "text",
        ),
        (
            "directory/keynote/basic.key",
            "keynote/basic.key",
            "/slide[1]/placeholder[title]",
            "text",
        ),
        (
            "directory/numbers/basic.numbers",
            "numbers/basic.numbers",
            "/sheet[1]/table[1]/B2",
            "value",
        ),
    ];

    fn copy_tree(from: &Path, to: &Path) {
        std::fs::create_dir_all(to).expect("mkdir");
        for entry in std::fs::read_dir(from).expect("read dir") {
            let entry = entry.expect("entry");
            let target = to.join(entry.file_name());
            if entry.file_type().expect("type").is_dir() {
                copy_tree(&entry.path(), &target);
            } else {
                std::fs::copy(entry.path(), target).expect("copy");
            }
        }
    }

    /// Every file below `root`, by `/`-separated relative name.
    fn files(root: &Path) -> BTreeMap<String, Vec<u8>> {
        fn walk(directory: &Path, prefix: &str, files: &mut BTreeMap<String, Vec<u8>>) {
            for entry in std::fs::read_dir(directory).expect("read dir") {
                let entry = entry.expect("entry");
                let name = entry.file_name().to_string_lossy().into_owned();
                let name = if prefix.is_empty() {
                    name
                } else {
                    format!("{prefix}/{name}")
                };
                if entry.file_type().expect("type").is_dir() {
                    walk(&entry.path(), &name, files);
                } else {
                    files.insert(name, std::fs::read(entry.path()).expect("read"));
                }
            }
        }
        let mut files = BTreeMap::new();
        walk(root, "", &mut files);
        files
    }

    #[test]
    fn every_format_opens_a_package_directory_and_saves_it_back_in_place() {
        for (bundle, single, path, key) in BUNDLES {
            let file = open(fixture(bundle)).expect(bundle);
            assert_eq!(
                file.format(),
                read(single).format(),
                "{bundle}: same format as the single-file fixture"
            );
            assert!(!file.text().expect("text").is_empty(), "{bundle}");

            // A no-op save writes every bundle file back byte for byte.
            let temp = tempfile::tempdir().expect("tempdir");
            let copy = temp.path().join(Path::new(bundle).file_name().unwrap());
            copy_tree(&fixture(bundle), &copy);
            let file = open(&copy).expect("open copy");
            file.save().expect("no-op save");
            assert_eq!(files(&copy), files(&fixture(bundle)), "{bundle}");
            assert_eq!(std::fs::read_dir(temp.path()).unwrap().count(), 1);

            // An edit saves back in place as a directory and reopens.
            let edited = file
                .set(
                    path,
                    props! { litchi_ops::Key::wire(key) => "Saved in place" },
                )
                .expect("set");
            edited.save().expect("save in place");
            assert!(copy.join("Index.zip").is_file(), "{bundle}");
            let reopened = open(&copy).expect("reopen bundle");
            assert_eq!(
                text(&reopened, path).as_deref(),
                Some("Saved in place"),
                "{bundle}"
            );
            assert_eq!(reopened.to_bytes().unwrap(), edited.to_bytes().unwrap());
            // Untouched members keep their bytes.
            let before = files(&fixture(bundle));
            for (name, data) in files(&copy) {
                if name != "Index.zip" && !name.starts_with("preview") {
                    assert_eq!(before.get(&name), Some(&data), "{bundle}: {name}");
                }
            }

            // `save_as` to a file path writes the single-file package.
            let single_path = temp.path().join("single");
            edited.save_as(&single_path).expect("save as");
            assert!(single_path.is_file());
            assert_eq!(
                text(&open(&single_path).expect("reopen file"), path).as_deref(),
                Some("Saved in place")
            );
        }
    }

    #[test]
    fn iwork_open_options_reach_the_leaves_on_every_route() {
        let pages = OpenOptions::new().pages_options(
            litchi_pages::OpenOptions::new().semantic_limits(
                litchi_pages::SemanticLimits::builder()
                    .max_text_bytes(1)
                    .unwrap()
                    .build()
                    .unwrap(),
            ),
        );
        let keynote = OpenOptions::new().keynote_options(
            litchi_keynote::OpenOptions::new().semantic_limits(
                litchi_keynote::SemanticLimits::builder()
                    .max_objects(1)
                    .unwrap()
                    .build()
                    .unwrap(),
            ),
        );
        let numbers = OpenOptions::new().numbers_options(
            litchi_numbers::OpenOptions::new().source_limits(
                litchi_numbers::SourceLimits::builder()
                    .max_input_bytes(1024)
                    .unwrap()
                    .build()
                    .unwrap(),
            ),
        );
        for (options, single, bundle) in [
            (&pages, "pages/basic.pages", "directory/pages/basic.pages"),
            (&keynote, "keynote/basic.key", "directory/keynote/basic.key"),
            (
                &numbers,
                "numbers/basic.numbers",
                "directory/numbers/basic.numbers",
            ),
        ] {
            let bytes = std::fs::read(fixture(single)).unwrap();
            let routes = [
                litchi_ops::open_bytes_with(bytes, options),
                litchi_ops::open_with(fixture(single), options),
                litchi_ops::open_with(fixture(bundle), options),
            ];
            for route in routes {
                assert_eq!(
                    route.map(|file| file.format()).unwrap_err().code(),
                    Code::LimitExceeded,
                    "{single}"
                );
            }
            // The defaults of one format do not constrain another.
            assert!(litchi_ops::open_with(fixture("pages/basic.pages"), &numbers).is_ok());
        }
        // The common input ceiling bounds a converted package directory.
        let capped = OpenOptions::new().max_input_bytes(1024);
        assert_eq!(
            litchi_ops::open_with(fixture("directory/numbers/basic.numbers"), &capped)
                .unwrap_err()
                .code(),
            Code::LimitExceeded
        );
        // Default leaf options keep the single detection pass and its result.
        let defaults = OpenOptions::new()
            .pages_options(litchi_pages::OpenOptions::new())
            .numbers_options(litchi_numbers::OpenOptions::new());
        let file = litchi_ops::open_with(fixture("numbers/basic.numbers"), &defaults).unwrap();
        assert_eq!(
            file.to_bytes().unwrap(),
            read("numbers/basic.numbers").to_bytes().unwrap()
        );
    }
}

/// Keynote and Numbers metadata writes are a typed unsupported
/// capability until their native acceptance gates pass.
#[cfg(all(feature = "keynote", feature = "numbers"))]
mod iwork_metadata_write {
    use super::*;

    #[test]
    fn keynote_and_numbers_refuse_metadata_writes_typed() {
        for path in ["keynote/basic.key", "numbers/basic.numbers"] {
            let file = read(path);
            let before = file.to_bytes().expect("publish");
            let error = file
                .set("/", props! { litchi_ops::Key::wire("title") => "Renamed" })
                .expect_err("metadata write must be refused");
            assert!(
                matches!(
                    error.code(),
                    Code::UnsupportedCapability
                        | Code::UnsupportedElement
                        | Code::UnsupportedProperty
                ),
                "{path}: {:?}",
                error.code()
            );
            assert_eq!(file.to_bytes().expect("publish"), before, "{path}");
        }
    }
}

#[cfg(all(feature = "pages", feature = "markdown"))]
#[test]
fn markdown_reads_visible_paragraphs_and_anchored_tables() {
    use litchi_ops::markdown::ToMarkdown;
    let doc = create(FileFormat::Pages)
        .unwrap()
        .set(
            "/body/p[1]",
            props! { litchi_ops::Key::wire("text") => "A paragraph" },
        )
        .unwrap();
    assert_eq!(doc.to_markdown().unwrap(), "A paragraph\n\n");
    let file = read("pages/body-table-read-native.pages");
    let text = file.text().unwrap();
    assert!(text.contains("Alpha\t12.5\tTRUE\t北京"));
    assert!(text.contains("Total\t5.5"));
    let md = file.to_markdown().unwrap();
    assert!(md.contains("| Alpha | 12.5 | TRUE | 北京 |"), "{md}");
    assert!(md.contains("| Total | 5.5 |"));
    assert!(md.contains("1h 30m"));
    assert!(!md.contains('\u{fffc}'));
    assert_eq!(md, file.document().unwrap().to_markdown().unwrap());
}

#[cfg(all(feature = "keynote", feature = "markdown"))]
#[test]
fn markdown_projects_title_and_body_without_speaker_notes() {
    use litchi_ops::markdown::ToMarkdown;
    let package = litchi_keynote::Builder::new()
        .identity(litchi_keynote::Identity::BLANK)
        .title("Quarterly review")
        .subtitle("Annual figures")
        .notes("For speakers only")
        .build()
        .unwrap();
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    let file = open_bytes(bytes).unwrap();
    let markdown = file.to_markdown().unwrap();
    assert!(markdown.starts_with("# Slide 1 Quarterly review\n\n"));
    assert!(markdown.contains("Annual figures"));
    assert!(!markdown.contains("For speakers only"));
}

#[cfg(all(feature = "keynote", feature = "markdown"))]
#[test]
fn keynote_markdown_reads_shapes_and_table_values_once() {
    use litchi_ops::markdown::ToMarkdown;
    let file = read("keynote/slide-table-read-native.key");
    let md = file.to_markdown().unwrap();
    assert!(md.contains("2026\\-08\\-07"), "{md}");
    assert!(md.contains("Café 北京\t12.5\tTRUE\t13.5"), "{md}");
    assert_eq!(md.matches("migration verification").count(), 1);
    assert_eq!(md, file.presentation().unwrap().to_markdown().unwrap());
}

#[cfg(all(feature = "numbers", feature = "markdown"))]
#[test]
fn numbers_markdown_preserves_merges_and_suppresses_covered_text() {
    use litchi_numbers::table::merge::Region;
    use litchi_ops::markdown::ToMarkdown;
    let source = include_bytes!("../../../test-data/iwork/numbers/table-merges-native.numbers");
    let package = litchi_numbers::Package::from_bytes(source).unwrap();
    let mut edit = package.edit_table_merges(0usize, 0usize).unwrap();
    edit.merge(Region::new(1, 1, 1, 2).unwrap()).unwrap();
    let commit = edit.commit().unwrap();
    let mut data = Vec::new();
    commit.package().write_to(&mut data).unwrap();
    let file = open_bytes(data).unwrap();
    let md = file.to_markdown().unwrap();
    assert!(md.contains("colspan=\"2\">42.5</td>"), "{md}");
    assert!(md.contains("rowspan=\"2\""), "{md}");
    assert_eq!(md.matches("Text Café").count(), 2, "{md}");
    assert_eq!(file.workbook().unwrap().to_markdown().unwrap(), md);
}

#[cfg(all(feature = "pages", feature = "markdown"))]
#[test]
fn pages_markdown_respects_merged_headers_and_keeps_later_tables() {
    use litchi_ops::markdown::ToMarkdown;
    use litchi_pages::table::merge::Region;
    let source = include_bytes!("../../../test-data/iwork/pages/body-table-merges-native.pages");
    let package = litchi_pages::Package::from_bytes(source).unwrap();
    let mut edit = package.edit_body_table_merges("Table 1").unwrap();
    edit.merge(Region::new(0, 0, 1, 2).unwrap()).unwrap();
    let commit = edit.commit().unwrap();
    let file = open_bytes(commit.package().to_bytes().unwrap()).unwrap();
    let md = file.to_markdown().unwrap();
    assert!(md.contains("colspan=\"2\">Label</th>"), "{md}");
    assert!(!md.contains(">Value</th>"), "{md}");
    assert!(md.contains("1h 30m"));
}
