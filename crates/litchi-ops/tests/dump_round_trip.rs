//! `File::dump` round trips: a dump replayed with `batch` onto
//! a created document of the same format rebuilds the readable tree.
//!
//! For each file: `dump` it, replay the dump atomically onto
//! `create(format)`, and require
//! - the same text view (`view text`), and
//! - the same dump of the replayed document (the dump is a fixed point, so
//!   every element and property the dump carries survived the replay).

use std::path::{Path, PathBuf};

use litchi_core::FileFormat;
use litchi_ops::view::Mode;
use litchi_ops::{BatchMode, File};

fn data(relative: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(relative)
}

/// What a round trip found.
#[derive(Debug)]
#[allow(dead_code, reason = "printed by the survey")]
enum Outcome {
    Exact {
        items: usize,
        warnings: usize,
    },
    /// The text differs because the dump skipped (and reported) content.
    Lossy(usize),
    Replay(String),
    Text,
    Dump(String),
    Dumped(String),
}

fn round_trip(file: &File) -> Outcome {
    let format = file.format().unwrap();
    let dump = match file.dump() {
        Ok(dump) => dump,
        Err(error) => return Outcome::Dumped(format!("{:?}: {}", error.code(), error.message())),
    };
    let replay = match replay(format, dump.items()) {
        Ok(file) => file,
        Err(message) => return Outcome::Replay(message),
    };
    let formulas = formula_cells(dump.items());
    if masked(&replay.view(Mode::Text).unwrap(), &formulas)
        != masked(&file.view(Mode::Text).unwrap(), &formulas)
    {
        return if dump.warnings().is_empty() {
            Outcome::Text
        } else {
            Outcome::Lossy(dump.warnings().len())
        };
    }
    let again = replay.dump().unwrap();
    if again.items() != dump.items() {
        let first = dump
            .items()
            .iter()
            .zip(again.items())
            .position(|(left, right)| left != right)
            .unwrap_or(dump.items().len().min(again.items().len()));
        let show = |items: &[litchi_ops::BatchItem<'static>]| {
            items
                .get(first)
                .map(|item| serde_json::to_string(item).unwrap())
                .unwrap_or_default()
        };
        return Outcome::Dump(format!("{} vs {}", show(dump.items()), show(again.items())));
    }
    Outcome::Exact {
        items: dump.items().len(),
        warnings: dump.warnings().len(),
    }
}

/// The `(sheet index, cell)` pairs whose formula the dump writes. A replayed
/// formula has no cached value (the write verbs never invent one), so the
/// text view shows those cells empty.
fn formula_cells(items: &[litchi_ops::BatchItem<'static>]) -> Vec<(String, String)> {
    items
        .iter()
        .filter(|item| {
            item.props
                .as_ref()
                .is_some_and(|props| props.get(litchi_ops::Key::wire("formula")).is_some())
        })
        .filter_map(|item| {
            let path = item.path.as_deref()?;
            let (sheet, cell) = path.trim_start_matches('/').split_once('/')?;
            Some((sheet.to_owned(), cell.to_owned()))
        })
        .collect()
}

/// A workbook text view without the formula cells, and
/// without the lines of row records that hold no cell (they carry nothing
/// the node view reads, so the dump has nothing to rebuild).
fn masked(text: &str, formulas: &[(String, String)]) -> String {
    text.lines()
        .map(|line| {
            let Some(rest) = line.strip_prefix("[/") else {
                return line.to_owned();
            };
            let Some((path, cells)) = rest.split_once("] ") else {
                return line.to_owned();
            };
            let sheet = path.split('/').next().unwrap_or_default();
            let cells: Vec<&str> = cells
                .split('\t')
                .filter(|cell| {
                    let name = cell.split_once('=').map_or(*cell, |(name, _)| name);
                    !formulas.iter().any(|(s, c)| s == sheet && c == name)
                })
                .collect();
            format!("[/{path}] {}", cells.join("\t"))
        })
        .filter(|line| {
            !(line.starts_with("[/sheet[")
                && line.contains("/row[")
                && line.trim_end().ends_with(']'))
        })
        .collect::<Vec<_>>()
        .join("\n")
}

/// Replay `items` onto a created document, in atomic chunks so a large
/// document stays within the default transaction snapshot budget.
fn replay(format: FileFormat, items: &[litchi_ops::BatchItem<'static>]) -> Result<File, String> {
    let mut file = litchi_ops::create(format).unwrap();
    for chunk in items.chunks(64) {
        file = match file.batch(chunk, BatchMode::Atomic) {
            Ok(commit) => commit.file().clone(),
            Err(error) => {
                let item = error
                    .item()
                    .and_then(|index| chunk.get(index))
                    .map(|item| serde_json::to_string(item).unwrap())
                    .unwrap_or_default();
                return Err(format!("{:?}: {} {item}", error.code(), error.message()));
            },
        };
    }
    Ok(file)
}

fn exact(relative: &str) {
    let file = litchi_ops::open(data(relative)).unwrap();
    match round_trip(&file) {
        Outcome::Exact { items, .. } => assert!(items > 1, "{relative}: an empty dump"),
        other => panic!("{relative}: {other:?}"),
    }
}

/// Representative corpus files per format, each an exact round trip.
#[test]
fn corpus_round_trips() {
    for file in [
        "ooxml/docx/table_footnotes.docx",
        "ooxml/docx/Hyperlink.docx",
        "ooxml/docx/table-alignment.docx",
        "ooxml/docx/headerFooter.docx",
        "ooxml/xlsx/SimpleStrict.xlsx",
        "ooxml/xlsx/InlineStrings.xlsx",
        "ooxml/xlsx/Formatting.xlsx",
        "ooxml/xlsb/Simple.xlsb",
        "ooxml/xlsb/date.xlsb",
        "odf/ods/grid-padding-package.ods",
        "rtf/background.rtf",
        "rtf/cjklist12.rtf",
        "ole/xls/DateFormats.xls",
    ] {
        exact(file);
    }
}

/// A new RTF document has no font or colour table entries, so a dump leaves
/// those choices out and says so once per property.
#[test]
fn rtf_dump_leaves_out_font_and_colour_choices() {
    let source = br"{\rtf1{\fonttbl{\f0 Arial;}{\f1 Georgia;}}{\colortbl;\red255\green0\blue0;}\pard{\f1\cf1\b one}{\f1\cf1 two}\par}";
    let file = litchi_ops::open_bytes(source.to_vec()).unwrap();
    let dump = file.dump().unwrap();
    for key in ["font", "color"] {
        let reported = dump
            .warnings()
            .iter()
            .filter(|warning| warning.property_wire() == Some(key))
            .count();
        assert_eq!(reported, 1, "{key}");
        assert!(dump.items().iter().all(|item| {
            item.props
                .as_ref()
                .is_none_or(|props| props.get(litchi_ops::Key::wire(key)).is_none())
        }));
    }
    let replayed = replay(FileFormat::Rtf, dump.items()).unwrap();
    assert_eq!(
        replayed.view(Mode::Text).unwrap(),
        file.view(Mode::Text).unwrap()
    );
}

/// A deck the unified verbs built: slides by layout, placeholders, shapes
/// and notes round-trip exactly.
#[test]
fn built_presentation_round_trips() {
    use litchi_ops::BatchItem;
    let mut items = Vec::new();
    for (slide, layout) in [(1, "Title Slide"), (2, "Title Only"), (3, "Blank")] {
        let mut add = BatchItem::new("add");
        add.parent = Some("/".into());
        add.kind = Some("slide".into());
        add.props = Some(litchi_ops::Props::new().with(litchi_ops::Key::wire("layout"), layout));
        items.push(add);
        if slide < 3 {
            let mut title = BatchItem::new("set");
            title.path = Some(format!("/slide[{slide}]/shape[1]").into());
            title.props = Some(
                litchi_ops::Props::new()
                    .with(litchi_ops::Key::wire("text"), format!("Title {slide}")),
            );
            items.push(title);
        }
        let mut shape = BatchItem::new("add");
        shape.parent = Some(format!("/slide[{slide}]").into());
        shape.kind = Some("shape".into());
        shape.props = Some(
            litchi_ops::Props::new()
                .with(litchi_ops::Key::wire("x"), "2cm")
                .with(litchi_ops::Key::wire("y"), "6cm")
                .with(litchi_ops::Key::wire("width"), "12cm")
                .with(litchi_ops::Key::wire("height"), "4cm")
                .with(litchi_ops::Key::wire("text"), format!("Body {slide}"))
                .with(litchi_ops::Key::wire("bold"), true),
        );
        items.push(shape);
    }
    let deck = litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .batch(&items, BatchMode::Atomic)
        .unwrap()
        .into_file();
    match round_trip(&deck) {
        Outcome::Exact { items, warnings } => {
            assert!(items > 6);
            assert_eq!(warnings, 0);
        },
        other => panic!("{other:?}"),
    }
}

/// A workbook built through the unified verbs: several sheets, typed
/// values, a formula and cell formatting.
#[test]
fn built_workbooks_round_trip() {
    use litchi_ops::props;
    for format in [
        FileFormat::Xlsx,
        FileFormat::Xlsb,
        FileFormat::Ods,
        FileFormat::Xls,
    ] {
        let file = litchi_ops::create(format).unwrap();
        let file = file
            .add(
                "/",
                litchi_ops::NewNode::wire("sheet")
                    .with_props(props! { litchi_ops::Key::wire("name") => "Data" })
                    .unwrap(),
            )
            .unwrap()
            .file;
        let file = file
            .set(
                "/sheet[1]/A1",
                props! { litchi_ops::Key::wire("value") => "name" },
            )
            .unwrap();
        let file = file
            .set(
                "/sheet[1]/B2",
                props! { litchi_ops::Key::wire("value") => 42 },
            )
            .unwrap();
        let file = file
            .set(
                "/sheet[2]/C3",
                props! { litchi_ops::Key::wire("value") => true },
            )
            .unwrap();
        match round_trip(&file) {
            Outcome::Exact { items, .. } => assert!(items >= 5, "{format:?}"),
            other => panic!("{format:?}: {other:?}"),
        }
    }
}

/// A cell's formatted `display` is derived from its value and number format,
/// so a workbook dump never writes it back (on XLSX that write would set a
/// hyperlink's display text instead).
#[test]
fn workbook_dumps_leave_out_the_formatted_display() {
    use litchi_ops::props;
    for format in [
        FileFormat::Xlsx,
        FileFormat::Xlsb,
        FileFormat::Ods,
        FileFormat::Xls,
    ] {
        let file = litchi_ops::create(format)
            .unwrap()
            .set(
                "/sheet[1]/A1",
                props! { litchi_ops::Key::wire("value") => 1.5 },
            )
            .unwrap();
        let file = if matches!(format, FileFormat::Xlsx | FileFormat::Xls) {
            file.set(
                "/sheet[1]/A1",
                props! { litchi_ops::Key::wire("numberformat") => "0.00" },
            )
            .unwrap()
        } else {
            file
        };
        let dump = file.dump().unwrap();
        assert!(
            dump.items().iter().all(|item| item
                .props
                .as_ref()
                .is_none_or(|props| props.get(litchi_ops::Key::wire("display")).is_none())),
            "{format:?}: the dump writes a derived display"
        );
        match round_trip(&file) {
            Outcome::Exact { .. } => {},
            other => panic!("{format:?}: {other:?}"),
        }
    }
}

/// Formats without a dump plan refuse with a typed error naming the format.
#[test]
fn unplanned_formats_refuse() {
    for format in [FileFormat::Odp, FileFormat::Ppt, FileFormat::Odg] {
        let error = litchi_ops::create(format).unwrap().dump().unwrap_err();
        assert_eq!(
            error.code(),
            litchi_ops::Code::UnsupportedCapability,
            "{format:?}"
        );
        assert_eq!(error.format(), Some(format));
    }
}

/// Every supported format round-trips content built through the unified
/// verbs.
#[test]
fn built_documents_round_trip() {
    use litchi_ops::{NewNode, props};
    for format in [
        FileFormat::Docx,
        FileFormat::Odt,
        FileFormat::Rtf,
        FileFormat::Doc,
    ] {
        let file = litchi_ops::create(format).unwrap();
        let file = if format == FileFormat::Doc {
            // DOC adds a paragraph with its text, after the empty one its
            // created body already holds.
            let paragraph = NewNode::wire("paragraph")
                .with_props(props! { litchi_ops::Key::wire("text") => "Hello" });
            file.add("/body", paragraph.unwrap()).unwrap().file
        } else {
            let file = file.add("/body", NewNode::wire("paragraph")).unwrap().file;
            let run = NewNode::wire("run")
                .with_props(props! { litchi_ops::Key::wire("text") => "Hello" });
            file.add("/body/p[1]", run.unwrap()).unwrap().file
        };
        match round_trip(&file) {
            Outcome::Exact { items, .. } => assert!(items >= 2, "{format:?}"),
            other => panic!("{format:?}: {other:?}"),
        }
    }
}

/// A corpus survey: `cargo test --test dump_round_trip survey -- --ignored --nocapture`.
#[test]
#[ignore = "survey; prints outcomes over the corpus"]
fn survey() {
    let filter = std::env::var("DUMP_SURVEY").unwrap_or_else(|_| "docx,xlsx,pptx".to_owned());
    let mut files: Vec<PathBuf> = Vec::new();
    collect(&data(""), &mut files);
    files.sort();
    let mut totals = std::collections::BTreeMap::<String, [usize; 7]>::new();
    for path in files {
        let extension = path
            .extension()
            .and_then(|extension| extension.to_str())
            .unwrap_or_default()
            .to_ascii_lowercase();
        if !filter.split(',').any(|wanted| wanted == extension) {
            continue;
        }
        if std::fs::metadata(&path)
            .map(|meta| meta.len())
            .unwrap_or(u64::MAX)
            > 512 << 10
        {
            continue;
        }
        let Ok(file) = litchi_ops::open(&path) else {
            continue;
        };
        if file.format().is_none() || matches!(file, File::Locked(_) | File::Signed(_)) {
            continue;
        }
        let outcome = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| round_trip(&file)));
        let entry = totals.entry(extension).or_default();
        let slot = match &outcome {
            Ok(Outcome::Exact { .. }) => 0,
            Ok(Outcome::Replay(_)) => 1,
            Ok(Outcome::Text) => 2,
            Ok(Outcome::Dump(_)) => 3,
            Ok(Outcome::Dumped(_)) => 4,
            Ok(Outcome::Lossy(_)) => 6,
            Err(_) => 5,
        };
        entry[slot] += 1;
        match outcome {
            Ok(Outcome::Exact { .. } | Outcome::Lossy(_)) => {},
            Ok(other) => println!("{}: {other:?}", path.display()),
            Err(_) => println!("{}: PANIC", path.display()),
        }
    }
    for (extension, counts) in totals {
        println!(
            "{extension}: exact {} lossy {} replay {} text {} dump {} dumped {} panic {}",
            counts[0], counts[6], counts[1], counts[2], counts[3], counts[4], counts[5]
        );
    }
}

fn collect(directory: &Path, files: &mut Vec<PathBuf>) {
    let Ok(entries) = std::fs::read_dir(directory) else {
        return;
    };
    for entry in entries.flatten() {
        let path = entry.path();
        if path.is_dir() {
            collect(&path, files);
        } else {
            files.push(path);
        }
    }
}

#[cfg(feature = "xlsx")]
#[test]
fn xlsx_dump_replays_hyperlinks_without_stored_cells() {
    use litchi_ops::{Key, NewNode};
    let file = litchi_ops::create(FileFormat::Xlsx).unwrap();
    let link = NewNode::wire("hyperlink")
        .prop(Key::wire("ref"), "B2:D3")
        .prop(Key::wire("url"), "https://example.org/report")
        .prop(Key::wire("tooltip"), "Report");
    let file = file.add("/sheet[1]", link).unwrap().file;
    let dump = file.dump().unwrap();
    let rebuilt = replay(FileFormat::Xlsx, dump.items()).unwrap();
    let link = rebuilt.get("/sheet[1]/hyperlink[1]").unwrap();
    let props: Vec<_> = link
        .view()
        .format()
        .unwrap()
        .map(|p| (p.key(), p.to_string()))
        .collect();
    assert!(props.contains(&("ref", "B2:D3".into())));
    assert!(props.contains(&("url", "https://example.org/report".into())));
    assert!(props.contains(&("tooltip", "Report".into())));
    assert_eq!(rebuilt.dump().unwrap().items(), dump.items());
}

#[test]
#[cfg(feature = "odt")]
fn odt_dump_removes_unavailable_table_styles_and_reports_layout_once() {
    for relative in [
        "odf/corpus/writer-table.odt",
        "odf/odt/table-cell-column-span.odt",
        "odfpy/tests/examples/simpletable.odt",
    ] {
        let file = litchi_ops::open(data(relative)).unwrap();
        let dump = file.dump().unwrap();
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.property_wire() == Some("style")),
            "{relative}"
        );
        replay(FileFormat::Odt, dump.items()).unwrap_or_else(|error| panic!("{relative} {error}"));
    }
    let file = litchi_ops::open(data("odf/corpus/writer-table.odt")).unwrap();
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("row or cell formatting"))
            .count(),
        1
    );
}
