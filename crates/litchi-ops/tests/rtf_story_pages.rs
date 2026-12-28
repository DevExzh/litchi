//! Which pages show the headers and footers of RTF documents, and what an
//! edit or a dump does with the ones that share a page.
#![cfg(feature = "rtf")]
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchMode, Code, File, batch, create, open_bytes};

const BODY: &str = r"\pard One\par\page Two\par\page Three\par}";

fn open(source: &str) -> File {
    open_bytes(source.as_bytes().to_vec()).unwrap()
}

fn document(settings: &str, section: &str) -> File {
    open(&format!(
        r"{{\rtf1\ansi\deff0{{\fonttbl{{\f0 Arial;}}}}{settings}{section}{BODY}"
    ))
}

fn source(file: &File) -> String {
    String::from_utf8(file.to_bytes().unwrap()).unwrap()
}

fn commands(json: &str) -> Vec<litchi_ops::BatchItem<'_>> {
    batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap()
}

fn run(file: &File, json: &str) -> File {
    let result = file.batch(&commands(json), BatchMode::Atomic).unwrap();
    let undone = result.patch().inverse().apply(result.file()).unwrap();
    assert_eq!(source(&undone), source(file));
    open(&source(result.file()))
}

fn error(file: &File, json: &str) -> litchi_ops::Error {
    file.batch(&commands(json), BatchMode::Atomic).unwrap_err()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    let view = node.view();
    let mut format = view.format().unwrap();
    format.find(|p| p.key() == key).map(|p| p.to_string())
}

fn text(file: &File, path: &str) -> String {
    let node = file.get(path).unwrap();
    node.view().text().unwrap().unwrap_or_default().into_owned()
}

/// The replayed dump and its number of warnings.
fn replay(file: &File) -> (File, usize) {
    let dump = file.dump().unwrap();
    let blank = create(litchi_core::FileFormat::Rtf).unwrap();
    let result = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    (open(&source(result.file())), dump.warnings().len())
}

#[test]
fn a_default_and_an_odd_header_take_the_same_place() {
    for (native, other) in [("headerr", "default"), ("header", "odd")] {
        let file = document("", &format!(r"\sectd{{\{native} Held\par}}"));
        for json in [
            format!(
                r#"[{{"command":"add","parent":"/","type":"header","props":{{"type":"{other}","text":"New"}}}}]"#
            ),
            format!(
                r#"[{{"command":"add","parent":"/","type":"header","props":{{"type":"first","text":"New"}}}},
                {{"command":"set","path":"/header[2]","props":{{"type":"{other}"}}}}]"#
            ),
        ] {
            let error = error(&file, &json);
            assert_eq!(error.code(), Code::DuplicateName);
            assert!(error.to_string().contains("/header[1]"), "{error}");
        }
        // The held one itself can change its type, and leaves its place free.
        let changed = run(
            &file,
            &format!(
                r#"[{{"command":"set","path":"/header[1]","props":{{"type":"{other}","text":"New"}}}}]"#
            ),
        );
        assert_eq!(prop(&changed, "/header[1]", "type").as_deref(), Some(other));
        assert_eq!(text(&changed, "/header[1]"), "New");
        let replaced = run(
            &file,
            &format!(
                r#"[{{"command":"remove","path":"/header[1]"}},
                {{"command":"add","parent":"/","type":"header","props":{{"type":"{other}","text":"New"}}}}]"#
            ),
        );
        assert_eq!(text(&replaced, "/header[1]"), "New");
        assert!(replaced.get("/header[2]").is_err());
    }
}

#[test]
fn a_dump_leaves_out_headers_that_no_page_shows() {
    let file = document(
        "",
        r"\sectd{\headerl Even\par}{\headerr Odd\par}{\headerf First\par}{\footerf F\par}",
    );
    let (copy, warnings) = replay(&file);
    let written = source(&copy);
    assert!(!written.contains(r"\titlepg") && !written.contains(r"\facingp"));
    assert_eq!(text(&copy, "/header[1]"), "Odd");
    assert!(copy.get("/header[2]").is_err() && copy.get("/footer[1]").is_err());
    assert_eq!(warnings, 1);

    let shown = document(
        r"\facingp",
        r"\sectd\titlepg{\headerl Even\par}{\headerr Odd\par}{\headerf First\par}",
    );
    let (copy, warnings) = replay(&shown);
    let written = source(&copy);
    assert!(written.contains(r"\titlepg") && written.contains(r"\facingp"));
    assert_eq!(text(&copy, "/header[3]"), "First");
    assert_eq!(warnings, 0);
}

#[test]
fn a_dump_keeps_first_pages_without_a_header() {
    let file = document("", r"\sectd\titlepg{\header Rest\par}{\footer Foot\par}");
    let (copy, warnings) = replay(&file);
    assert_eq!(warnings, 0);
    assert!(source(&copy).contains(r"\titlepg"));
    let kinds: Vec<_> = (1..=2)
        .map(|i| {
            let path = format!("/header[{i}]");
            (prop(&copy, &path, "type").unwrap(), text(&copy, &path))
        })
        .collect();
    assert!(kinds.contains(&("first".into(), String::new())));
    assert!(kinds.contains(&("default".into(), "Rest".into())));
    // A second dump says the same.
    let (again, _) = replay(&copy);
    assert_eq!(source(&again), source(&copy));
}

#[test]
fn headers_without_section_controls_are_removed() {
    let file = document("", r"{\header Only\par}");
    let removed = run(&file, r#"[{"command":"remove","path":"/header[1]"}]"#);
    assert!(removed.get("/header[1]").is_err());
    assert!(!source(&removed).contains(r"\header"));
}

#[test]
fn headers_with_tables_are_removed() {
    let table = r"\trowd\cellx3000\intbl A\cell\row\pard After\par";
    let file = document(
        "",
        &format!(r"\sectd{{\header {table}}}{{\footer Keep\par}}"),
    );
    let removed = run(&file, r#"[{"command":"remove","path":"/header[1]"}]"#);
    assert!(removed.get("/header[1]").is_err());
    assert_eq!(text(&removed, "/footer[1]"), "Keep");
}

#[test]
fn a_first_header_works_where_the_section_settings_start_again() {
    let file = open(
        r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}\sectd{\header All\par}\pard One \sectd more\par\page Two\par}",
    );
    let added = run(
        &file,
        r#"[{"command":"add","parent":"/","type":"header","props":{"type":"first","text":"First"}}]"#,
    );
    assert_eq!(source(&added).matches(r"\titlepg").count(), 2);
    assert_eq!(text(&added, "/body"), text(&file, "/body"));
}

const STYLED: &str = r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\stylesheet{\s0 Normal;}{\s15 header;}}\sectd{\header \pard\plain \s15\b Styled\par}\pard\plain One\par}";

#[test]
fn styled_headers_accept_direct_formatting() {
    let file = open(STYLED);
    let changed = run(
        &file,
        r#"[{"command":"set","path":"/header[1]","props":{"bold":"false"}}]"#,
    );
    assert_eq!(
        prop(&changed, "/header[1]", "bold").as_deref(),
        Some("false")
    );
    assert_eq!(text(&changed, "/header[1]"), "Styled");
}

#[test]
fn warning_mode_applies_the_rest_to_styled_headers() {
    let file = open(STYLED);
    let options = Options::new()
        .mode(BatchMode::Atomic)
        .unsupported(Unsupported::Warn);
    let result = file
        .batch_with(
            &commands(
                r#"[{"command":"set","path":"/header[1]","props":{"bold":"false","align":"center"}}]"#,
            ),
            &options,
        )
        .unwrap();
    let written = open(&source(result.file()));
    assert_eq!(
        prop(&written, "/header[1]", "align").as_deref(),
        Some("center")
    );
    assert_eq!(text(&written, "/header[1]"), "Styled");
}

#[test]
fn a_header_that_would_land_in_another_section_is_refused_with_the_reason() {
    let file = open(r"{\rtf1\ansi\pard One\sect\sectd\sbkeven\pard Two\par}");
    let error = error(
        &file,
        r#"[{"command":"add","parent":"/","type":"header","props":{"type":"first","text":"New"}}]"#,
    );
    let source = std::error::Error::source(&error).unwrap().to_string();
    assert!(source.contains("no settings of its own"), "{source}");
}

#[test]
fn shallow_story_paragraphs_leave_run_counts_lazy() {
    let file =
        open_bytes(br"{\rtf1\ansi{\footer\pard some {\b formatted} words\par}Body}".as_slice())
            .unwrap();
    let p = file.get("/footer[1]/p[1]").unwrap();
    assert_eq!(p.view().child_count().unwrap(), None);
    assert_eq!(p.children().count(), 3);
}
