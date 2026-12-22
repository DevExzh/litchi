#![cfg(feature = "rtf")]

//! Unified RTF tables, header/footer, note and comment stories,
//! hyperlinks, pictures, styles and lists.

use litchi_core::selector::{Path, Scope};
use litchi_ops::capabilities::Verb;
use litchi_ops::query::Query;
use litchi_ops::{BatchItem, BatchMode, Code, ElementKind, File, Props, open_bytes, props};

const PNG: &str = "89504e470d0a1a0a0000000d49484452";

fn input() -> String {
    format!(
        r#"{{\rtf1\ansi{{\fonttbl{{\f0 Arial;}}}}{{\stylesheet{{\s0 Normal;}}{{\s1\sbasedon0\snext0 heading 1;}}{{\*\cs10 Emph;}}}}{{\*\listtable{{\list\listtemplateid1{{\listlevel\levelnfc0\levelstartat3{{\leveltext\'02\'00.;}}{{\levelnumbers\'01;}}}}{{\listlevel\levelnfc23\levelstartat1{{\leveltext\'01\u8226 ?;}}{{\levelnumbers;}}}}\listid7}}}}{{\*\listoverridetable{{\listoverride\listid7\listoverridecount0\ls1}}}}
{{\header \pard Running head\par}}
{{\footer \pard Page foot\par Second foot\par}}
\pard\s1 Title\par
\pard\ls1\ilvl0 Item {{\cs10 emph}}{{\field{{\*\fldinst HYPERLINK "https://example.com/x" \\o "Tip"}}{{\fldrslt site}}}} end{{\super\chftn{{\footnote\pard\plain\chftn Foot one}}}}\par
\pard Pic{{\pict\pngblip\picw20\pich10\picwgoal1440\pichgoal720 {PNG}}}tail{{\super\chftn{{\footnote\ftnalt\pard\plain\chftn End one}}}}{{\*\atnid AM}}{{\*\atnauthor Ada}}\chatn{{\*\annotation Remark}}\par
\trowd\trhdr\trleft0\cellx1440\clvertalc\cellx4320\pard\intbl A1\cell {{\b B1}}\cell\row
\trowd\trleft0\cellx1440\cellx4320\pard\intbl A2\cell\cell\row
\pard Last\par
}}"#
    )
}

/// A mutation query scoped to the document root.
fn scoped(selector: &str) -> Query<'_> {
    Query::parse(selector)
        .unwrap()
        .with_scope(Scope::Path(Box::new(Path::parse("/").unwrap())))
}

fn file() -> File {
    open_bytes(input().into_bytes()).unwrap()
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap_or_default()
        .into_owned()
}

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.to_string())
}

fn paths(file: &File, selector: &str) -> Vec<String> {
    file.query(selector)
        .unwrap()
        .map(|node| node.unwrap().path().to_string())
        .collect()
}

#[test]
fn tables_rows_and_cells_read_through_paths_and_queries() {
    let file = file();
    assert_eq!(property(&file, "/body/tbl[1]", "rows").unwrap(), "2");
    assert_eq!(property(&file, "/body/tbl[1]", "cols").unwrap(), "2");
    assert_eq!(
        property(&file, "/body/tbl[1]/tr[1]", "header").unwrap(),
        "true"
    );
    assert_eq!(text(&file, "/body/tbl[1]/tr[1]/tc[1]"), "A1");
    assert_eq!(text(&file, "/body/tbl[1]/tr[1]/tc[2]"), "B1");
    assert_eq!(text(&file, "/body/tbl[1]/tr[2]/tc[2]"), "");
    assert_eq!(
        property(&file, "/body/tbl[1]/tr[1]/tc[1]", "width").unwrap(),
        "72pt"
    );
    assert_eq!(
        property(&file, "/body/tbl[1]/tr[1]/tc[2]", "valign").unwrap(),
        "center"
    );
    assert_eq!(paths(&file, "tbl").len(), 1);
    assert_eq!(paths(&file, "tc[text=A2]"), ["/body/tbl[1]/tr[2]/tc[1]"]);
    // Body children list paragraphs before tables.
    let body = file.get("/body").unwrap();
    assert_eq!(body.children().count(), 5);
    assert_eq!(
        file.get("/body/tbl[2]").unwrap_err().code(),
        Code::PathNotFound
    );
}

#[test]
fn header_footer_note_and_comment_stories_read() {
    let file = file();
    assert_eq!(text(&file, "/header[1]"), "Running head");
    assert_eq!(property(&file, "/header[1]", "type").unwrap(), "default");
    assert_eq!(text(&file, "/header[@type=default]"), "Running head");
    assert_eq!(text(&file, "/footer[1]"), "Page foot\nSecond foot");
    assert_eq!(text(&file, "/footer[1]/p[2]"), "Second foot");
    assert_eq!(file.get("/footer[1]").unwrap().children().count(), 2);
    assert_eq!(text(&file, "/footnote[1]"), "Foot one");
    assert_eq!(property(&file, "/footnote[1]", "number").unwrap(), "1");
    assert_eq!(text(&file, "/endnote[1]"), "End one");
    assert_eq!(
        file.get("/footnote[2]").unwrap_err().code(),
        Code::PathNotFound
    );
    assert_eq!(text(&file, "/comments/comment[1]"), "Remark");
    assert_eq!(
        property(&file, "/comments/comment[1]", "author").unwrap(),
        "Ada"
    );
    assert_eq!(paths(&file, "footnote"), ["/footnote[1]"]);
    assert_eq!(paths(&file, "comment"), ["/comments/comment[1]"]);
    // Story paragraphs stay out of the main-story paragraph axis.
    assert_eq!(paths(&file, "p").len(), 4);
}

#[test]
fn hyperlinks_and_pictures_anchor_in_their_paragraph() {
    let file = file();
    assert_eq!(text(&file, "/body/p[2]/hyperlink[1]"), "site");
    assert_eq!(
        property(&file, "/body/p[2]/hyperlink[1]", "url").unwrap(),
        "https://example.com/x"
    );
    assert_eq!(
        property(&file, "/body/p[2]/hyperlink[1]", "tooltip").unwrap(),
        "Tip"
    );
    assert_eq!(paths(&file, "hyperlink"), ["/body/p[2]/hyperlink[1]"]);
    assert_eq!(
        property(&file, "/body/p[3]/picture[1]", "type").unwrap(),
        "png"
    );
    assert_eq!(
        property(&file, "/body/p[3]/picture[1]", "width").unwrap(),
        "2.54cm"
    );
    assert_eq!(paths(&file, "picture"), ["/body/p[3]/picture[1]"]);
    assert!(file.find("/body/p[1]/picture[1]").unwrap().is_none());
}

#[test]
fn a_style_path_with_spaces_can_be_used_for_set() {
    let original = file();
    let path = "/styles/heading 1";
    let edited = original
        .set(path, props! {litchi_ops::Key::wire("bold") => true})
        .unwrap();
    let reopened = open_bytes(edited.to_bytes().unwrap()).unwrap();
    assert_eq!(property(&reopened, path, "bold").as_deref(), Some("true"));
    assert_eq!(property(&reopened, "/styles/Normal", "bold"), None);
}

#[test]
fn styles_lists_and_their_references_read() {
    let file = file();
    assert_eq!(property(&file, "/body/p[1]", "style").unwrap(), "heading 1");
    assert_eq!(
        file.get("/body/p[1]")
            .unwrap()
            .view()
            .style()
            .unwrap()
            .unwrap(),
        "heading 1"
    );
    assert_eq!(property(&file, "/body/p[2]", "numId").unwrap(), "1");
    assert_eq!(property(&file, "/body/p[2]", "numLevel").unwrap(), "0");
    assert_eq!(
        property(&file, "/body/p[2]/r[2]", "rStyle").unwrap(),
        "Emph"
    );
    assert_eq!(
        property(&file, "/styles/heading 1", "type").unwrap(),
        "paragraph"
    );
    assert_eq!(
        property(&file, "/styles/heading 1", "basedOn").unwrap(),
        "Normal"
    );
    assert_eq!(
        property(&file, "/styles/Emph", "type").unwrap(),
        "character"
    );
    assert_eq!(file.get("/styles").unwrap().children().count(), 3);
    assert_eq!(
        property(&file, "/numbering/abstractNum[1]", "id").unwrap(),
        "7"
    );
    assert_eq!(
        property(&file, "/numbering/abstractNum[1]/level[1]", "start").unwrap(),
        "3"
    );
    assert_eq!(
        property(&file, "/numbering/abstractNum[1]/level[2]", "numFmt").unwrap(),
        "bullet"
    );
    assert_eq!(
        property(&file, "/numbering/abstractNum[1]/level[2]", "ilvl").unwrap(),
        "1"
    );
    assert_eq!(
        file.get("/numbering/abstractNum[1]/level[2]")
            .unwrap()
            .path()
            .to_string(),
        "/numbering/abstractNum[1]/level[2]"
    );
    assert_eq!(
        property(&file, "/numbering/num[1]", "abstractNumId").unwrap(),
        "7"
    );
    assert_eq!(property(&file, "/numbering/num[1]", "id").unwrap(), "1");
}

#[test]
fn destination_text_sets_splice_the_source_exactly() {
    let source = file();
    let input = input();
    let cases: [(&str, &str, &str); 6] = [
        ("/body/tbl[1]/tr[1]/tc[1]", "Cell", "A1\\cell"),
        ("/body/tbl[1]/tr[1]/tc[2]", "Bold cell", "B1}\\cell"),
        ("/header[1]", "New head", "Running head\\par"),
        ("/footer[1]/p[2]", "Other foot", "Second foot\\par"),
        ("/footnote[1]", "Changed note", "Foot one}"),
        ("/comments/comment[1]", "New remark", "Remark}"),
    ];
    for (path, value, fragment) in cases {
        let changed = source
            .set(path, props! {litchi_ops::Key::wire("text") => value})
            .unwrap();
        assert_eq!(text(&changed, path), value, "{path}");
        let old = fragment.split(['\\', '}']).next().unwrap();
        let expected = input.replacen(fragment, &fragment.replacen(old, value, 1), 1);
        assert_eq!(
            String::from_utf8(changed.to_bytes().unwrap()).unwrap(),
            expected,
            "{path}"
        );
        assert_eq!(source.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn empty_cells_and_unicode_round_trip_through_save() {
    let source = file();
    let changed = source
        .set(
            "/body/tbl[1]/tr[2]/tc[2]",
            props! {litchi_ops::Key::wire("text") => "Zoë {x}"},
        )
        .unwrap();
    let reopened = open_bytes(changed.to_bytes().unwrap()).unwrap();
    assert_eq!(text(&reopened, "/body/tbl[1]/tr[2]/tc[2]"), "Zoë {x}");
    assert_eq!(text(&reopened, "/body/tbl[1]/tr[2]/tc[1]"), "A2");
    assert_eq!(text(&reopened, "/body/p[4]"), "Last");
}

#[test]
fn query_fanout_publishes_one_native_transaction() {
    let source = file();
    let commit = source
        .edit(|edit| edit.set(scoped("tc"), props! {litchi_ops::Key::wire("text") => "x"}))
        .unwrap();
    assert_eq!(commit.diagnostics().operations(), 1);
    for path in [
        "/body/tbl[1]/tr[1]/tc[1]",
        "/body/tbl[1]/tr[1]/tc[2]",
        "/body/tbl[1]/tr[2]/tc[1]",
        "/body/tbl[1]/tr[2]/tc[2]",
    ] {
        assert_eq!(text(commit.file(), path), "x");
    }
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), input().as_bytes());
}

#[test]
fn batches_mix_destination_kinds_atomically() {
    fn set(path: &'static str, value: &'static str) -> BatchItem<'static> {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::new().with(litchi_ops::Key::wire("text"), value));
        item
    }
    let source = file();
    let result = source
        .batch(
            vec![
                set("/body/tbl[1]/tr[1]/tc[1]", "one"),
                set("/footnote[1]", "two"),
                set("/endnote[1]", "three"),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    let file = result.file();
    assert_eq!(text(file, "/body/tbl[1]/tr[1]/tc[1]"), "one");
    assert_eq!(text(file, "/footnote[1]"), "two");
    assert_eq!(text(file, "/endnote[1]"), "three");

    let error = source
        .batch(
            vec![
                set("/body/tbl[1]/tr[1]/tc[1]", "one"),
                set("/footer[1]", "multi-paragraph footer"),
            ],
            BatchMode::Atomic,
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert_eq!(source.to_bytes().unwrap(), input().as_bytes());
}

#[test]
fn unsupported_story_writes_are_typed_refusals() {
    let source = file();
    let refusal = |result: litchi_ops::Result<File>| result.unwrap_err().code();
    let row = "/body/tbl[1]/tr[1]";
    let link = "/body/p[2]/hyperlink[1]";
    let picture = "/body/p[3]/picture[1]";
    for (path, key, value) in [
        (row, "header", "false"),
        (row, "height", "650pt"),
        (row, "cantSplit", "true"),
        ("/body/tbl[1]/tr[1]/tc[1]", "valign", "bottom"),
        (picture, "width", "96pt"),
        (picture, "height", "96pt"),
        ("/field[1]", "fldLock", "true"),
        (link, "url", "https://example.org/new"),
        (link, "anchor", "Target"),
        (link, "tooltip", "Next"),
        (link, "tgtFrame", "Window"),
    ] {
        assert_eq!(
            refusal(source.set(path, props! {litchi_ops::Key::wire(key) => value})),
            Code::UnsupportedCapability,
            "{path} {key}"
        );
    }
    assert_eq!(
        refusal(source.remove("/body/tbl[1]/tr[1]/tc[1]")),
        Code::UnsupportedCapability
    );
    assert_eq!(
        refusal(source.set(
            "/styles/Emph",
            props! {litchi_ops::Key::wire("name") => "x"}
        )),
        Code::UnsupportedCapability
    );
    assert_eq!(
        refusal(source.set(
            scoped("p, tc"),
            props! {litchi_ops::Key::wire("text") => "x"}
        )),
        Code::UnsupportedType
    );
    assert_eq!(source.to_bytes().unwrap(), input().as_bytes());
}

#[test]
fn pictures_remove_through_the_native_exact_source_editor() {
    let source = open_bytes(
        format!(
            r"{{\rtf1\ansi\pard Lead{{\pict\pngblip\picw10\pich10 {PNG}}}tail\par\pard Two{{\pict\pngblip {PNG}}}\par}}"
        )
        .into_bytes(),
    )
    .unwrap();
    let changed = source.remove("/body/p[1]/picture[1]").unwrap();
    assert_eq!(
        String::from_utf8(changed.to_bytes().unwrap()).unwrap(),
        format!(r"{{\rtf1\ansi\pard Leadtail\par\pard Two{{\pict\pngblip {PNG}}}\par}}")
    );
    let all = source.remove(scoped("picture")).unwrap();
    assert_eq!(all.query("picture").unwrap().count(), 0);
    assert_eq!(text(&all, "/body/p[2]"), "Two");
}

#[test]
fn capabilities_list_the_projected_elements_and_their_gaps() {
    let file = file();
    let capabilities = file.capabilities();
    for element in [
        "table",
        "row",
        "cell",
        "header",
        "footer",
        "footnote",
        "endnote",
        "comment",
        "hyperlink",
        "picture",
        "styles",
        "style",
        "numbering",
        "abstractNum",
        "num",
        "level",
    ] {
        let element = capabilities.element_named(element).expect(element);
        assert!(element.operations().get, "{}", element.name());
    }
    assert!(
        capabilities
            .element(ElementKind::Cell)
            .unwrap()
            .operations()
            .set
    );
    assert!(
        capabilities
            .element(ElementKind::Footnote)
            .unwrap()
            .operations()
            .set
    );
    assert!(
        !capabilities
            .element(ElementKind::Hyperlink)
            .unwrap()
            .operations()
            .set
    );
    assert!(
        capabilities
            .element(ElementKind::Picture)
            .unwrap()
            .operations()
            .remove
    );
    assert!(
        !capabilities
            .element(ElementKind::Picture)
            .unwrap()
            .operations()
            .add
    );
    let gap = |verb: &'static str, element: &'static str| {
        let verb = match verb {
            "add" => Verb::Add,
            "set" => Verb::Set,
            _ => unreachable!("the test only names add and set"),
        };
        let element = match element {
            "table" => ElementKind::Table,
            "picture" => ElementKind::Picture,
            "hyperlink" => ElementKind::Hyperlink,
            "style" => ElementKind::Style,
            "abstractNum" => ElementKind::AbstractNum,
            _ => unreachable!("the test only names known element kinds"),
        };
        capabilities.gaps().any(|gap| match gap.subject() {
            litchi_ops::capabilities::Subject::Operation {
                verb: v,
                element: e,
                ..
            } => v == verb && e == element,
            litchi_ops::capabilities::Subject::OperationWire {
                verb: v,
                element: e,
                ..
            } => v == verb.as_str() && e.eq_ignore_ascii_case(element.as_str()),
            _ => false,
        })
    };
    assert!(gap("add", "table"));
    assert!(gap("add", "picture"));
    assert!(gap("set", "hyperlink"));
    assert!(gap("set", "style"));
    assert!(gap("set", "abstractNum"));
}

#[test]
fn direct_destination_sets_coalesce_into_one_publication() {
    let source = file();
    let oracle = source
        .set(
            "/body/tbl[1]/tr[1]/tc[1]",
            props! {litchi_ops::Key::wire("text") => "a"},
        )
        .unwrap()
        .set(
            "/body/tbl[1]/tr[2]/tc[1]",
            props! {litchi_ops::Key::wire("text") => "b"},
        )
        .unwrap()
        .set(
            "/footer[1]/p[1]",
            props! {litchi_ops::Key::wire("text") => "c"},
        )
        .unwrap()
        .set(
            "/footnote[1]",
            props! {litchi_ops::Key::wire("text") => "d"},
        )
        .unwrap()
        .set(
            "/comments/comment[1]",
            props! {litchi_ops::Key::wire("text") => "e"},
        )
        .unwrap();
    let commit = source
        .edit(|edit| {
            edit.set(
                "/body/tbl[1]/tr[1]/tc[1]",
                props! {litchi_ops::Key::wire("text") => "a"},
            )?;
            edit.set(
                "/body/tbl[1]/tr[2]/tc[1]",
                props! {litchi_ops::Key::wire("text") => "b"},
            )?;
            edit.set(
                "/footer[1]/p[1]",
                props! {litchi_ops::Key::wire("text") => "c"},
            )?;
            edit.set(
                "/footnote[1]",
                props! {litchi_ops::Key::wire("text") => "d"},
            )?;
            edit.set(
                "/comments/comment[1]",
                props! {litchi_ops::Key::wire("text") => "e"},
            )
        })
        .unwrap();
    assert_eq!(commit.diagnostics().operations(), 5);
    assert_eq!(commit.diagnostics().commits(), 1);
    assert_eq!(
        commit.file().to_bytes().unwrap(),
        oracle.to_bytes().unwrap()
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        input().as_bytes()
    );

    // A second write to the same story closes the window.
    let commit = source
        .edit(|edit| {
            edit.set(
                "/body/tbl[1]/tr[1]/tc[1]",
                props! {litchi_ops::Key::wire("text") => "a"},
            )?;
            edit.set("/header[1]", props! {litchi_ops::Key::wire("text") => "h"})?;
            edit.set(
                "/body/tbl[1]/tr[1]/tc[1]",
                props! {litchi_ops::Key::wire("text") => "b"},
            )
        })
        .unwrap();
    assert_eq!(commit.diagnostics().commits(), 2);
    assert_eq!(text(commit.file(), "/body/tbl[1]/tr[1]/tc[1]"), "b");
    assert_eq!(text(commit.file(), "/header[1]"), "h");
}

#[test]
fn repeated_header_kinds_edit_only_the_addressable_story() {
    let input = br"{\rtf1\ansi{\header First head}{\header Second head}\pard Body\par}";
    let source = open_bytes(input.as_slice()).unwrap();
    assert_eq!(text(&source, "/header[2]"), "Second head");
    let error = source
        .set("/header[2]", props! {litchi_ops::Key::wire("text") => "x"})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    let changed = source
        .set(
            "/header[1]",
            props! {litchi_ops::Key::wire("text") => "New"},
        )
        .unwrap();
    assert_eq!(
        changed.to_bytes().unwrap(),
        br"{\rtf1\ansi{\header New}{\header Second head}\pard Body\par}"
    );
    assert_eq!(source.to_bytes().unwrap(), input);
}

/// Three paragraphs with three, one and two pictures.
fn pictures_input() -> Vec<u8> {
    let pict = format!(r"{{\pict\pngblip {PNG}}}");
    format!(
        r"{{\rtf1\ansi\pard A{pict}B{pict}C{pict}\par\pard D{pict}\par\pard E{pict}F{pict}\par}}"
    )
    .into_bytes()
}

/// Consecutive direct picture removals inside one edit publish one native
/// removal with the bytes, and the history, of the same removals made one
/// call at a time.
#[test]
fn direct_picture_removals_coalesce_into_one_commit() {
    let source = open_bytes(pictures_input()).unwrap();
    let paths = [
        "/body/p[1]/picture[2]",
        "/body/p[1]/picture[1]",
        "/body/p[3]/picture[2]",
        "/body/p[1]/picture[1]",
        "/body/p[2]/image[1]",
    ];
    let mut sequential = source.clone();
    for path in paths {
        sequential = sequential.remove(path).unwrap();
    }
    let commit = source
        .edit(|edit| {
            for path in paths {
                edit.remove(path)?;
            }
            Ok(())
        })
        .unwrap();
    assert_eq!(commit.diagnostics().commits(), 1);
    assert_eq!(commit.diagnostics().operations(), paths.len());
    assert_eq!(
        commit.file().to_bytes().unwrap(),
        sequential.to_bytes().unwrap()
    );
    assert_eq!(commit.file().query("picture").unwrap().count(), 1);
    let undone = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), pictures_input());
}

/// A read and a removal the run cannot place (a query) each close the run;
/// a missing picture is reported for its own command.
#[test]
fn picture_removal_runs_close_at_barriers_and_attribute_errors() {
    let source = open_bytes(pictures_input()).unwrap();
    let commit = source
        .edit(|edit| {
            edit.remove("/body/p[1]/picture[1]")?;
            assert_eq!(
                edit.get("/body/p[1]")?.view().text()?.as_deref(),
                Some("ABC")
            );
            edit.remove("/body/p[1]/picture[1]")?;
            edit.remove(scoped("picture[1]"))?;
            edit.remove("/body/p[3]/picture[1]")?;
            Ok(())
        })
        .unwrap();
    assert_eq!(commit.diagnostics().commits(), 4);
    let mut sequential = source.clone();
    sequential = sequential.remove("/body/p[1]/picture[1]").unwrap();
    sequential = sequential.remove("/body/p[1]/picture[1]").unwrap();
    sequential = sequential.remove(scoped("picture[1]")).unwrap();
    sequential = sequential.remove("/body/p[3]/picture[1]").unwrap();
    assert_eq!(
        commit.file().to_bytes().unwrap(),
        sequential.to_bytes().unwrap()
    );

    let error = source
        .edit(|edit| {
            edit.remove("/body/p[2]/picture[1]")?;
            edit.remove("/body/p[2]/picture[1]")?;
            Ok(())
        })
        .unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert_eq!(
        error.code(),
        source.remove("/body/p[2]/picture[2]").unwrap_err().code()
    );
}

/// More removals than one native removal accepts publish in several
/// commits with the sequential result.
#[test]
fn picture_removal_runs_split_at_the_native_cap() {
    let pict = format!(r"{{\pict\pngblip {PNG}}}");
    let body: String = (0..70).map(|_| pict.as_str()).collect();
    let input = format!(r"{{\rtf1\ansi\pard X{body}\par}}").into_bytes();
    let source = open_bytes(input).unwrap();
    let commit = source
        .edit(|edit| {
            for _ in 0..70 {
                edit.remove("/body/p[1]/picture[1]")?;
            }
            Ok(())
        })
        .unwrap();
    assert_eq!(commit.diagnostics().commits(), 2);
    assert_eq!(commit.file().query("picture").unwrap().count(), 0);
    let mut sequential = source.clone();
    for _ in 0..70 {
        sequential = sequential.remove("/body/p[1]/picture[1]").unwrap();
    }
    assert_eq!(
        commit.file().to_bytes().unwrap(),
        sequential.to_bytes().unwrap()
    );
}

#[test]
fn local_style_properties_resolve_resources_and_skip_absent_paragraphs() {
    let input = br"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\colortbl;\red32\green64\blue128;}{\stylesheet{\s0 Normal;}{\s1\sbasedon0\snext0\qc\sb120\keepn\outlinelevel2\b\f0\fs32\cf1 Heading;}{\*\cs10\i\uldb\expndtw30 Emph;}}\pard\widctlpar\outlinelevel2 Hello}";
    let file = open_bytes(input).unwrap();
    for (key, expected) in [
        ("basedOn", "Normal"),
        ("next", "Normal"),
        ("align", "center"),
        ("spaceBefore", "6pt"),
        ("keepNext", "true"),
        ("outlineLvl", "2"),
        ("bold", "true"),
        ("size", "16pt"),
        ("font", "Arial"),
        ("color", "#204080"),
    ] {
        assert_eq!(
            property(&file, "/styles/Heading", key).as_deref(),
            Some(expected),
            "{key}"
        );
    }
    assert_eq!(property(&file, "/styles/Emph", "align"), None);
    assert_eq!(
        property(&file, "/styles/Emph", "underline").as_deref(),
        Some("double")
    );
    assert_eq!(
        property(&file, "/styles/Emph", "charSpacing").as_deref(),
        Some("1.5pt")
    );
    assert_eq!(
        property(&file, "/body/p[1]", "widowControl").as_deref(),
        Some("true")
    );
    assert_eq!(
        property(&file, "/body/p[1]", "outlineLvl").as_deref(),
        Some("2")
    );
}

#[test]
fn stylesheet_inherits_each_missing_property_and_respects_explicit_resets() {
    // LibreOffice writes only the italic delta for Sub. A character style
    // with the same number as Heading must not supply paragraph properties.
    let file = open_bytes(
        br"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}{\f1 Times;}}{\stylesheet
{\s0\ql\fs24\f1\sa80 Normal;}
{\s20\sbasedon15\snext0\i Sub;}
{\*\cs15\strike Other;}
{\s15\sbasedon0\snext0\qc\fs32\b\widctlpar\uldb\expndtw20 Heading;}
{\s21\sbasedon20\b0\ql\fs24\nowidctlpar\ulnone\expndtw0\sa0 Reset;}
{\s22\sbasedon99\caps Orphan;}
{\*\cs23\sbasedon15\i Child;}
}\pard\plain\s20\i Text\par}",
    )
    .unwrap();
    for (key, sub, reset) in [
        ("align", "center", "left"),
        ("size", "16pt", "12pt"),
        ("italic", "true", "true"),
        ("bold", "true", "false"),
        ("widowControl", "true", "false"),
        ("charSpacing", "1pt", "0pt"),
        ("underline", "double", "none"),
        ("font", "Times", "Times"),
        ("spaceAfter", "4pt", "0pt"),
    ] {
        assert_eq!(
            property(&file, "/styles/Sub", key).as_deref(),
            Some(sub),
            "{key}"
        );
        assert_eq!(
            property(&file, "/styles/Reset", key).as_deref(),
            Some(reset),
            "{key}"
        );
    }
    assert_eq!(property(&file, "/styles/Sub", "strike"), None);
    assert_eq!(
        property(&file, "/styles/Child", "strike").as_deref(),
        Some("true")
    );
    assert_eq!(property(&file, "/styles/Child", "align"), None);
    assert_eq!(
        property(&file, "/styles/Orphan", "caps").as_deref(),
        Some("true")
    );
    assert_eq!(property(&file, "/styles/Orphan", "bold"), None);
    assert_eq!(property(&file, "/styles/Normal", "color"), None);
}

#[test]
fn cyclic_style_references_are_rejected_before_projection() {
    let input = br"{\rtf1\ansi{\stylesheet{\s1\sbasedon2 A;}{\s2\sbasedon1 B;}}Text}";
    assert_eq!(open_bytes(input).unwrap_err().code(), Code::CorruptFile);
}

#[test]
fn style_overrides_preserve_source_and_flow_to_based_on_styles() {
    use litchi_ops::Key;
    let source = r"{\rtf1\ansi{\fonttbl{\f0 Arial;}{\f9 Georgia;}}{\colortbl;\red255\green0\blue0;}{\stylesheet{\s0\b\f0 Base;}{\s1\sbasedon0\fs22 Focus;}{\s2\sbasedon1 Child;}{\*\cs1\additive Emph;}}{\*\vendor untouched}\pard\s1\b Title\par}";
    let file = open_bytes(source.as_bytes()).unwrap();
    let path = "/styles/Focus";
    let patch = props! {Key::wire("bold")=>false, Key::wire("font")=>"Georgia", Key::wire("size")=>"14pt", Key::wire("color")=>"#FF0000"};
    let commit = file.edit(|e| e.set(path, patch.clone())).unwrap();
    let bytes = commit.file().to_bytes().unwrap();
    assert_eq!(
        bytes,
        source
            .replace("Focus;", r"\f9 \cf1 \b0 \fs28 Focus;")
            .as_bytes()
    );
    let reopened = open_bytes(bytes.as_slice()).unwrap();
    for style in [path, "/styles/Child"] {
        for (name, value) in [
            ("bold", "false"),
            ("font", "Georgia"),
            ("size", "14pt"),
            ("color", "#FF0000"),
        ] {
            assert_eq!(property(&reopened, style, name).as_deref(), Some(value));
        }
    }
    assert_eq!(
        reopened.set(path, patch).unwrap().to_bytes().unwrap(),
        bytes
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source.as_bytes()
    );
    let emph = reopened.set("/styles/Emph", props!{Key::wire("italic")=>true, Key::wire("underline")=>"double", Key::wire("charSpacing")=>"1pt", Key::wire("smallCaps")=>true}).unwrap();
    assert_eq!(
        property(&emph, "/styles/Emph", "underline").as_deref(),
        Some("double")
    );
    assert_eq!(
        property(&emph, "/styles/Emph", "smallCaps").as_deref(),
        Some("true")
    );
    assert_eq!(
        property(&emph, "/styles/Base", "bold").as_deref(),
        Some("true")
    );
    assert!(
        emph.set(path, props! {Key::wire("color")=>"#112233"})
            .is_err()
    );
}

#[test]
fn locked_or_ambiguous_style_names_are_not_writable() {
    for input in [
        r"{\rtf1{\stylesheet{\s1\slocked Focus;}}Body}",
        r"{\rtf1{\stylesheet{\s1 Focus;}{\*\cs2 Focus;}}Body}",
    ] {
        let source = open_bytes(input.as_bytes()).unwrap();
        assert!(
            source
                .set(
                    "/styles/Focus",
                    props! {litchi_ops::Key::wire("bold")=>true}
                )
                .is_err()
        );
        assert_eq!(source.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn implicit_default_style_keeps_nested_destinations_and_explicit_resets() {
    let input =
        r"{\rtf1{\stylesheet{\ql {\*\vendor X;}\snext0 Normal;}{\s2\sbasedon0\b0 Child;}}Body}";
    let file = open_bytes(input.as_bytes()).unwrap();
    let changed = file
        .set(
            "/styles/Normal",
            props! {litchi_ops::Key::wire("bold")=>true},
        )
        .unwrap();
    assert_eq!(
        changed.to_bytes().unwrap(),
        input.replace("Normal;", r"\b Normal;").as_bytes()
    );
    assert_eq!(
        property(&changed, "/styles/Child", "bold").as_deref(),
        Some("false")
    );
}

#[test]
fn style_font_must_preserve_the_encoded_name() {
    use litchi_ops::Key;
    let bytes = include_bytes!(
        "../../../test-data/libreoffice-core/sw/qa/extras/rtfimport/data/tdf148544.rtf"
    );
    let source = open_bytes(bytes.as_slice()).unwrap();
    let path = "/styles/Formularüberschrift";
    for name in ["Arial Cyr", "Arial Greek"] {
        let error = source
            .set(path, props! {Key::wire("font") => name})
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.message().contains("style name"), "{error}");
        assert!(error.to_string().contains("style name"), "{error}");
        assert!(!error.message().contains(error.suggestion().unwrap()));
    }
    assert_eq!(source.to_bytes().unwrap(), bytes.as_slice());
    let changed = source
        .set(path, props! {Key::wire("font") => "Arial CE"})
        .unwrap();
    let saved = changed.to_bytes().unwrap();
    let expected = std::str::from_utf8(bytes).unwrap().replacen(
        r"Formular\'fcberschrift;",
        r"\f331 Formular\'fcberschrift;",
        1,
    );
    assert_eq!(saved.as_slice(), expected.as_bytes());
    let reopened = open_bytes(saved).unwrap();
    assert_eq!(
        property(&reopened, path, "font").as_deref(),
        Some("Arial CE")
    );
}

#[test]
fn style_charset_check_distinguishes_bytes_from_unicode_and_fallbacks() {
    use litchi_ops::Key;
    let file = open_bytes(br"{\rtf1\ansi\ansicpg950{\fonttbl{\f0\fcharset136 Chinese;}{\f9\fcharset0 Arial;}}{\stylesheet{\s5\f0 \'bc\'d0\'c3\'44;}{\s7\f0\uc2 \u27161\'bc\'d0\u-26548\'c3\'44U;}}Body}").unwrap();
    let font = props! {Key::wire("font")=>"Arial"};
    assert_eq!(
        file.set("/styles/標題", font.clone()).unwrap_err().code(),
        Code::UnsupportedCapability
    );
    let edited = file
        .set("/styles/標題", props! {Key::wire("italic")=>true})
        .unwrap();
    let changed = edited.set("/styles/標題U", font).unwrap();
    assert_eq!(
        property(&changed, "/styles/標題U", "font").as_deref(),
        Some("Arial")
    );
}

#[test]
fn raw_style_name_bytes_are_checked_and_transport_errors_are_specific() {
    use litchi_ops::Key;
    let raw = r"{\rtf1\ansi\ansicpg65001{\fonttbl{\f0\cpg65001 Unicode;}{\f1\fcharset0 Western;}}{\stylesheet{\s1\f0 Café;}}Body}";
    let doc = open_bytes(raw.as_bytes()).unwrap();
    let error = doc
        .set("/styles/Café", props! {Key::wire("font")=>"Western"})
        .unwrap_err();
    assert!(error.message().contains("style name"), "{error}");
    let file = open_bytes(b"{\\rtf1\\ansi{\\stylesheet{\\s1 Caf\xe9;}}Body}").unwrap();
    let error = file
        .set("/styles/Café", props! {Key::wire("italic")=>true})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert!(error.message().contains("UTF-8"), "{error}");
}

#[test]
fn symbol_code_page_is_refused_even_with_an_ansi_charset() {
    for charset in ["", r"\fcharset0"] {
        let input = format!(
            r"{{\rtf1\ansi{{\fonttbl{{\f0 Arial;}}{{\f7{charset}\cpg42 Symbol;}}{{\f9\cpg1252 Roman;}}{{\*\vendorfont\f9\cpg42 inert}}}}{{\stylesheet{{\s3 Plain;}}}}\f0 Text\par}}"
        );
        let file = open_bytes(input.as_bytes()).unwrap();
        file.set(
            "/styles/Plain",
            props! {litchi_ops::Key::wire("font") => "Roman"},
        )
        .unwrap();
        let error = file
            .set(
                "/styles/Plain",
                props! {litchi_ops::Key::wire("font") => "Symbol"},
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.message().contains("symbol"), "{error}");
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn a_later_encoding_control_overrides_the_symbol_code_page() {
    for controls in [r"\cpg42\fcharset0", r"\cpg42\fcharset238"] {
        let input = format!(
            r"{{\rtf1\ansi{{\fonttbl{{\f0 Arial;}}{{\f7{controls} Wing;}}}}{{\stylesheet{{\s3 Plain;}}}}\f0 Text\par}}"
        );
        let edited = open_bytes(input.as_bytes())
            .unwrap()
            .set(
                "/styles/Plain",
                props! {litchi_ops::Key::wire("font") => "Wing"},
            )
            .unwrap_or_else(|error| panic!("{controls}: {error}"));
        assert_eq!(
            property(&edited, "/styles/Plain", "font").as_deref(),
            Some("Wing")
        );
    }
}

#[test]
fn symbol_charset_is_refused_only_when_changing_a_style_font() {
    use litchi_ops::{Key, NewNode};
    let input = br"{\rtf1\ansi\uc1{\fonttbl{\f0\fcharset0 Arial;}{\f1\fcharset2 Symbol;}}{\stylesheet{\s3 Plain;}{\s4 \u27700?\u233?;}{\s5\f1 Existing;}}\f0 Text\par}";
    let file = open_bytes(input).unwrap();
    let font = props! {Key::wire("font") => "Symbol"};
    for path in ["/styles/Plain", "/styles/水é"] {
        let error = file.set(path, font.clone()).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.message().contains("symbol"), "{error}");
        assert_eq!(error.property_wire(), Some("font"));
        assert!(!error.message().contains(error.suggestion().unwrap()));
    }
    let unchanged = file.set("/styles/Existing", font.clone()).unwrap();
    assert_eq!(unchanged.to_bytes().unwrap(), input);
    let run = "/body/p[1]/r[1]";
    let edited = file.set(run, font).unwrap();
    let added = edited
        .add(
            "/body",
            NewNode::wire("p")
                .prop(Key::wire("text"), "Added")
                .prop(Key::wire("font"), "Symbol"),
        )
        .unwrap();
    let reopened = open_bytes(added.file.to_bytes().unwrap()).unwrap();
    for path in [run, "/body/p[2]/r[1]"] {
        assert_eq!(property(&reopened, path, "font").as_deref(), Some("Symbol"));
    }
}
