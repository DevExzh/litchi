//! Notes, hyperlinks and bookmarks between the runs of a paragraph.
use super::{File, FileFormat, prop, regressions::document, reopen, text};
use litchi_ops::{
    BatchItem, BatchMode, Code, ItemResult, Props,
    batch::{Options, Unsupported},
    create,
};

type Pairs<'a> = &'a [(&'a str, &'a str)];

pub(super) fn add<'a>(parent: &'a str, kind: &'a str, pairs: Pairs<'a>) -> BatchItem<'a> {
    let mut item = BatchItem::new("add");
    item.kind = Some(kind.into());
    item.parent = Some(parent.into());
    item.props = Some(Props::from_wire(pairs.iter().copied()));
    item
}

pub(super) fn set<'a>(path: &'a str, pairs: Pairs<'a>) -> BatchItem<'a> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire(pairs.iter().copied()));
    item
}

pub(super) fn apply(file: &File, items: &[BatchItem<'_>]) -> File {
    file.batch(items, BatchMode::Atomic).unwrap().file().clone()
}

/// The same items in one batch and one by one, which have to agree.
fn both(file: &File, items: &[BatchItem<'_>]) -> File {
    let mut single = file.clone();
    for item in items {
        single = apply(&single, std::slice::from_ref(item));
    }
    let batch = apply(file, items);
    assert!(batch.to_bytes().unwrap() == single.to_bytes().unwrap());
    reopen(&batch)
}

fn base() -> File {
    let file = create(FileFormat::Odt).unwrap();
    apply(
        &file,
        &[
            add("/body", "p", &[]),
            add("/body/p[1]", "r", &[("text", "one")]),
            add("/body/p[1]", "r", &[("text", "two")]),
            add("/body", "p", &[("text", "other")]),
        ],
    )
}

pub(super) fn check(file: &File, path: &str, pairs: Pairs<'_>) {
    for (key, value) in pairs {
        let found = if *key == "text" {
            Some(text(file, path))
        } else {
            prop(file, path, key)
        };
        assert_eq!(found.as_deref(), Some(*value), "{path} {key}");
    }
}

/// Setting what `get` reports has to leave the bytes alone, in both orders.
fn stable(file: &File, path: &str, pairs: Pairs<'_>) {
    let bytes = file.to_bytes().unwrap();
    let forward = file.set(path, Props::from_wire(pairs.iter().copied()));
    let reverse = file.set(path, Props::from_wire(pairs.iter().rev().copied()));
    for result in [forward, reverse] {
        assert_eq!(result.unwrap().to_bytes().unwrap(), bytes, "{path}");
    }
}

fn replayed(file: &File) -> (File, usize) {
    let dump = file.dump().unwrap();
    let blank = create(FileFormat::Odt).unwrap();
    let copy = apply(&blank, dump.items());
    assert_eq!(copy.dump().unwrap().items(), dump.items());
    (reopen(&copy), dump.warnings().len())
}

const NOTE: Pairs<'_> = &[
    ("font", "Noto Serif"),
    ("size", "9.5pt"),
    ("bold", "true"),
    ("italic", "false"),
    ("color", "#112233"),
    ("direction", "rtl"),
    ("align", "justify"),
    ("font.cs", "Noto Naskh Arabic"),
    ("font.ea", "Noto Serif CJK SC"),
    ("bold.cs", "false"),
    ("italic.cs", "true"),
    ("size.cs", "12pt"),
];

#[test]
fn notes_take_formatting_on_add_and_set() {
    let base = base();
    for kind in ["footnote", "endnote"] {
        let mut pairs = vec![("text", "a note")];
        pairs.extend_from_slice(NOTE);
        let plain = both(&base, &[add("/body/p[1]", kind, &[("text", "a note")])]);
        let path = format!("/body/p[1]/{kind}[1]");
        let formatted = both(&base, &[add("/body/p[1]", kind, &pairs)]);
        let edited = reopen(
            &plain
                .set(&*path, Props::from_wire(NOTE.iter().copied()))
                .unwrap(),
        );
        for file in [&formatted, &edited] {
            check(file, &path, &pairs);
            check(file, &path, &[("citation", "1")]);
            stable(file, &path, NOTE);
            // The text around the note and the paragraph keep their looks.
            for other in ["/body/p[1]", "/body/p[1]/r[1]", "/body/p[2]"] {
                assert_eq!(prop(file, other, "bold"), None);
                assert_eq!(prop(file, other, "align"), None);
            }
        }
        let (copy, warnings) = replayed(&formatted);
        check(&copy, &path, &pairs);
        assert_eq!(warnings, 0);
    }
}

#[test]
fn a_specific_script_setting_wins_in_either_order() {
    let file = both(&base(), &[add("/body/p[1]", "footnote", &[("text", "x")])]);
    for pairs in [
        [("font", "Arial"), ("font.latin", "Noto Sans")],
        [("font.latin", "Noto Sans"), ("font", "Arial")],
    ] {
        let edited = file
            .set("/body/p[1]/footnote[1]", Props::from_wire(pairs))
            .unwrap();
        check(&edited, "/body/p[1]/footnote[1]", &[("font", "Noto Sans")]);
    }
}

#[test]
fn note_text_and_formatting_change_together_and_in_sequence() {
    let base = both(
        &base(),
        &[
            add("/body/p[1]", "footnote", &[("text", "x"), ("bold", "true")]),
            add("/body/p[1]", "endnote", &[("text", "y")]),
        ],
    );
    let path = "/body/p[1]/footnote[1]";
    let file = both(
        &base,
        &[
            set(path, &[("text", "new"), ("italic", "true")]),
            set(path, &[("bold", "false")]),
            set(path, &[("bold", "true")]),
            set("/body/p[1]/endnote[1]", &[("size", "8pt")]),
        ],
    );
    check(
        &file,
        path,
        &[
            ("text", "new"),
            ("italic", "true"),
            ("bold", "true"),
            ("citation", "1"),
        ],
    );
    check(
        &file,
        "/body/p[1]/endnote[1]",
        &[("size", "8pt"), ("text", "y")],
    );
}

#[test]
fn formatting_reaches_the_spans_of_a_note_and_reads_what_they_share() {
    let file = document(
        r#"<style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold" fo:font-size="8pt"/></style:style><style:style style:name="N" style:family="paragraph"><style:text-properties fo:font-size="8pt"/></style:style>"#,
        r#"<text:p>a<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p text:style-name="N">plain <text:span text:style-name="B">bold</text:span></text:p><text:p text:style-name="N">two</text:p></text:note-body></text:note></text:p>"#,
    );
    let path = "/body/p[1]/footnote[1]";
    assert_eq!(prop(&file, path, "bold"), None);
    check(&file, path, &[("size", "8pt")]);
    let after = reopen(
        &file
            .set(path, Props::from_wire([("bold", "false"), ("size", "9pt")]))
            .unwrap(),
    );
    check(
        &after,
        path,
        &[
            ("bold", "false"),
            ("size", "9pt"),
            ("text", "plain bold\ntwo"),
        ],
    );
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.to_string().contains("one numbered paragraph"))
    );
}

#[test]
fn notes_cannot_lie_inside_notes() {
    let file = both(
        &base(),
        &[
            add("/body/p[1]", "footnote", &[("text", "x")]),
            add("/body/p[1]", "comment", &[("text", "y")]),
        ],
    );
    for (parent, kind) in [
        ("/body/p[1]/footnote[1]/p[1]", "footnote"),
        ("/body/p[1]/footnote[1]/p[1]", "endnote"),
        ("/body/p[1]/comment[1]/p[1]", "footnote"),
        ("/body/p[1]/comment[1]/p[1]", "comment"),
    ] {
        let error = file
            .batch(&[add(parent, kind, &[("text", "z")])], BatchMode::Atomic)
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedType, "{parent} {kind}");
    }
}

const LINK: Pairs<'_> = &[
    ("tooltip", "Tip & more"),
    ("color", "#0055CC"),
    ("font", "Noto Sans"),
    ("size", "13pt"),
    ("underline", "single"),
    ("bold", "true"),
    ("italic", "false"),
];

#[test]
fn hyperlinks_take_targets_tooltips_and_formatting() {
    let mut pairs = vec![("text", "a \"link\""), ("anchor", "place")];
    pairs.extend_from_slice(LINK);
    let file = both(
        &base(),
        &[
            add("/body/p[1]", "hyperlink", &pairs),
            add("/body/p[1]", "bookmark", &[("name", "place")]),
            add(
                "/body/p[1]",
                "hyperlink",
                &[("url", "https://e.org/"), ("text", "b")],
            ),
            add("/body/p[1]", "r", &[("text", "after")]),
        ],
    );
    check(&file, "/body/p[1]/hyperlink[1]", &pairs);
    check(&file, "/body/p[1]/hyperlink[1]", &[("url", "#place")]);
    assert_eq!(prop(&file, "/body/p[1]/hyperlink[2]", "anchor"), None);
    assert_eq!(prop(&file, "/body/p[1]/r[3]", "color"), None);
    let (copy, warnings) = replayed(&file);
    check(&copy, "/body/p[1]/hyperlink[1]", &pairs);
    check(&copy, "/body/p[1]/bookmark[1]", &[("name", "place")]);
    assert_eq!(warnings, 0);
}

#[test]
fn hyperlinks_name_existing_character_styles() {
    let file = both(
        &base(),
        &[
            add(
                "/styles",
                "style",
                &[
                    ("id", "Link"),
                    ("name", "My link"),
                    ("type", "character"),
                    ("color", "#008000"),
                ],
            ),
            add(
                "/body/p[1]",
                "hyperlink",
                &[("url", "#x"), ("text", "b"), ("rStyle", "My link")],
            ),
        ],
    );
    check(
        &file,
        "/body/p[1]/hyperlink[1]",
        &[("rStyle", "Link"), ("color", "#008000")],
    );
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.to_string().contains("character style"))
            .count(),
        1
    );
}

fn refused(file: &File, item: BatchItem<'_>, code: Code, key: &str) {
    let error = file.batch(&[item], BatchMode::Atomic).unwrap_err();
    assert_eq!((error.code(), error.property_wire()), (code, Some(key)));
}

#[test]
fn refusals_name_the_property_as_typed() {
    let file = both(
        &base(),
        &[
            add("/body/p[1]", "hyperlink", &[("url", "u"), ("text", "b")]),
            add("/body/p[1]", "footnote", &[("text", "b")]),
            add("/body/p[1]", "comment", &[("text", "b")]),
        ],
    );
    let p = "/body/p[1]";
    let unsupported = Code::UnsupportedProperty;
    let invalid = Code::InvalidValue;
    for (kind, pairs, code, key) in [
        (
            "hyperlink",
            [("url", "u"), ("Underline", "wave")],
            unsupported,
            "Underline",
        ),
        (
            "hyperlink",
            [("url", "u"), ("underline", "curly")],
            invalid,
            "underline",
        ),
        (
            "hyperlink",
            [("url", "u"), ("Strike", "true")],
            unsupported,
            "Strike",
        ),
        (
            "hyperlink",
            [("url", "u"), ("size", "big")],
            invalid,
            "size",
        ),
        (
            "hyperlink",
            [("url", "u"), ("rStyle", "None")],
            invalid,
            "rStyle",
        ),
        (
            "hyperlink",
            [("url", "u"), ("anchor", "v")],
            Code::UnsupportedProperty,
            "anchor",
        ),
        (
            "hyperlink",
            [("text", "u"), ("bold", "true")],
            Code::MissingProperty,
            "url",
        ),
        (
            "footnote",
            [("text", "u"), ("Align", "distribute")],
            unsupported,
            "Align",
        ),
        (
            "footnote",
            [("text", "u"), ("align", "sideways")],
            invalid,
            "align",
        ),
        (
            "endnote",
            [("text", "u"), ("Strike", "true")],
            unsupported,
            "Strike",
        ),
        (
            "endnote",
            [("text", "u"), ("citation", "4")],
            unsupported,
            "citation",
        ),
    ] {
        refused(&file, add(p, kind, &pairs), code, key);
    }
    for (path, pair, code) in [
        ("/body/p[1]/hyperlink[1]", ("Bold", "true"), unsupported),
        (
            "/body/p[1]/footnote[1]",
            ("Align", "distribute"),
            unsupported,
        ),
    ] {
        refused(&file, set(path, &[pair]), code, pair.0);
    }
}

#[test]
fn ignored_properties_leave_the_others_applied() {
    let base = base();
    let items = [
        add(
            "/body/p[1]",
            "hyperlink",
            &[("url", "u"), ("Underline", "wave"), ("bold", "true")],
        ),
        add(
            "/body/p[1]",
            "footnote",
            &[("text", "n"), ("Align", "distribute"), ("bold", "true")],
        ),
    ];
    let all: Vec<_> = [
        vec![items.to_vec()],
        items.iter().map(|i| vec![i.clone()]).collect(),
    ]
    .concat();
    for (mode, items) in [BatchMode::Atomic, BatchMode::BestEffort]
        .into_iter()
        .flat_map(|mode| all.iter().map(move |items| (mode, items)))
    {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let result = base.batch_with(items, &options).unwrap();
        for (applied, item) in result.value().iter().zip(items) {
            let ItemResult::Applied(applied) = applied else {
                panic!("refused {:?}", item.kind)
            };
            let typed = match item.kind.as_deref() {
                Some("hyperlink") => "Underline",
                _ => "Align",
            };
            assert_eq!(applied.warnings.len(), 1);
            assert_eq!(applied.warnings[0].property_wire(), Some(typed));
        }
        let file = reopen(result.file());
        for (kind, key, value) in [("hyperlink", "bold", "true"), ("footnote", "bold", "true")] {
            if items.len() == 2 || items[0].kind.as_deref() == Some(kind) {
                check(&file, &format!("/body/p[1]/{kind}[1]"), &[(key, value)]);
            }
        }
    }
}

#[test]
fn thousands_of_marks_join_one_run_and_replay() {
    let base = base();
    let items: Vec<_> = (0..1500)
        .map(|index| match index % 5 {
            0 => add("/body/p[1]", "footnote", &[("text", "n"), ("bold", "true")]),
            1 => add(
                "/body/p[1]",
                "hyperlink",
                &[("anchor", "x"), ("text", "l"), ("italic", "true")],
            ),
            2 => add("/body/p[1]", "bookmark", &[("name", "b")]),
            3 => add("/body/p[1]", "r", &[("text", "r"), ("size", "9pt")]),
            _ => add(
                "/body/p[2]",
                "endnote",
                &[("text", "e"), ("align", "center")],
            ),
        })
        .collect();
    let batch = apply(&base, &items);
    let single = items
        .chunks(100)
        .fold(base.clone(), |file, items| apply(&file, items));
    assert_eq!(contents(&batch), contents(&single));
    assert_eq!(batch.query("footnote").unwrap().count(), 300);
    let (copy, warnings) = replayed(&batch);
    assert_eq!(warnings, 0);
    assert_eq!(contents(&copy), contents(&batch));
}

#[test]
fn edits_of_marks_reverse_exactly() {
    let base = base();
    let before = base.to_bytes().unwrap();
    let items = [
        add("/body/p[1]", "footnote", NOTE),
        add(
            "/body/p[1]",
            "hyperlink",
            &[("url", "u"), ("text", "l"), ("bold", "true")],
        ),
        set("/body/p[1]/footnote[1]", &[("bold", "false")]),
    ];
    let commit = base.batch(&items, BatchMode::Atomic).unwrap();
    let undone = commit.patch().inverse().apply(commit.file()).unwrap();
    assert!(undone.to_bytes().unwrap() == before);
}

/// Every node with its text and properties. Automatic style names depend on
/// how edits are grouped, so the bytes of mixed batches may differ.
fn contents(file: &File) -> Vec<String> {
    let file = reopen(file);
    let mut nodes = Vec::new();
    for kind in [
        "p",
        "r",
        "hyperlink",
        "footnote",
        "endnote",
        "comment",
        "bookmark",
        "table",
        "header",
        "style",
    ] {
        for node in file.query(kind).unwrap() {
            let path = node.unwrap().path().to_string();
            let node = file.get(&*path).unwrap();
            let props: Vec<_> = node
                .view()
                .format()
                .unwrap()
                .map(|prop| format!("{}={prop}", prop.key()))
                .filter(|prop| !prop.contains("litchi_"))
                .collect();
            nodes.push(format!(
                "{path} {:?} {props:?}",
                node.view().text().unwrap()
            ));
        }
    }
    nodes.push(prop(&file, "/", "title").unwrap_or_default());
    nodes
}

#[test]
fn an_edit_of_a_mark_survives_every_following_edit() {
    let file = both(
        &base(),
        &[
            add("/body/p[1]", "hyperlink", &[("url", "u"), ("text", "link")]),
            add("/body/p[1]", "footnote", &[("text", "note")]),
            add("/body/p[1]", "comment", &[("text", "remark")]),
        ],
    );
    let p = "/body/p[1]";
    let firsts = [
        set("/body/p[1]/footnote[1]", &[("bold", "true")]),
        set("/body/p[1]/footnote[1]", &[("text", "n2")]),
        set("/body/p[1]/hyperlink[1]", &[("tooltip", "t")]),
        add(p, "footnote", &[("text", "m"), ("italic", "true")]),
        add(
            p,
            "hyperlink",
            &[("anchor", "m"), ("bold", "true"), ("text", "m")],
        ),
        add(p, "comment", &[("text", "m"), ("author", "A")]),
        add(p, "bookmark", &[("name", "m")]),
    ];
    let mut others = firsts.to_vec();
    others.extend([
        add(p, "r", &[("text", "x"), ("bold", "true")]),
        add("/body", "p", &[("text", "x"), ("align", "center")]),
        add("/body", "table", &[("rows", "1"), ("cols", "1")]),
        add("/styles", "style", &[("id", "S"), ("name", "S")]),
        add("/", "header", &[("text", "h"), ("bold", "true")]),
        set("/", &[("title", "T")]),
        set(p, &[("align", "right")]),
        set("/body/p[1]/r[1]", &[("text", "y")]),
        set("/body/p[1]/r[2]", &[("italic", "true")]),
        set("/body/p[2]", &[("text", "z")]),
        set("/body/p[1]/footnote[1]/p[1]", &[("align", "center")]),
        set("/body/p[1]/footnote[1]/p[1]/r[1]", &[("bold", "false")]),
    ]);
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/body/p[2]".into());
    others.push(remove);
    for first in &firsts {
        for other in &others {
            for (index, items) in [[first, other], [other, first]].into_iter().enumerate() {
                let batch = apply(&file, &items.map(Clone::clone));
                let single = items
                    .iter()
                    .fold(file.clone(), |file, item| apply(&file, &[(*item).clone()]));
                assert_eq!(
                    contents(&batch),
                    contents(&single),
                    "{index} {:?} {:?}",
                    first.props,
                    other.props
                );
            }
        }
    }
}

const RICH: &str = r#"<text:p>a<text:note text:id="n1" text:note-class="footnote"><text:note-citation text:label="*">*</text:note-citation><text:note-body><text:p text:style-name="N">note <text:span text:style-name="B">bold</text:span><text:bookmark text:name="in"/></text:p></text:note-body></text:note>b</text:p>"#;
const RICH_STYLES: &str = r#"<style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style><style:style style:name="N" style:family="paragraph"><style:text-properties fo:font-size="8pt"/></style:style>"#;

#[test]
fn a_formatted_note_keeps_its_number_marks_and_nested_formatting() {
    let file = document(RICH_STYLES, RICH);
    let path = "/body/p[1]/footnote[1]";
    let after = reopen(
        &file
            .set(
                path,
                Props::from_wire([("color", "#FF0000"), ("align", "center")]),
            )
            .unwrap(),
    );
    let xml = String::from_utf8(after.to_bytes().unwrap()).unwrap();
    assert!(xml.contains(r#"<text:note-citation text:label="*">*</text:note-citation>"#));
    assert!(xml.contains(r#"<text:bookmark text:name="in"/>"#));
    let span = "/body/p[1]/footnote[1]/p[1]/r[2]";
    check(
        &after,
        span,
        &[("text", "bold"), ("bold", "true"), ("color", "#FF0000")],
    );
    check(
        &after,
        path,
        &[("size", "8pt"), ("color", "#FF0000"), ("align", "center")],
    );
    // The common styles are the ones of the source.
    assert!(xml.contains(RICH_STYLES));
}

#[test]
fn marks_work_in_flat_files_lists_cells_and_tracked_text() {
    let file = document(
        "",
        r#"<text:tracked-changes><text:changed-region text:id="c1"><text:insertion><office:change-info/></text:insertion></text:changed-region></text:tracked-changes><text:p>a<text:change-start text:change-id="c1"/>new<text:change-end text:change-id="c1"/></text:p><text:list><text:list-item><text:p>item</text:p></text:list-item></text:list><table:table xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" table:name="T"><table:table-column/><table:table-row><table:table-cell office:value-type="string"><text:p>cell</text:p></table:table-cell></table:table-row></table:table>"#,
    );
    let paths: Vec<String> = file
        .query("p")
        .unwrap()
        .map(|node| node.unwrap().path().to_string())
        .collect();
    assert!(paths.len() >= 3, "{paths:?}");
    for parent in &paths {
        let items = [
            add(
                parent,
                "footnote",
                &[("text", "n"), ("bold", "true"), ("align", "center")],
            ),
            add(
                parent,
                "hyperlink",
                &[("anchor", "x"), ("text", "l"), ("italic", "true")],
            ),
        ];
        let after = apply(&file, &items);
        let xml = String::from_utf8(after.to_bytes().unwrap()).unwrap();
        for kept in ["text:tracked-changes", "change-start", "change-end"] {
            assert_eq!(
                xml.matches(kept).count(),
                String::from_utf8(file.to_bytes().unwrap())
                    .unwrap()
                    .matches(kept)
                    .count()
            );
        }
        let after = reopen(&after);
        let note = format!("{parent}/footnote[1]");
        check(
            &after,
            &note,
            &[("text", "n"), ("bold", "true"), ("align", "center")],
        );
        check(
            &after,
            &format!("{parent}/hyperlink[1]"),
            &[("url", "#x"), ("italic", "true")],
        );
        assert_eq!(prop(&after, parent, "align"), None);
    }
}

#[test]
fn a_dump_gives_up_notes_before_text_near_the_operation_limit() {
    let base = create(FileFormat::Odt).unwrap();
    let limit = litchi_ops::transaction::SemanticLimits::default().max_operations();
    let note = r#"<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>n</text:p></text:note-body></text:note>"#;
    // Each piece of text between two notes replays as a run of its own.
    for (count, dropped) in [(limit / 4, false), (limit / 2 + 10, true)] {
        let pieces: String = (0..count).map(|index| format!("t{index}{note}")).collect();
        let file = document("", &format!("<text:p>{pieces}</text:p>"));
        let dump = file.dump().unwrap();
        assert_eq!(
            dump.warnings()
                .iter()
                .any(|warning| warning.to_string().contains("replay limits")),
            dropped
        );
        assert!(dump.items().len() <= limit);
        let copy = apply(&base, dump.items());
        assert_eq!(
            copy.query("footnote").unwrap().count(),
            if dropped { 0 } else { count }
        );
        let last = format!("t{}", count - 1);
        assert!(text(&copy, "/body/p[1]").contains(&last));
    }
}
const COMMENT: Pairs<'_> = &[
    ("text", "first"),
    ("author", "Ann <A>"),
    ("date", "2026-01-31T12:30:00"),
    ("initials", "AA"),
    ("done", "true"),
];

#[test]
fn comment_fields_change_alone_and_together() {
    let file = both(
        &base(),
        &[
            add("/body/p[1]", "comment", &[("text", "a")]),
            add("/body/p[2]", "comment", COMMENT),
        ],
    );
    let empty = "/body/p[1]/comment[1]";
    let full = "/body/p[2]/comment[1]";
    stable(&file, full, COMMENT);
    stable(&file, empty, &[("done", "false"), ("text", "a")]);
    let changes: Pairs<'_> = &[
        ("initials", "BB"),
        ("done", "true"),
        ("author", "Bob"),
        ("date", "2025-12-01"),
        ("text", "b"),
    ];
    for path in [empty, full] {
        let mut one = file.clone();
        for change in changes {
            one = reopen(&one.set(path, Props::from_wire([*change])).unwrap());
            check(&one, path, &[*change]);
        }
        check(&one, path, changes);
        let once = both(&file, &[set(path, changes)]);
        check(&once, path, changes);
        let back = both(
            &file,
            &[
                set(path, &[("done", "true")]),
                set(path, &[("done", "false")]),
            ],
        );
        check(&back, path, &[("done", "false")]);
    }
}

#[test]
fn comments_cross_paragraphs_without_changing_their_text() {
    let file = both(
        &base(),
        &[
            add(
                "/body/p[1]",
                "comment",
                &[
                    ("text", "first"),
                    ("runStart", "1"),
                    ("endParagraph", "2"),
                    ("runEnd", "1"),
                ],
            ),
            add(
                "/body/p[2]",
                "comment",
                &[("text", "reply"), ("parentId", "1")],
            ),
        ],
    );
    let path = "/body/p[1]/comment[1]";
    check(
        &file,
        path,
        &[
            ("runStart", "1"),
            ("range", "true"),
            ("endParagraph", "2"),
            ("runEnd", "1"),
            ("anchoredTo", "/body/p[1]"),
        ],
    );
    check(&file, "/body/p[2]/comment[1]", &[("parentId", "1")]);
    let (copy, warnings) = replayed(&file);
    assert_eq!(warnings, 0);
    check(&copy, path, &[("endParagraph", "2"), ("runEnd", "1")]);
    check(&copy, "/body/p[2]/comment[1]", &[("parentId", "1")]);
    assert_eq!(text(&file, "/body/p[1]"), "onetwo");
    let before = file.to_bytes().unwrap();
    let commit = file
        .batch(
            &[
                set(path, &[("text", "other"), ("resolved", "true")]),
                set(path, &[("text", "first"), ("done", "false")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    check(commit.file(), path, &[("text", "first"), ("done", "false")]);
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
}

#[test]
fn writer_fields_and_named_end_survive_edits() {
    let file = super::comment_namespaces::source(
        r#"<text:p>A<office:annotation xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" office:name="x" loext:resolved="true" office:resolved="false"><loext:sender-initials loext:keep="yes">A</loext:sender-initials><text:p>note</text:p></office:annotation>B</text:p><text:p><!-- <office:annotation-end office:name="x"/> -->C<office:annotation-end office:name="x"></office:annotation-end>D</text:p>"#,
    );
    let path = "/body/p[1]/comment[1]";
    check(&file, path, &[("done", "true")]);
    let synced = apply(&file, &[set(path, &[("resolved", "true")])]);
    let xml = String::from_utf8(synced.to_bytes().unwrap()).unwrap();
    assert!(xml.contains(r#"office:resolved="true""#));
    check(
        &file,
        path,
        &[
            ("initials", "A"),
            ("text", "note"),
            ("endParagraph", "2"),
            ("runEnd", "1"),
        ],
    );
    let change = apply(
        &file,
        &[set(
            path,
            &[
                ("initials", "B"),
                ("text", "changed"),
                ("resolved", "false"),
            ],
        )],
    );
    let xml = String::from_utf8(change.to_bytes().unwrap()).unwrap();
    assert!(xml.contains(r#"<loext:sender-initials loext:keep="yes">B</loext:sender-initials>"#));
    assert!(xml.contains(r#"loext:resolved="false""#));
    let removed = change.remove(path).unwrap();
    let xml = String::from_utf8(removed.to_bytes().unwrap()).unwrap();
    assert_eq!(xml.matches("office:annotation-end").count(), 1);
    assert!(xml.contains("<!-- <office:annotation-end"));
    assert_eq!(text(&removed, "/body/p[2]"), "CD");
}

#[test]
fn comment_refusals_keep_the_other_key() {
    let base = base();
    let p = "/body/p[1]";
    for (key, value) in [
        ("rUnStart", "5"),
        ("RuNend", "4"),
        ("ParentId", "7"),
        ("EndParagraph", "3"),
        ("Bold", "true"),
    ] {
        let pairs = [(key, value), ("author", "Ann")];
        let item = add(p, "comment", &pairs);
        refused(&base, item.clone(), Code::UnsupportedProperty, key);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let applied = base.batch_with(std::slice::from_ref(&item), &opts).unwrap();
            let ItemResult::Applied(result) = &applied.value()[0] else {
                panic!("{key}")
            };
            assert_eq!(result.warnings[0].property_wire(), Some(key));
            check(
                applied.file(),
                "/body/p[1]/comment[1]",
                &[("author", "Ann")],
            );
        }
    }
    for (key, value) in [
        ("DAtE", "today"),
        ("Resolved", "maybe"),
        ("RunStart", "-1"),
        ("endParagraph", "0"),
    ] {
        refused(
            &base,
            add(p, "comment", &[(key, value), ("author", "Ann")]),
            Code::InvalidValue,
            key,
        );
    }
    for pair in [
        [("resolved", "true"), ("done", "false")],
        [("done", "false"), ("resolved", "true")],
    ] {
        refused(
            &base,
            add(p, "comment", &pair),
            Code::UnsupportedProperty,
            pair[1].0,
        );
    }
}

#[test]
fn comments_in_one_paragraph_share_a_batch() {
    let base = base();
    let items = vec![
        add(
            "/body/p[1]",
            "comment",
            &[("text", "abc"), ("runStart", "1")]
        );
        1000
    ];
    let batch = apply(&base, &items);
    assert_eq!(batch.query("comment").unwrap().count(), 1000);
    let (copy, warnings) = replayed(&batch);
    assert_eq!(warnings, 0);
    check(
        &copy,
        "/body/p[1]/comment[1000]",
        &[("id", "1000"), ("runStart", "1"), ("runEnd", "2")],
    );
}

#[test]
fn comment_range_follows_a_flattened_list() {
    let file = document(
        "",
        r#"<text:p><office:annotation office:name="r"><text:p>Question</text:p></office:annotation>A</text:p><text:list><text:list-item><text:p>B</text:p></text:list-item></text:list><text:p>C<office:annotation-end office:name="r"/>D</text:p>"#,
    );
    let copy = apply(
        &create(FileFormat::Odt).unwrap(),
        file.dump().unwrap().items(),
    );
    check(
        &copy,
        "/body/p[1]/comment[1]",
        &[("endParagraph", "3"), ("runEnd", "1")],
    );
    assert_eq!(text(&copy, "/body/p[3]"), "CD");
}

#[test]
fn writer_names_keep_their_reply_ids_when_an_earlier_comment_is_removed() {
    let file = document(
        "",
        r#"<text:p><office:annotation office:name="earlier"/><office:annotation office:name="Writer name"><text:p>note</text:p></office:annotation></text:p>"#,
    );
    let id = prop(&file, "/body/p[1]/comment[2]", "id").unwrap();
    let file = file.remove("/body/p[1]/comment[1]").unwrap();
    let file = apply(
        &file,
        &[add(
            "/body/p[1]",
            "comment",
            &[("parentId", &id), ("text", "reply")],
        )],
    );
    check(&file, "/body/p[1]/comment[2]", &[("parentId", &id)]);
    assert!(
        String::from_utf8(file.to_bytes().unwrap())
            .unwrap()
            .contains(r#"loext:parent-name="Writer name""#)
    );
}
