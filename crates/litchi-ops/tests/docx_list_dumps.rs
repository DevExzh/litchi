//! The lists of a DOCX document survive a dump and its replay.
#![cfg(feature = "docx")]

use std::io::{Cursor, Write};

use litchi_core::FileFormat;
use litchi_ops::batch::BatchItem;
use litchi_ops::{BatchMode, File, Key, NewNode, props};

const NAMESPACE: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/// A document of `paragraphs` with the numbering and style definitions.
fn document(paragraphs: &str, numbering: &str, styles: &str) -> File {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let main = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    let relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let relations = "http://schemas.openxmlformats.org/package/2006/relationships";
    for (name, text) in [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{main}.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="{main}.numbering+xml"/><Override PartName="/word/styles.xml" ContentType="{main}.styles+xml"/></Types>"#
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="{relations}"><Relationship Id="m" Type="{relation}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/_rels/document.xml.rels",
            format!(
                r#"<Relationships xmlns="{relations}"><Relationship Id="n" Type="{relation}/numbering" Target="numbering.xml"/><Relationship Id="s" Type="{relation}/styles" Target="styles.xml"/></Relationships>"#
            ),
        ),
        (
            "word/document.xml",
            format!(
                r#"<w:document xmlns:w="{NAMESPACE}"><w:body>{paragraphs}<w:sectPr/></w:body></w:document>"#
            ),
        ),
        (
            "word/numbering.xml",
            format!(r#"<w:numbering xmlns:w="{NAMESPACE}">{numbering}</w:numbering>"#),
        ),
        (
            "word/styles.xml",
            format!(
                r#"<w:styles xmlns:w="{NAMESPACE}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>{styles}</w:styles>"#
            ),
        ),
    ] {
        writer
            .start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        writer.write_all(text.as_bytes()).unwrap();
    }
    litchi_ops::open_bytes(writer.finish().unwrap().into_inner()).unwrap()
}

fn paragraph(text: &str, num: u32, level: u8) -> String {
    format!(
        r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="{num}"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"#
    )
}

fn level(index: u8, format: &str, text: &str, rest: &str) -> String {
    let left = 720 * (u32::from(index) + 1);
    format!(
        r#"<w:lvl w:ilvl="{index}"><w:start w:val="1"/><w:numFmt w:val="{format}"/>{rest}<w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{left}" w:hanging="360"/></w:pPr></w:lvl>"#
    )
}

fn definition(id: u32, levels: &str) -> String {
    format!(
        r#"<w:abstractNum w:abstractNumId="{id}"><w:multiLevelType w:val="multilevel"/>{levels}</w:abstractNum>"#
    )
}

fn instance(id: u32, definition: u32, overrides: &str) -> String {
    format!(r#"<w:num w:numId="{id}"><w:abstractNumId w:val="{definition}"/>{overrides}</w:num>"#)
}

fn replayed(items: &[BatchItem<'static>], onto: &File) -> File {
    onto.batch(items, BatchMode::Atomic)
        .unwrap_or_else(|error| panic!("{error}"))
        .file()
        .clone()
}

fn blank() -> File {
    litchi_ops::create(FileFormat::Docx).unwrap()
}

/// Dump and replay `file`, and check that the copy dumps the same.
fn round_trip(file: &File) -> (File, Vec<String>) {
    let dump = file.dump().unwrap();
    let copy = replayed(dump.items(), &blank());
    let copy = litchi_ops::open_bytes(copy.to_bytes().unwrap()).unwrap();
    assert_eq!(copy.dump().unwrap().items(), dump.items());
    let warnings = dump.warnings().iter();
    (
        copy,
        warnings.map(|error| error.message().to_owned()).collect(),
    )
}

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap_or_else(|error| panic!("{path}: {error}"))
        .view()
        .format()
        .unwrap()
        .find(|property| property.key() == key)
        .map(|property| property.to_string())
}

/// `key` of the level `level` in the list of the paragraph `at`.
fn of_level(file: &File, at: usize, level: u8, key: &str) -> Option<String> {
    let num = property(file, &format!("/body/p[{at}]"), "numId").unwrap();
    let definition =
        property(file, &format!("/numbering/num[@id={num}]"), "abstractNumId").unwrap();
    let path = format!("/numbering/abstractNum[@id={definition}]/level[@ilvl={level}]");
    property(file, &path, key)
}

fn list_of(file: &File, at: usize) -> Option<String> {
    property(file, &format!("/body/p[{at}]"), "numId")
}

#[test]
fn a_replay_keeps_the_levels_and_which_lists_belong_together() {
    let levels = [
        level(0, "upperRoman", "%1)", ""),
        level(
            1,
            "decimal",
            "%1.%2",
            r#"<w:lvlRestart w:val="0"/><w:isLgl/>"#,
        ),
        level(2, "bullet", "\u{2013}", ""),
    ];
    let restart = r#"<w:lvlOverride w:ilvl="0"><w:startOverride w:val="4"/></w:lvlOverride>"#;
    let file = document(
        &[
            paragraph("a", 7, 0),
            paragraph("b", 7, 1),
            paragraph("c", 8, 0),
            paragraph("d", 9, 2),
            paragraph("e", 7, 0),
        ]
        .concat(),
        &[
            definition(3, &levels.concat()),
            definition(5, &level(0, "decimal", "%1.", "")),
            instance(7, 3, ""),
            instance(8, 3, restart),
            instance(9, 3, ""),
            instance(11, 5, ""),
        ]
        .concat(),
        "",
    );
    let (copy, warnings) = round_trip(&file);
    assert_eq!(warnings, Vec::<String>::new());
    assert_eq!(list_of(&copy, 1), list_of(&copy, 5));
    assert_ne!(list_of(&copy, 1), list_of(&copy, 3));
    let nums = [1, 3, 4].map(|at| list_of(&copy, at).unwrap());
    let used = nums.each_ref().map(|num| {
        property(
            &copy,
            &format!("/numbering/num[@id={num}]"),
            "abstractNumId",
        )
    });
    // All three count on in one definition; only the second restarts it.
    assert!(used.iter().all(|other| *other == used[0]), "{used:?}");
    let starts = nums.each_ref().map(|num| {
        property(
            &copy,
            &format!("/numbering/num[@id={num}]"),
            "startOverride.0",
        )
    });
    assert_eq!(starts, [None, Some("4".to_owned()), None]);
    for (level, key, expected) in [
        (0, "format", Some("upperRoman")),
        (0, "lvlText", Some("%1)")),
        (1, "lvlRestart", Some("0")),
        (1, "isLgl", Some("true")),
        (1, "indent", Some("1440")),
        (2, "format", Some("bullet")),
        (2, "lvlText", Some("\u{2013}")),
    ] {
        let found = of_level(&copy, 1, level, key);
        assert_eq!(found.as_deref(), expected, "{level} {key}");
        assert_eq!(found, of_level(&file, 1, level, key), "{level} {key}");
    }
    // The unused definition stays behind.
    let count = |file: &File| file.query("abstractNum").unwrap().count();
    assert_eq!(count(&copy), count(&blank()) + 1);
}

#[test]
fn styles_and_table_cells_keep_their_lists() {
    let style = |id: &str, level: u8| {
        format!(
            r#"<w:style w:type="paragraph" w:styleId="{id}"><w:name w:val="{id}"/><w:pPr><w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style>"#
        )
    };
    let cell = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>{}</w:tc></w:tr></w:tbl>"#,
        paragraph("cell", 2, 0)
    );
    let heading =
        r#"<w:p><w:pPr><w:pStyle w:val="Chapter"/></w:pPr><w:r><w:t>one</w:t></w:r></w:p>"#;
    let levels = level(0, "decimal", "%1", "") + &level(1, "decimal", "%1.%2", "");
    let file = document(
        &format!("{heading}{cell}<w:p/>"),
        &[
            definition(1, &levels),
            definition(2, &level(0, "lowerLetter", "%1.", "")),
            instance(1, 1, ""),
            instance(2, 2, ""),
        ]
        .concat(),
        &(style("Chapter", 0) + &style("Heading2", 1)),
    );
    let (copy, warnings) = round_trip(&file);
    assert!(
        !warnings.iter().any(|text| text.contains("list")),
        "{warnings:?}"
    );
    let chapter = property(&copy, "/styles/Chapter", "numId");
    assert!(chapter.is_some());
    // A new document has this style without the list.
    assert_eq!(property(&copy, "/styles/Heading2", "numId"), chapter);
    assert_eq!(
        property(&copy, "/styles/Heading2", "numLevel").as_deref(),
        Some("1")
    );
    let cell = property(&copy, "/body/tbl[1]/tr[1]/tc[1]/p[1]", "numId");
    assert!(cell.is_some());
    assert_ne!(cell, chapter);
}

#[test]
fn a_replay_does_not_join_the_lists_of_a_document() {
    let numbering = definition(1, &level(0, "decimal", "%1.", "")) + &instance(1, 1, "");
    let file = document(&paragraph("a", 1, 0), &numbering, "");
    let dump = file.dump().unwrap();
    let once = replayed(dump.items(), &blank());
    let twice = replayed(dump.items(), &once);
    let (first, second) = (list_of(&twice, 1).unwrap(), list_of(&twice, 2).unwrap());
    assert_ne!(first, second);
    let of = |num: &str| {
        property(
            &twice,
            &format!("/numbering/num[@id={num}]"),
            "abstractNumId",
        )
    };
    assert_ne!(of(&first), of(&second));
    // Each replay is one undo step like any other batch.
    assert_eq!(list_of(&once, 1), Some(first));
}

#[test]
fn a_loss_is_reported_once_for_each_list() {
    let tabs = r#"<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:tabs><w:tab w:val="num" w:pos="1000"/></w:tabs><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>"#;
    let paragraphs: String = (0..20)
        .map(|at| paragraph("x", if at % 2 == 0 { 1 } else { 99 }, 0))
        .collect();
    let file = document(
        &paragraphs,
        &(definition(1, tabs) + &instance(1, 1, "")),
        "",
    );
    let (copy, warnings) = round_trip_lossy(&file);
    let lists: Vec<_> = warnings
        .iter()
        .filter(|text| text.contains("list"))
        .collect();
    assert_eq!(
        lists,
        [
            "dump dropped list 99, which the document does not define",
            "dump skipped tabs of the list definition at /numbering/abstractNum[1]",
        ]
    );
    assert_eq!(list_of(&copy, 2).as_deref(), Some("0"));
}

fn round_trip_lossy(file: &File) -> (File, Vec<String>) {
    let dump = file.dump().unwrap();
    let warnings = dump.warnings().iter();
    let warnings = warnings.map(|error| error.message().to_owned()).collect();
    (replayed(dump.items(), &blank()), warnings)
}

#[test]
fn an_instance_with_levels_of_its_own_gets_a_definition() {
    let own = |start: &str| {
        format!(
            r#"<w:lvlOverride w:ilvl="0">{start}<w:lvl w:ilvl="0"><w:start w:val="5"/><w:numFmt w:val="upperLetter"/><w:lvlText w:val="(%1)"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:lvlOverride>"#
        )
    };
    let levels = level(0, "decimal", "%1.", "") + &level(1, "lowerRoman", "%2", "");
    let file = document(
        &(paragraph("a", 1, 0) + &paragraph("b", 2, 0)),
        &[
            definition(1, &levels),
            definition(2, &levels),
            instance(1, 1, &own("")),
            instance(2, 2, &own(r#"<w:startOverride w:val="3"/>"#)),
        ]
        .concat(),
        "",
    );
    let (copy, warnings) = round_trip(&file);
    assert_eq!(warnings, Vec::<String>::new());
    for at in [1, 2] {
        assert_eq!(
            of_level(&copy, at, 0, "format").as_deref(),
            Some("upperLetter")
        );
        assert_eq!(of_level(&copy, at, 0, "lvlText").as_deref(), Some("(%1)"));
        assert_eq!(
            of_level(&copy, at, 1, "format").as_deref(),
            Some("lowerRoman")
        );
        // Word starts the own level where the definition starts.
        assert_eq!(of_level(&copy, at, 0, "start").as_deref(), Some("1"));
    }
    // A restart uses the start of the own level.
    let num = list_of(&copy, 2).unwrap();
    let start = property(
        &copy,
        &format!("/numbering/num[@id={num}]"),
        "startOverride.0",
    );
    assert_eq!(start.as_deref(), Some("5"));
}

#[test]
fn a_new_level_keeps_its_restart_and_legal_numbering() {
    let added = blank()
        .add(
            "/numbering",
            NewNode::wire("abstractNum")
                .with_props(props! { Key::wire("id") => 40 })
                .unwrap(),
        )
        .unwrap();
    let new = NewNode::wire("level").with_props(props! {
        Key::wire("ilvl") => 1,
        Key::wire("lvlRestart") => 0,
        Key::wire("isLgl") => true,
    });
    let file = added
        .file
        .add("/numbering/abstractNum[@id=40]", new.unwrap())
        .unwrap()
        .file;
    let level = "/numbering/abstractNum[@id=40]/level[@ilvl=1]";
    assert_eq!(property(&file, level, "lvlRestart").as_deref(), Some("0"));
    assert_eq!(property(&file, level, "isLgl").as_deref(), Some("true"));
}

/// A style without a level has the one that the definition links to it.
#[test]
fn a_style_takes_the_level_that_is_linked_to_it() {
    let style = |id: &str| {
        format!(
            r#"<w:style w:type="paragraph" w:styleId="{id}"><w:name w:val="{id}"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>"#
        )
    };
    let link = |id: &str| format!(r#"<w:pStyle w:val="{id}"/>"#);
    let levels = [
        level(0, "decimal", "%1", ""),
        level(1, "decimal", "%1.%2", &link("Part")),
        level(2, "decimal", "%1.%2.%3", &link("Heading3")),
    ];
    let file = document(
        "<w:p/>",
        &(definition(1, &levels.concat()) + &instance(1, 1, "")),
        &(style("Part") + &style("Heading3")),
    );
    let (copy, _) = round_trip(&file);
    for (path, level) in [("/styles/Part", "1"), ("/styles/Heading3", "2")] {
        assert_eq!(property(&copy, path, "numLevel").as_deref(), Some(level));
    }
}

/// The warnings of a dump about lists, for one paragraph in each definition.
fn list_warnings(definitions: &[String]) -> (File, Vec<String>) {
    let ids = 1..=u32::try_from(definitions.len()).unwrap();
    let paragraphs: String = ids.clone().map(|id| paragraph("a", id, 0)).collect();
    let mut numbering = definitions.concat();
    numbering.extend(ids.map(|id| instance(id, id, "")));
    let (copy, mut warnings) = round_trip(&document(&paragraphs, &numbering, ""));
    warnings.retain(|text| text.contains("list"));
    (copy, warnings)
}

/// No key states the text of a custom format, so the dump names it.
#[test]
fn a_custom_number_format_is_reported() {
    let zeros = |format: &str| {
        level(0, "decimal", "%1.", "").replace(r#"<w:numFmt w:val="decimal"/>"#, format)
    };
    let custom = r#"<w:numFmt w:val="custom" w:format="001, 002, 003, ..."/>"#;
    let choice = format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" Requires="w14">{custom}</mc:Choice><mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent>"#
    );
    let (copy, warnings) = list_warnings(&[
        definition(1, &zeros(custom)),
        definition(2, &zeros(&choice)),
        definition(3, &zeros(r#"<w:numFmt w:val="upperRoman"/>"#)),
    ]);
    assert_eq!(
        warnings,
        [1, 2].map(|at| format!(
            "dump skipped format of the list definition at /numbering/abstractNum[{at}]"
        ))
    );
    // Word numbers a custom format without its text like this one.
    for at in [1, 2] {
        assert_eq!(of_level(&copy, at, 0, "format").as_deref(), Some("decimal"));
    }
}

#[test]
fn a_font_that_a_level_cannot_be_given_is_reported() {
    let font = |id: u32, format: &str, fonts: &str| {
        let run = format!("</w:pPr><w:rPr><w:rFonts {fonts}/></w:rPr>");
        definition(id, &level(0, format, "%1", "").replace("</w:pPr>", &run))
    };
    let courier = r#"w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New""#;
    let (copy, warnings) = list_warnings(&[
        font(1, "chineseCounting", r#"w:eastAsia="SimHei""#),
        font(2, "decimal", r#"w:eastAsiaTheme="minorEastAsia""#),
        font(3, "decimal", r#"w:cs="Arial""#),
        font(4, "decimal", r#"w:cstheme="minorBidi""#),
        font(5, "decimal", r#"w:hint="eastAsia""#),
        font(6, "arabicAlpha", courier),
        // What Word writes for its own bullets.
        font(7, "bullet", &format!(r#"{courier} w:hint="default""#)),
        font(8, "decimal", r#"w:hint="default""#),
    ]);
    assert_eq!(
        warnings,
        [1, 2, 3, 4, 5, 6].map(|at| format!(
            "dump skipped font of the list definition at /numbering/abstractNum[{at}]"
        ))
    );
    let font = of_level(&copy, 7, 0, "font");
    assert_eq!(font.as_deref(), Some("Courier New"));
}

/// The indents of a style win over those of its list.
#[test]
fn a_built_in_style_with_a_list_keeps_its_indents() {
    let style = |id: &str, level: u8, indents: &str| {
        format!(
            r#"<w:style w:type="paragraph" w:styleId="{id}"><w:name w:val="{id}"/><w:pPr><w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="1"/></w:numPr>{indents}</w:pPr></w:style>"#
        )
    };
    let levels: String = (0..3).map(|at| level(at, "decimal", "%1", "")).collect();
    let file = document(
        "<w:p/>",
        &(definition(1, &levels) + &instance(1, 1, "")),
        &[
            style("Heading1", 0, ""),
            style("Heading2", 1, r#"<w:ind w:left="0" w:firstLine="300"/>"#),
            style("Heading3", 2, r#"<w:ind w:left="1500" w:hanging="700"/>"#),
            // A new document has these two with a left indent.
            style("TOC2", 0, ""),
            style("TOC3", 0, r#"<w:ind w:left="880"/>"#),
        ]
        .concat(),
    );
    let (copy, _) = round_trip(&file);
    for id in ["Heading1", "Heading2", "Heading3", "TOC2", "TOC3"] {
        let path = format!("/styles/{id}");
        assert!(property(&copy, &path, "numId").is_some(), "{id}");
        for key in ["leftIndent", "hangingIndent", "firstLineIndent"] {
            assert_eq!(
                property(&copy, &path, key),
                property(&file, &path, key),
                "{id} {key}"
            );
        }
    }
    assert_eq!(
        property(&copy, "/styles/Heading3", "leftIndent").as_deref(),
        Some("75pt")
    );
    // Only what differs is written.
    let dump = file.dump().unwrap();
    let written = |id: &str| {
        let path = format!("/styles/{id}");
        let item = dump
            .items()
            .iter()
            .find(|item| item.path.as_deref() == Some(&path));
        item.unwrap().props.as_ref().unwrap().iter().count()
    };
    assert_eq!([written("Heading1"), written("TOC3")], [2, 2]);
}

/// A new definition has nine levels, also where the source has fewer.
#[test]
fn a_level_that_the_list_does_not_define_numbers_nothing() {
    let levels = level(0, "decimal", "%1.", "") + &level(1, "decimal", "%2.", "");
    let file = document(
        &[
            paragraph("a", 1, 0),
            paragraph("b", 1, 4),
            paragraph("c", 1, 4),
            paragraph("d", 1, 1),
            paragraph("e", 1, 8),
        ]
        .concat(),
        &(definition(1, &levels) + &instance(1, 1, "")),
        "",
    );
    let (copy, mut warnings) = round_trip_lossy(&file);
    warnings.retain(|text| text.contains("list"));
    assert_eq!(
        warnings,
        ["dump dropped list 1 at level 4, 8, which it does not define"]
    );
    let numbers = [1, 2, 3, 4, 5].map(|at| list_of(&copy, at).unwrap());
    for at in [1, 2, 4] {
        assert_eq!(numbers[at], "0");
    }
    assert_ne!(numbers[0], "0");
    assert_eq!(numbers[0], numbers[3]);
}
