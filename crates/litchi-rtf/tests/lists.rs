use litchi_rtf::raw::Tree;
use litchi_rtf::{ListLevelType, write::Writer};

const SYNTHETIC: &str = r"{\rtf1\ansi\ansicpg1250
{\*\listtable
{\*\listpicture}
{\list\listtemplateid42\listhybrid
{\listlevel\levelnfc99\levelnfcn99\leveljc2\leveljcn2\levelfollow1\levelstartat3\levelspace120\levelindent360\levelpicture0\li360\fi-180\tx720\f2
{\leveltext\'02\'00.;}{\levelnumbers\'01;}}
{\listname N\'8a;}{\*\liststylename Style;}\spriority5\listid77}}
{\*\listoverridetable
{\listoverride\listid77\listoverridecount2
{\lfolevel\listoverridestartat\levelstartat9}
{\lfolevel\listoverrideformat}
\ls4}}
\pard\ls4\ilvl0 Body}";

#[test]
fn retains_and_resolves_extended_list_metadata() {
    let doc = Tree::parse(SYNTHETIC, litchi_rtf::read::OpenOptions::default()).unwrap();
    let table = doc.list_table();
    assert_eq!(table.picture_bullet_count, 1);
    let list = table.get(77).unwrap();
    assert_eq!(list.name, "NŠ");
    assert_eq!(list.style_name, "Style");
    assert_eq!(list.style_priority, Some(5));
    let level = &list.levels[0];
    assert_eq!(level.level_type, ListLevelType::Other(99));
    assert_eq!(level.number_text.as_bytes(), b"\0.");
    assert_eq!(level.number_positions.as_bytes(), b"\x01");
    assert_eq!(level.left_indent, Some(360));
    assert_eq!(level.first_line_indent, Some(-180));
    assert_eq!(level.tabs, [720]);
    assert_eq!(level.picture_index, Some(0));

    let list_override = doc.list_override_table().get(4).unwrap();
    assert_eq!(list_override.levels.len(), 2);
    assert_eq!(list_override.levels[0].start_at, Some(9));
    assert!(!list_override.levels[0].format_override);
    assert_eq!(list_override.levels[1].start_at, None);
    assert!(list_override.levels[1].format_override);

    let body = doc
        .blocks()
        .iter()
        .find(|block| block.text.contains("Body"))
        .unwrap();
    let (resolved_override, resolved_level, start_at) =
        doc.resolve_paragraph_list(&body.paragraph).unwrap();
    assert_eq!(resolved_override.index, 4);
    assert_eq!(resolved_level.level, 0);
    assert_eq!(start_at, Some(9));
}

#[test]
fn writer_round_trips_list_models_deterministically() {
    let doc = Tree::parse(SYNTHETIC, litchi_rtf::read::OpenOptions::default()).unwrap();
    let mut first = Vec::new();
    Writer::new(&mut first).write_document(&doc).unwrap();
    let reparsed = Tree::parse_bytes(&first, litchi_rtf::read::OpenOptions::default()).unwrap();
    assert_eq!(doc.list_table(), reparsed.list_table());
    assert_eq!(doc.list_override_table(), reparsed.list_override_table());

    let mut second = Vec::new();
    Writer::new(&mut second).write_document(&reparsed).unwrap();
    assert_eq!(first, second);
}

#[test]
fn rejects_malformed_list_roots_ids_and_overrides() {
    let malformed = [
        r"{\rtf1{\*\listtable}{\*\listtable}}",
        r"{\rtf1{\*\listoverridetable}{\*\listtable}}",
        r"{\rtf1 Body{\*\listtable}}",
        r"{\rtf1{\*\listtable{\list\listtemplateid1{\listlevel\levelnfc0{\leveltext\'01.;}{\levelnumbers;} }\listid1}{\list\listtemplateid2{\listlevel\levelnfc0{\leveltext\'01.;}{\levelnumbers;} }\listid1}}}",
        r"{\rtf1{\*\listtable{\list\listtemplateid1\listsimple\listhybrid{\listlevel\levelnfc0{\leveltext\'01.;}{\levelnumbers;} }\listid1}}}",
        r"{\rtf1{\*\listtable{\list\listtemplateid1{\listlevel\levelnfc0{\leveltext\'01.;}{\levelnumbers;} }\listid1}}{\*\listoverridetable{\listoverride\listid2\listoverridecount0\ls1}}}",
        r"{\rtf1{\*\listtable{\list\listtemplateid1{\listlevel\levelnfc0{\leveltext\'01.;}{\levelnumbers;} }\listid1}}{\*\listoverridetable{\listoverride\listid1\listoverridecount1\ls1}}}",
    ];
    for source in malformed {
        assert!(
            Tree::parse(source, litchi_rtf::read::OpenOptions::default()).is_err(),
            "accepted malformed RTF: {source}"
        );
    }
}

#[test]
fn parses_rare_libreoffice_list_fixtures() {
    let picture = Tree::parse_bytes(
        include_bytes!(
            "../../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/i120928.rtf"
        ),
        litchi_rtf::read::OpenOptions::default(),
    )
    .unwrap();
    assert!(picture.list_table().picture_bullet_count > 0);
    assert!(
        picture
            .list_table()
            .lists()
            .iter()
            .flat_map(|list| &list.levels)
            .any(|level| level.picture_index.is_some())
    );

    let style = Tree::parse_bytes(
        include_bytes!(
            "../../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/tdf125719_case_2.rtf"
        ),
        litchi_rtf::read::OpenOptions::default(),
    )
    .unwrap();
    assert!(
        style
            .list_table()
            .lists()
            .iter()
            .any(|list| !list.style_name.is_empty())
    );

    let starts = Tree::parse_bytes(
        include_bytes!(
            "../../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/num-override-start.rtf"
        ),
        litchi_rtf::read::OpenOptions::default(),
    )
    .unwrap();
    assert!(starts.list_override_table().overrides().iter().any(
        |entry| entry.levels.len() >= 2 && entry.levels[0].start_at != entry.levels[1].start_at
    ));
}

#[test]
fn canonical_bullet_spelling_survives_a_rewrite() {
    let input = include_bytes!(
        "../../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/tdf167569-2.rtf"
    );
    let doc = litchi_rtf::Package::from_bytes(input).unwrap();
    let mut output = Vec::new();
    Writer::new(&mut output).write_document(doc.raw()).unwrap();
    let reopened = litchi_rtf::Package::from_bytes(&output).unwrap();
    for list in doc.raw().list_table().lists() {
        let rewritten = reopened.raw().list_table().get(list.id).unwrap();
        for level in &list.levels {
            assert_eq!(
                level.number_text,
                rewritten.levels[usize::from(level.level)].number_text
            );
        }
    }
    assert!(String::from_utf8_lossy(&output).contains(r"\leveltext\'01\uc0\u8226 "));
}

#[test]
fn list_offsets_are_bytes_in_the_source_code_page() {
    let input = format!(
        r"{{\rtf1\ansi\ansicpg1251{{\*\listtable{{\list\listtemplateid1{{\listlevel\levelnfc0{{\leveltext\'80{}\'00;}}{{\levelnumbers\'80;}}}}\listid1}}}}\pard Body}}",
        "x".repeat(127)
    );
    let doc = litchi_rtf::Package::from_bytes(input.as_bytes()).unwrap();
    let mut output = Vec::new();
    Writer::new(&mut output).write_document(doc.raw()).unwrap();
    assert!(String::from_utf8_lossy(&output).contains(r"{\levelnumbers\'80;}"));
}
