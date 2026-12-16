//! Field instructions, bookmarks, tab stops and section page setup by
//! source splicing, and paragraph moves across section breaks.

use litchi_core::Position;
use litchi_rtf::edit::{Error, SectionValue};
use litchi_rtf::{Package, PageOrientation, SectionBreakType, TabAlignment, TabLeader, TabStop};

const PARTS: &[u8] = include_bytes!("../../../test-data/unified-ops/acceptance-fixtures/parts.rtf");

fn source() -> Package {
    Package::from_bytes(PARTS).unwrap()
}

fn bytes(package: &Package) -> String {
    String::from_utf8(package.to_bytes().unwrap()).unwrap()
}

/// The source with exactly one byte range replaced.
fn assert_one_splice(before: &str, after: &str, old: &str, new: &str) {
    assert_eq!(before.matches(old).count(), 1, "{old} occurs once");
    assert_eq!(after, before.replacen(old, new, 1));
}

#[test]
fn a_field_instruction_set_splices_the_fldinst_text_only() {
    let source = source();
    let toc = source
        .fields()
        .iter()
        .position(|field| field.instruction.trim_start().starts_with("TOC"))
        .unwrap();
    let mut edit = source.edit();
    edit.set_field_instruction(toc, r#"TOC \o "1-2" \h"#)
        .unwrap();
    let commit = edit.commit().unwrap();
    let after = commit.package();
    assert_eq!(after.fields()[toc].instruction.trim(), r#"TOC \o "1-2" \h"#);
    assert_eq!(after.fields()[toc].result, source.fields()[toc].result);
    assert_one_splice(
        &bytes(&source),
        &bytes(after),
        r#"{ TOC \\o "1-3" \\h \\z }"#,
        r#"{ TOC \\o "1-2" \\h }"#,
    );
    // The patch replays durably.
    let limits = litchi_core::patch::PatchLimits::new(
        litchi_core::patch::BlobLimits::new(0, 0, 0),
        1024 * 1024,
        8,
        8,
        64 * 1024,
        256 * 1024,
    );
    let durable = commit.patch().to_durable(limits).unwrap();
    let replayed = source.apply_durable(&durable).unwrap().into_package();
    assert_eq!(bytes(&replayed), bytes(after));
}

#[test]
fn a_bookmark_renames_both_ends_and_removal_keeps_its_text() {
    let source = source();
    let mut edit = source.edit();
    edit.rename_bookmark(0, "Opening").unwrap();
    edit.remove_bookmark(1).unwrap();
    let after = edit.commit().unwrap().into_package();
    let names: Vec<_> = after
        .raw()
        .bookmarks()
        .bookmarks()
        .iter()
        .map(|bookmark| bookmark.name.to_string())
        .collect();
    assert_eq!(names, ["Opening"]);
    assert_eq!(after.text(), source.text());
    let text = bytes(&after);
    assert!(text.contains(r"{\*\bkmkstart Opening}Intro{\*\bkmkend Opening}"));
    assert!(!text.contains("Second}"));
    assert!(text.contains(r"\pard\plain Second paragraph\par"));
}

#[test]
fn an_inserted_bookmark_reads_back_at_its_paragraph() {
    let source = source();
    let mut edit = source.edit();
    edit.insert_bookmark(1, "Pages").unwrap();
    let after = edit.commit().unwrap().into_package();
    let table = after.raw().bookmarks();
    assert!(table.contains("Pages"));
    assert!(bytes(&after).contains(r"\pard\plain {\*\bkmkstart Pages}{\*\bkmkend Pages}Page "));
    let mut edit = source.edit();
    assert!(edit.insert_bookmark(1, "Intro").is_err(), "duplicate name");
    assert!(edit.insert_bookmark(1, "a{b").is_err(), "brace in name");
}

#[test]
fn tab_stops_are_replaced_in_place_and_removed() {
    let source = source();
    let stops = [
        TabStop {
            position: 720,
            alignment: TabAlignment::Center,
            leader: TabLeader::None,
        },
        TabStop {
            position: 2880,
            alignment: TabAlignment::Decimal,
            leader: TabLeader::Hyphen,
        },
    ];
    let mut edit = source.edit();
    edit.set_paragraph_tab_stops(0, &stops).unwrap();
    let after = edit.commit().unwrap().into_package();
    let first = after.body().paragraphs().next().unwrap();
    assert_eq!(first.format().tab_stops(), stops);
    assert_one_splice(
        &bytes(&source),
        &bytes(&after),
        r"\tx1440\tqr\tldot\tx5760 ",
        r"\tqc\tx720\tqdec\tlhyph\tx2880 ",
    );
    let mut edit = after.edit();
    edit.set_paragraph_tab_stops(0, &[]).unwrap();
    let cleared = edit.commit().unwrap().into_package();
    assert!(
        cleared
            .body()
            .paragraphs()
            .next()
            .unwrap()
            .format()
            .tab_stops()
            .is_empty()
    );
    assert!(bytes(&cleared).contains(r"\pard\plain{\*\bkmkstart Intro}"));
    // A paragraph without stops gains them after its paragraph reset.
    let mut edit = source.edit();
    edit.set_paragraph_tab_stops(1, &stops[..1]).unwrap();
    let added = edit.commit().unwrap().into_package();
    assert_eq!(
        added
            .body()
            .paragraphs()
            .nth(1)
            .unwrap()
            .format()
            .tab_stops(),
        &stops[..1]
    );
}

#[test]
fn section_values_replace_and_insert_controls() {
    let source = source();
    let mut edit = source.edit();
    edit.set_section_values(
        1,
        &[
            SectionValue::BreakType(SectionBreakType::Page),
            SectionValue::Orientation(PageOrientation::Portrait),
            SectionValue::PageWidth(12240),
            SectionValue::PageHeight(15840),
            SectionValue::Columns(1),
            SectionValue::MarginLeft(1800),
        ],
    )
    .unwrap();
    let after = edit.commit().unwrap().into_package();
    let section = &after.sections()[1].properties;
    assert_eq!(section.break_type, SectionBreakType::Page);
    assert_eq!(section.orientation, PageOrientation::Portrait);
    assert_eq!(section.page_width, 12240);
    assert_eq!(section.columns.count, 1);
    assert_eq!(section.margin_left, 1800);
    assert_eq!(
        format!("{:?}", after.sections()[0]),
        format!("{:?}", source.sections()[0])
    );
    assert!(bytes(&after).contains(
        r"\sect\sectd\marglsxn1800\sbkpage\pgwsxn12240\pghsxn15840\cols1\colsx720\linebetcol"
    ));
    let mut edit = source.edit();
    assert!(
        edit.set_section_values(2, &[SectionValue::Columns(2)])
            .is_err()
    );
    assert!(
        edit.set_section_values(0, &[SectionValue::Columns(0)])
            .is_err()
    );
}

#[test]
fn marks_and_body_work_do_not_mix() {
    let source = source();
    let mut edit = source.edit();
    edit.remove_paragraph(Position::new(1)).unwrap();
    assert!(matches!(
        edit.set_field_instruction(0, "PAGE"),
        Err(Error::Refused(refusal)) if refusal.kind() == litchi_core::edit::RefusalKind::UnsupportedOperation && refusal.reason() == "body splices and retained-destination edits cannot compose safely"
    ));
    let mut edit = source.edit();
    edit.rename_bookmark(0, "A").unwrap();
    assert!(matches!(
        edit.rename_bookmark(0, "B"),
        Err(Error::Conflict { .. })
    ));
}

/// A paragraph moves across a section break, which keeps its place, and moves
/// back byte-exactly.
#[test]
fn a_paragraph_moves_across_a_section_break_and_back() {
    let rtf = "{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Times;}}\\sectd\r\n\
\\pard\\plain One\\par\r\n\
\\pard\\plain Two\\par\r\n\
\\sect\\sectd\\sbknone\\cols2\r\n\
\\pard\\plain Three\\par\r\n}";
    let source = Package::parse(rtf).unwrap();
    assert_eq!(source.sections().len(), 2);
    let mut edit = source.edit();
    edit.move_paragraph(Position::new(0), Position::new(2))
        .unwrap();
    let moved = edit.commit().unwrap().into_package();
    let texts: Vec<_> = moved.body().paragraphs().map(|p| p.to_text()).collect();
    assert_eq!(texts, ["Two", "Three", "One"]);
    assert_eq!(moved.sections().len(), 2);
    let mut edit = moved.edit();
    edit.move_paragraph(Position::new(2), Position::new(0))
        .unwrap();
    let back = edit.commit().unwrap().into_package();
    assert_eq!(back.to_bytes().unwrap(), rtf.as_bytes());
    let mut edit = source.edit();
    edit.remove_paragraph(Position::new(0)).unwrap();
    let removed = edit.commit().unwrap().into_package();
    assert_eq!(removed.sections().len(), 2);
    // Removing a section's only paragraph would change how the section
    // reads, which is refused.
    let mut edit = source.edit();
    edit.remove_paragraph(Position::new(2)).unwrap();
    assert!(
        matches!(edit.commit(), Err(Error::Refused(refusal)) if refusal.kind() == litchi_core::edit::RefusalKind::UnsupportedContent)
    );
}

#[test]
fn section_numbering_replaces_one_family_and_leaves_destinations_intact() {
    let source = Package::from_bytes(
        br"{\rtf1\ansi\sectd\cols2\linebetcol\pgndbnum\pgncont\pgnstarts3\ltrsect{\*\vendor\pgndec\pgnstarts9}\pard x\par}",
    ).unwrap();
    let mut edit = source.edit();
    edit.set_section_values(
        0,
        &[
            SectionValue::PageStart(7),
            SectionValue::PageNumberFormat(litchi_rtf::PageNumberFormat::LowerRoman),
            SectionValue::ColumnSeparator(false),
            SectionValue::Direction(litchi_rtf::TextDirection::RightToLeft),
        ],
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    assert_one_splice(
        &bytes(&source),
        &bytes(commit.package()),
        r"\linebetcol\pgndbnum\pgncont\pgnstarts3\ltrsect",
        r"\pgnlcrm\pgnrestart\pgnstarts7\rtlsect",
    );
    assert!(
        source
            .edit()
            .set_section_values(0, &[SectionValue::PageStart(0)])
            .is_err()
    );
}

#[test]
fn flat_row_and_cell_splices_preserve_exact_height_mode_and_siblings() {
    use litchi_rtf::edit::RowPatch;
    use litchi_rtf::table::TableCellVerticalAlignment;
    let package = Package::from_bytes(br"{\rtf1\ansi\trowd\trhdr\trrh-240\cellx1000\clvertalt\cellx2000\pard\intbl a\cell b\cell\row}").unwrap();
    let mut edit = package.edit();
    edit.set_row_layout(
        0,
        0,
        RowPatch {
            header: Some(false),
            keep_together: Some(true),
            height: Some(360),
        },
    )
    .unwrap();
    edit.set_cell_alignment(0, 0, 1, TableCellVerticalAlignment::Center)
        .unwrap();
    let commit = edit.commit().unwrap();
    assert_one_splice(
        &bytes(&package),
        &bytes(commit.package()),
        r"\trhdr\trrh-240\cellx1000\clvertalt",
        r"\trkeep\trrh-360\cellx1000\clvertalc",
    );
}

#[test]
fn field_lock_and_link_choose_one_of_two_identical_instructions() {
    use litchi_rtf::edit::HyperlinkPatch;
    let field = r#"{\field{\*\fldinst HYPERLINK "old"}{\fldrslt{\b label}}}"#;
    let before = format!(r"{{\rtf1\ansi\pard one{field} two{field}\par}}");
    let package = Package::from_bytes(before.as_bytes()).unwrap();
    let mut edit = package.edit();
    edit.set_field_lock(1, true).unwrap();
    edit.set_hyperlink(
        1,
        HyperlinkPatch {
            url: Some("new"),
            ..Default::default()
        },
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    let bytes = bytes(commit.package());
    assert_eq!(
        bytes,
        format!(
            r#"{{\rtf1\ansi\pard one{field} two{{\field\fldlock{{\*\fldinst HYPERLINK "new"}}{{\fldrslt{{\b label}}}}}}\par}}"#
        )
    );
}

#[test]
fn opaque_instruction_content_cannot_be_rewritten() {
    use litchi_rtf::edit::HyperlinkPatch;
    for extra in [
        r"\future42",
        r"{\*\private}",
        r"{\b }",
        r"{\*\vendor\bin3 {}x}",
    ] {
        let before = format!(
            r#"{{\rtf1\ansi\pard click{{\field{{\*\fldinst HYPERLINK "old"{extra}}}{{\fldrslt label}}}}\par}}"#
        );
        let package = Package::from_bytes(before.as_bytes()).unwrap();
        let mut edit = package.edit();
        edit.set_hyperlink(
            0,
            HyperlinkPatch {
                url: Some("new"),
                ..Default::default()
            },
        )
        .unwrap();
        assert!(matches!(edit.commit(), Err(Error::Refused(_))), "{extra}");
        assert_eq!(bytes(&package), before);
    }
}

#[test]
fn layout_and_field_changes_share_a_durable_mark_patch() {
    use litchi_rtf::edit::{HyperlinkPatch, RowPatch};
    use litchi_rtf::table::TableCellVerticalAlignment;
    let input = br#"{\rtf1\ansi\sectd\cols2\pard Start{\field{\*\fldinst HYPERLINK "old"}{\fldrslt label}}{\pict\pngblip\picw1\pich1 89504e470d0a1a0a0000000d49484452}end\par
\trowd\cellx1440\cellx2880\pard\intbl One\cell Two\cell\row
\pard Tail\par}"#;
    let file = Package::from_bytes(input).unwrap();
    let mut edit = file.edit();
    edit.set_section_values(
        0,
        &[
            SectionValue::ColumnSeparator(true),
            SectionValue::PageStart(4),
            SectionValue::Direction(litchi_rtf::TextDirection::RightToLeft),
            SectionValue::PageNumberFormat(litchi_rtf::PageNumberFormat::UpperRoman),
        ],
    )
    .unwrap();
    edit.set_row_layout(
        0,
        0,
        RowPatch {
            header: Some(true),
            keep_together: Some(true),
            height: Some(720),
        },
    )
    .unwrap();
    edit.set_cell_alignment(0, 0, 1, TableCellVerticalAlignment::Bottom)
        .unwrap();
    edit.set_picture_extent(0, Some(2880), Some(1440)).unwrap();
    edit.set_field_lock(0, true).unwrap();
    edit.set_hyperlink(
        0,
        HyperlinkPatch {
            url: Some("https://example.org"),
            anchor: Some("Intro"),
            tooltip: Some("Tips"),
            target_frame: Some("_blank"),
        },
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    let limits = litchi_core::patch::PatchLimits::new(
        litchi_core::patch::BlobLimits::new(0, 0, 0),
        1024 * 1024,
        8,
        8,
        64 * 1024,
        256 * 1024,
    );
    let durable = commit.patch().to_durable(limits).unwrap();
    let replayed = file.apply_durable(&durable).unwrap().into_package();
    assert_eq!(bytes(&replayed), bytes(commit.package()));
    assert!(bytes(&replayed).contains(r#"\pict\picwgoal2880\pichgoal1440\pngblip"#));
    assert!(bytes(&replayed).contains(r#"\\o "Tips"}"#));
    assert!(bytes(&replayed).contains(r#"\fldlock"#));
}

#[test]
fn section_and_table_controls_used_as_unicode_fallback_are_opaque() {
    for fallback in [
        r"\uc1\u945\linebetcol",
        r"\uc2\u945?\linebetcol",
        r"\uc2\u945\'3f\linebetcol",
        r"\uc2\u945\linebetcol\i",
        r"\uc2\u945\bin2 {}\linebetcol",
        r"\uc2\u945\uc0\linebetcol",
        r"\uc1\u945\u946?\linebetcol",
        r"\uc2{\uc0\u945}\u946?\linebetcol",
        r"\uc1\u-10179?\u-8704\linebetcol",
    ] {
        let before = format!(r"{{\rtf1\ansi\sectd\cols2\pard {fallback}\pard Y\par}}");
        let source = Package::parse(&before).unwrap();
        assert!(
            !source.sections()[0].properties.columns.separator,
            "{fallback}"
        );
        for on in [false, true] {
            let mut edit = source.edit();
            edit.set_section_values(0, &[SectionValue::ColumnSeparator(on)])
                .unwrap();
            let commit = edit.commit().unwrap();
            let expected = if on {
                before.replace(r"\sectd", r"\sectd\linebetcol")
            } else {
                before.clone()
            };
            assert_eq!(bytes(commit.package()), expected, "{fallback}");
        }
    }
    let source =
        Package::parse(r"{\rtf1\ansi\sectd\cols2\pard\uc0\u945\linebetcol\pard Y\par}").unwrap();
    let mut edit = source.edit();
    edit.set_section_values(0, &[SectionValue::ColumnSeparator(false)])
        .unwrap();
    assert!(!bytes(edit.commit().unwrap().package()).contains(r"\linebetcol"));

    let source =
        Package::parse(r"{\rtf1\ansi\pard\uc1\u945\trowd\trowd\cellx900\pard\intbl Row\cell\row}")
            .unwrap();
    let mut edit = source.edit();
    edit.set_row_layout(
        0,
        0,
        litchi_rtf::edit::RowPatch {
            header: Some(true),
            ..Default::default()
        },
    )
    .unwrap();
    assert!(bytes(edit.commit().unwrap().package()).contains(r"\u945\trowd\trowd\trhdr"));
}

#[test]
fn instruction_splice_cannot_swallow_a_fallback_control() {
    let source = Package::parse(
        r"{\rtf1\ansi\pard A{\field{\*\fldinst HYPERLINK X\u945\b}{\fldrslt Label}}\par}",
    )
    .unwrap();
    let mut edit = source.edit();
    edit.set_field_instruction(0, "PAGE").unwrap();
    assert!(matches!(edit.commit(), Err(Error::Refused(_))));
}

#[test]
fn a_destination_replacement_owns_all_of_its_unicode_sequences() {
    for name in [
        r"caf\u233\'e9",
        r"caf\u233?",
        r"c\u97af\u233\'e9",
        r"\u65A",
        r"\u66B\u67C",
        r"\u65\'41\'42",
    ] {
        let input = format!(
            r#"{{\rtf1\ansi\ansicpg1252\pard X{{\*\bkmkstart {name}}}Label{{\*\bkmkend {name}}}{{\field{{\*\fldinst HYPERLINK "https://example.org/{name}"}}{{\fldrslt Label}}}}Y\par}}"#
        );
        let source = Package::parse(&input).unwrap();
        let mut edit = source.edit();
        edit.rename_bookmark(0, "NewName").unwrap();
        edit.set_field_instruction(0, r#"HYPERLINK "https://new.example/test""#)
            .unwrap();
        let result = edit.commit().unwrap();
        let after = result.package();
        let expected = input.replacen(name, "NewName", 2).replace(
            &format!(r#"HYPERLINK "https://example.org/{name}""#),
            r#"{ HYPERLINK "https://new.example/test" }"#,
        );
        assert_eq!(bytes(after), expected, "{name}");
        let reopened = Package::parse(&bytes(after)).unwrap();
        assert!(reopened.raw().bookmarks().contains("NewName"));
        assert_eq!(
            reopened.fields()[0].hyperlink().unwrap().external_target(),
            Some("https://new.example/test")
        );
        assert_eq!(reopened.fields()[0].result, "Label");
        assert_eq!(
            bytes(
                &after
                    .apply(&result.patch().inverse())
                    .unwrap()
                    .into_package()
            ),
            input
        );
    }
}

#[test]
fn complete_unicode_replacements_do_not_discard_opaque_siblings() {
    for extra in [r"\bin3 xyz", r"{\*\vendor\bin3 xyz}", r"\unknown42"] {
        let input = format!(
            r#"{{\rtf1\ansi\pard X{{\field{{\*\fldinst HYPERLINK "caf\u233?"{extra}}}{{\fldrslt Label}}}}Y\par}}"#
        );
        let source = Package::parse(&input).unwrap();
        let mut edit = source.edit();
        edit.set_field_instruction(0, "PAGE").unwrap();
        assert!(matches!(edit.commit(), Err(Error::Refused(_))), "{extra}");
        assert_eq!(bytes(&source), input);
    }
}

#[test]
fn skipped_destinations_cannot_supply_a_field_or_bookmark_endpoint() {
    for prefix in [r"\u80?", r"\u80\'50", r"\u80\'3f", r"\u80P", "P"] {
        let vendor = format!(
            r"{{\*\vendor{{\b{{\field{{\*\fldinst {prefix}AGE}}{{\fldrslt Hidden}}}}{{\*\bkmkstart {prefix}AGE}}{{\*\bkmkend {prefix}AGE}}}}}}"
        );
        let start = r"{\*\bkmkstart PAGE}";
        let end = r"{\*\bkmkend PAGE}";
        let field = r"{\field{\*\fldinst PAGE}{\fldrslt Label}}";
        let input =
            format!(r"{{\rtf1\ansi\pard X{vendor}{start}A{vendor}B{end}Y{field}Z{field}\par}}");
        let package = Package::parse(&input).unwrap();
        for instruction in ["PAGE", "DATE"] {
            let mut edit = package.edit();
            edit.rename_bookmark(0, "NewName").unwrap();
            edit.set_field_instruction(1, instruction).unwrap();
            let after = edit.commit().unwrap().into_package();
            let expected = format!(
                r"{{\rtf1\ansi\pard X{vendor}{{\*\bkmkstart NewName}}A{vendor}B{{\*\bkmkend NewName}}Y{field}Z{{\field{{\*\fldinst {{ {instruction} }}}}{{\fldrslt Label}}}}\par}}"
            );
            assert_eq!(bytes(&after), expected);
            let reopened = Package::parse(&expected).unwrap();
            assert_eq!(
                reopened.raw().bookmarks().get("NewName").unwrap().content,
                "AB"
            );
            assert_eq!(reopened.fields()[0].instruction, "PAGE");
            assert_eq!(reopened.fields()[1].instruction.trim(), instruction);
        }
    }
}

#[test]
fn hidden_bookmark_end_does_not_close_a_visible_range_or_get_removed() {
    let hidden = r"{\*\vendor{\*\bkmkend \u80?AGE}}";
    let input =
        format!(r"{{\rtf1\ansi\pard X{{\*\bkmkstart PAGE}}A{hidden}B{{\*\bkmkend PAGE}}Y\par}}");
    let package = Package::parse(&input).unwrap();
    let mut edit = package.edit();
    edit.remove_bookmark(0).unwrap();
    assert_eq!(
        bytes(edit.commit().unwrap().package()),
        format!(r"{{\rtf1\ansi\pard XA{hidden}BY\par}}")
    );
}

#[test]
fn significant_instruction_spaces_survive_an_opaque_lookalike() {
    let input = r#"{\rtf1\ansi\pard X{\*\vendor{\field{\*\fldinst HYPERLINK "a\u32?b"}{\fldrslt Hidden}}}{\field{\*\fldinst HYPERLINK "a b"}{\fldrslt Label}}Y\par}"#;
    let file = Package::parse(input).unwrap();
    let mut edit = file.edit();
    edit.set_field_instruction(0, r#"HYPERLINK "a  b""#)
        .unwrap();
    let after = edit.commit().unwrap().into_package();
    assert_one_splice(
        input,
        &bytes(&after),
        r#"HYPERLINK "a b""#,
        r#"{ HYPERLINK "a  b" }"#,
    );
    assert_eq!(
        after.fields()[0].hyperlink().unwrap().external_target(),
        Some("a  b")
    );
}

#[test]
fn field_destinations_are_only_visible_under_their_owner() {
    let field = r"{\field{\*\fldinst PAGE}{\fldrslt Label}}";
    let fake = r"{\field{\*\fldinst \u80?AGE}{\fldrslt Hidden}}";
    for destination in [r"\*\fldinst", r"\*\fldrslt", r"\info", r"\pict"] {
        let ignored = format!(r"{{{destination}{fake}{{\*\vendor{{\*\bkmkend \u80?AGE}}}}}}");
        let input = format!(
            r"{{\rtf1\ansi\pard X{{\*\bkmkstart PAGE}}A{ignored}B{{\*\bkmkend PAGE}}Y{field}\par}}"
        );
        let package = Package::parse(&input).unwrap();
        let mut edit = package.edit();
        edit.rename_bookmark(0, "NewName").unwrap();
        edit.set_field_instruction(0, "DATE").unwrap();
        let after = edit.commit().unwrap().into_package();
        let expected = format!(
            r"{{\rtf1\ansi\pard X{{\*\bkmkstart NewName}}A{ignored}B{{\*\bkmkend NewName}}Y{{\field{{\*\fldinst {{ DATE }}}}{{\fldrslt Label}}}}\par}}"
        );
        assert_eq!(bytes(&after), expected);
    }
}

#[test]
fn only_body_bookmarks_have_body_offsets_but_header_fields_remain_editable() {
    let header = r"{\header{\*\bkmkend \u80?AGE}{\field{\*\fldinst PAGE}{\fldrslt Head}}}";
    let input =
        format!(r"{{\rtf1\ansi\pard X{{\*\bkmkstart PAGE}}A{header}B{{\*\bkmkend PAGE}}Y\par}}");
    let package = Package::parse(&input).unwrap();
    let mut edit = package.edit();
    edit.set_field_instruction(0, "DATE").unwrap();
    edit.rename_bookmark(0, "NewName").unwrap();
    let result = edit.commit().unwrap();
    let expected = input
        .replace(r"\bkmkstart PAGE", r"\bkmkstart NewName")
        .replace(r"\bkmkend PAGE", r"\bkmkend NewName")
        .replace(r"\fldinst PAGE", r"\fldinst { DATE }");
    assert_eq!(bytes(result.package()), expected);
}

#[test]
fn unicode_alternate_ignores_fields_and_bookmarks_in_the_ansi_branch() {
    let fallback = r"{\field{\*\fldinst \u80?AGE}{\fldrslt Hidden}}{\*\bkmkend \u80?AGE}";
    let input = format!(
        r"{{\rtf1\ansi\pard X{{\*\bkmkstart PAGE}}A{{\upr{{{fallback}}}{{\*\ud Z}}}}B{{\*\bkmkend PAGE}}Y{{\field{{\*\fldinst PAGE}}{{\fldrslt Label}}}}\par}}"
    );
    let package = Package::parse(&input).unwrap();
    let mut edit = package.edit();
    edit.set_field_instruction(0, "DATE").unwrap();
    edit.rename_bookmark(0, "NewName").unwrap();
    let expected = input
        .replace(r"\bkmkstart PAGE", r"\bkmkstart NewName")
        .replace(r"\bkmkend PAGE", r"\bkmkend NewName")
        .replace(r"\fldinst PAGE", r"\fldinst { DATE }");
    assert_eq!(bytes(edit.commit().unwrap().package()), expected);
}

#[test]
fn embedded_results_do_not_own_the_following_body_field() {
    let field = r"{\field{\*\fldinst PAGE}{\fldrslt Two}}";
    for code in ["PAGE", r"\u80?AGE"] {
        let embedded = format!(r"{{\field{{\*\fldinst {code}}}{{\fldrslt One}}}}");
        for wrapper in [
            r"{\object\objemb{\*\objdata 00}{\result @}}",
            r"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 1}}}{\shprslt @}}",
            r"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt @}}}",
            r"{\object\objemb{\*\objdata 00}{\result {\b @}}}",
        ] {
            let result = wrapper.replace('@', &embedded);
            let input = format!(r"{{\rtf1\ansi\pard A{result} B{field}C\par}}");
            let source = Package::parse(&input).unwrap();
            assert_eq!(source.fields().len(), 1);
            let mut edit = source.edit();
            edit.set_field_instruction(0, "DATE").unwrap();
            let after = edit.commit().unwrap().into_package();
            assert_eq!(
                bytes(&after),
                input.replace(field, r"{\field{\*\fldinst { DATE }}{\fldrslt Two}}")
            );
            assert_eq!(after.fields()[0].instruction.trim(), "DATE");
        }
    }
}

#[test]
fn renaming_unicode_bookmarks_preserves_public_and_column_controls() {
    for (flags, public, first, last) in [
        (r"\bkmkpub", true, None, None),
        (r"\bkmkcolf0\bkmkcoll1", false, Some(0), Some(1)),
        (r"\bkmkpub\bkmkcolf1\bkmkcoll2", true, Some(1), Some(2)),
    ] {
        for (prefix, spelling) in [
            ("", r"\u77?ark"),
            (r"\uc0", r"\u77 ark"),
            (r"\uc2", r"\u77??ark"),
        ] {
            let input = format!(
                r"{{\rtf1\ansi\pard X{{\*\bkmkstart{flags}{prefix} {spelling}}}ABC{{\*\bkmkend{prefix} {spelling}}}Y\par}}"
            );
            let source = Package::parse(&input).unwrap();
            let mut edit = source.edit();
            edit.rename_bookmark(0, "Next").unwrap();
            let result = edit.commit().unwrap();
            let output = bytes(result.package());
            assert_eq!(output, input.replace(spelling, "Next"));
            let reopened = Package::parse(&output).unwrap();
            let bookmark = reopened.raw().bookmarks().get("Next").unwrap();
            assert_eq!(
                (
                    bookmark.is_public,
                    bookmark.first_column,
                    bookmark.last_column
                ),
                (public, first, last)
            );
            assert_eq!(bookmark.content, "ABC");
        }
    }
}

#[test]
fn mixed_bookmark_spellings_are_paired_even_at_the_end_of_the_file() {
    for (page, unicode, encoded) in [
        (1252, r"X\u8364?", r"X\'80"),
        (1252, r"X\u8212?", r"X\'97"),
        (1251, r"X\u1040?", r"X\'c0"),
        (932, r"X\u12354?", r"X\'82\'a0"),
        (1252, r"X\u160?", r"X\~"),
    ] {
        for (start, end) in [(unicode, encoded), (encoded, unicode)] {
            for tail in ["", r"Y\par"] {
                let input = format!(
                    r"{{\rtf1\ansi\ansicpg{page}\pard A{{\*\bkmkstart {start}}}ABC{{\*\bkmkend {end}}}{tail}}}"
                );
                let package = Package::parse(&input).unwrap();
                let mut edit = package.edit();
                edit.rename_bookmark(0, "Next").unwrap();
                let after = edit.commit().unwrap().into_package();
                assert_eq!(
                    bytes(&after),
                    input.replace(start, "Next").replace(end, "Next")
                );
                assert_eq!(after.raw().bookmarks().get("Next").unwrap().content, "ABC");
                let mut remove = package.edit();
                remove.remove_bookmark(0).unwrap();
                assert_eq!(
                    bytes(remove.commit().unwrap().package()),
                    format!(r"{{\rtf1\ansi\ansicpg{page}\pard AABC{tail}}}")
                );
            }
        }
    }
}

#[test]
fn selected_font_and_scoped_code_pages_apply_to_bookmark_ends() {
    for (charset, encoded, unicode) in [(204, r"\'c0", r"\u1040?"), (128, r"\'82\'a0", r"\u12354?")]
    {
        let header = format!(
            r"\ansi\ansicpg1252{{\fonttbl{{\f0\fnil\fcharset0 Arial;}}{{\f1\fnil\fcharset{charset} Other;}}}}"
        );
        let input = format!(
            r"{{\rtf1{header}\pard A{{\*\bkmkstart X{unicode}}}ABC{{\f1{{\*\bkmkend X{encoded}}}}}}}"
        );
        let package = Package::parse(&input).unwrap();
        let mut edit = package.edit();
        edit.rename_bookmark(0, "Next").unwrap();
        let after = edit.commit().unwrap().into_package();
        assert_eq!(
            bytes(&after),
            input
                .replace(&format!("X{unicode}"), "Next")
                .replace(&format!("X{encoded}"), "Next")
        );
    }
}

#[test]
fn ambiguous_or_unmatched_explicit_bookmark_ends_refuse_the_edit() {
    for ends in [
        r"{\*\bkmkend Other}",
        r"{\*\bkmkend X\'80}{\*\bkmkend X\u8364?}",
    ] {
        let input = format!(r"{{\rtf1\ansi\ansicpg1252\pard A{{\*\bkmkstart X\u8364?}}ABC{ends}}}");
        let package = Package::parse(&input).unwrap();
        let mut edit = package.edit();
        edit.rename_bookmark(0, "Next").unwrap();
        assert!(matches!(edit.commit(), Err(Error::Refused(_))));
        assert_eq!(bytes(&package), input);
    }
}

#[test]
fn encoding_selectors_in_an_opaque_sibling_do_not_change_bookmark_matching() {
    for control in [r"\ansicpg99999", r"\f-1", r"\deff-2", r"\ansicpg1251"] {
        let vendor = format!(r"{{\*\vendor{control}{{\*\bkmkend X\u8364?}}}}");
        let input = format!(
            r"{{\rtf1\ansi\ansicpg1252\pard A{{\*\bkmkstart X\u8364?}}B{vendor}C{{\*\bkmkend X\'80}}}}"
        );
        let source = Package::parse(&input).unwrap();
        let mut edit = source.edit();
        edit.rename_bookmark(0, "Next").unwrap();
        assert_eq!(
            bytes(edit.commit().unwrap().package()),
            format!(
                r"{{\rtf1\ansi\ansicpg1252\pard A{{\*\bkmkstart Next}}B{vendor}C{{\*\bkmkend Next}}}}"
            )
        );
    }
}

#[test]
fn a_competing_bookmark_endpoint_in_an_imported_destination_is_ambiguous() {
    for wrapper in [
        r"{\info{\title @}}",
        r"{\object\objemb{\*\objdata 00}{\result @}}",
        r"{\*\shpinst @}",
        r"{\field{\*\fldinst PAGE}{\fldrslt @}}",
        r"{\*\fldinst @}",
        r"{\pict @}",
    ] {
        let other = wrapper.replace('@', r"{\*\bkmkend M\u97?rk}");
        let input =
            format!(r"{{\rtf1\ansi\pard A{{\*\bkmkstart Mark}}B{other}C{{\*\bkmkend Mark}}D\par}}");
        let package = Package::parse(&input).unwrap();
        let mut edit = package.edit();
        edit.rename_bookmark(0, "Fresh").unwrap();
        assert!(matches!(edit.commit(), Err(Error::Refused(_))), "{wrapper}");
        assert_eq!(bytes(&package), input);
    }
}

#[test]
fn an_implicit_end_cannot_prove_that_a_rename_survives_reopen() {
    for suffix in [
        "",
        r"{\*\bkmkstart Other}Y{\*\bkmkend Other}",
        r"{\*\vendor{\*\bkmkend Name}}",
    ] {
        let input = format!(r"{{\rtf1\ansi\pard A{{\*\bkmkstart Name}}B{suffix}}}");
        let package = Package::parse(&input).unwrap();
        let mut edit = package.edit();
        edit.rename_bookmark(0, "Fresh").unwrap();
        assert!(matches!(edit.commit(), Err(Error::Refused(_))));
        assert_eq!(bytes(&package), input);
    }
}

#[test]
fn table_field_instruction_and_empty_markers_do_not_shift_body_bookmarks() {
    let marker = r"{\*\bkmkstart A}AB{\*\bkmkend A}";
    for inside in [
        r"{\*\bkmkstart Inside}",
        r"{\*\bkmkstart Inside}{\*\bkmkend Inside}",
        r"{\b {\*\bkmkstart Inside}{\*\bkmkend Inside}}",
    ] {
        let table = format!(
            r"\trowd\cellx2000\pard\intbl X{{\field{{\*\fldinst {inside}FORMTEXT}}{{\fldrslt Label}}}}\cell\row\pard "
        );
        for before in [true, false] {
            let (prefix, suffix) = if before {
                (table.as_str(), "")
            } else {
                ("", table.as_str())
            };
            let input = format!(
                r"{{\rtf1\ansi\pard {prefix}A{{\*\bkmkstart }}{{\*\bkmkstart{{}}}}{marker}{{\*\bkmkend }}\par{suffix}Z\par}}"
            );
            let source = Package::parse(&input).unwrap();
            assert_eq!(source.raw().bookmarks().bookmarks().len(), 1);
            let mut edit = source.edit();
            edit.rename_bookmark(0, "Next").unwrap();
            let after = edit.commit().unwrap().into_package();
            assert_eq!(
                bytes(&after),
                input.replace(marker, r"{\*\bkmkstart Next}AB{\*\bkmkend Next}")
            );
            assert_eq!(after.raw().bookmarks().get("Next").unwrap().content, "AB");
        }
    }
}

#[test]
fn a_bookmark_cannot_shadow_another_fonts_spelling() {
    for (font, raw, decoded) in [
        (r"\fcharset204", r"X\'c0", "XА"),
        (r"\cpg1251", r"X\'c0", "XА"),
        (r"\fcharset128", r"X\'82\'a0", "Xあ"),
        (r"\cpg932", r"X\'82\'a0", "Xあ"),
    ] {
        let neighbor = format!(r"{{\f1{{\*\bkmkstart {raw}}}Other{{\*\bkmkend {raw}}}}}");
        let target = r"{\*\bkmkstart T\u97?rget}Label{\*\bkmkend T\u97?rget}";
        for (left, right, index) in [
            (target, neighbor.as_str(), 0),
            (neighbor.as_str(), target, 1),
        ] {
            let input = format!(
                r"{{\rtf1\ansi\ansicpg1252{{\fonttbl{{\f0\fnil\fcharset0 Arial;}}{{\f1\fnil{font} Other;}}}}\pard A{left} B{right} End\par}}"
            );
            let source = Package::parse(&input).unwrap();
            let mut edit = source.edit();
            edit.rename_bookmark(index, decoded).unwrap();
            assert!(matches!(edit.commit(), Err(Error::Refused(_))));
            assert_eq!(bytes(&source), input);
            let mut edit = source.edit();
            edit.rename_bookmark(index, "Allowed").unwrap();
            assert_eq!(
                bytes(edit.commit().unwrap().package()),
                input.replace(r"T\u97?rget", "Allowed")
            );
        }
    }
}

#[test]
fn simultaneous_bookmark_renames_cannot_introduce_a_duplicate() {
    let input = r"{\rtf1\ansi\pard {\*\bkmkstart A}One{\*\bkmkend A} {\*\bkmkstart B}Two{\*\bkmkend B}\par}";
    let package = Package::parse(input).unwrap();
    let mut edit = package.edit();
    edit.rename_bookmark(0, "Combined").unwrap();
    edit.rename_bookmark(1, "Combined").unwrap();
    assert!(matches!(edit.commit(), Err(Error::Refused(_))));
    assert_eq!(bytes(&package), input);
}

#[test]
fn an_unrelated_split_dbcs_name_is_preserved_in_either_order() {
    for (page, split) in [
        (932, r"N\'82{}\'a0"),
        (932, r"N\'82{\b \'a0}"),
        (936, r"N\'b9\b0 \'fa"),
        (950, r"N{\'a8}{\'d3}"),
        (949, r"N\'b0{\*\vendor keep}\'a1"),
    ] {
        let neighbor = format!(r"{{\*\bkmkstart {split}}}CD{{\*\bkmkend {split}}}");
        let target = r"{\*\bkmkstart A}AB{\*\bkmkend A}";
        for (left, right, index) in [
            (target, neighbor.as_str(), 0),
            (neighbor.as_str(), target, 1),
        ] {
            let input =
                format!(r"{{\rtf1\ansi\ansicpg{page}\pard Start {left} Tail {right} End\par}}");
            let source = Package::parse(&input).unwrap();
            let mut edit = source.edit();
            edit.rename_bookmark(index, "Next").unwrap();
            let result = edit.commit().unwrap();
            assert_eq!(
                bytes(result.package()),
                input.replace(target, r"{\*\bkmkstart Next}AB{\*\bkmkend Next}")
            );
            assert_eq!(
                bytes(
                    &result
                        .package()
                        .apply(&result.patch().inverse())
                        .unwrap()
                        .into_package()
                ),
                input
            );
        }
    }
}

#[test]
fn an_unresolved_dbcs_name_must_not_alias_an_edited_endpoint() {
    let input = r"{\rtf1\ansi\ansicpg932\pard {\*\bkmkstart A}AB{\*\bkmkend A} Tail {\*\bkmkstart N\'82{}\'a0}CD{\*\bkmkend N\'82{}\'a0} End\par}";
    let package = Package::parse(input).unwrap();
    let mut independent = package.edit();
    independent.rename_bookmark(0, "Newé").unwrap();
    let renamed = independent.commit().unwrap();
    assert!(renamed.package().raw().bookmarks().contains("Newé"));
    for (index, name) in [(0, "Nあ"), (1, "Other")] {
        let mut edit = package.edit();
        edit.rename_bookmark(index, name).unwrap();
        assert!(matches!(edit.commit(), Err(Error::Refused(_))));
        assert_eq!(bytes(&package), input);
    }
}

#[test]
fn bookmark_collisions_include_encoding_changes_inside_the_destination() {
    for spelling in [
        r"\f3 X\'c0",
        r"X\f3 \'c0",
        r"X{\f3 \'c0}",
        r"X\ansicpg1251 \'c0",
        r"X{\ansicpg1251 \'c0}",
        r"\f3 X{\*\future keep}\'c0",
    ] {
        let input = format!(
            r"{{\rtf1\ansi\ansicpg1252{{\fonttbl{{\f0\fnil\fcharset0 Arial;}}{{\f3\fnil\fcharset204 Other;}}}}\pard A{{\*\bkmkstart Target}}B{{\*\bkmkend Target}}C{{\*\bkmkstart {spelling}}}Other{{\*\bkmkend {spelling}}}D\par}}"
        );
        let source = Package::parse(&input).unwrap();
        let mut edit = source.edit();
        edit.rename_bookmark(0, "XА").unwrap();
        assert!(
            matches!(edit.commit(), Err(Error::Refused(_))),
            "{spelling}"
        );
        let mut edit = source.edit();
        edit.rename_bookmark(0, "Independent").unwrap();
        assert_eq!(
            bytes(edit.commit().unwrap().package()),
            input.replace("Target", "Independent")
        );
    }
}

#[test]
fn imported_bookmark_names_are_reserved_without_changing_body_ordinals() {
    let target = r"{\*\bkmkstart T\u97?rget}First{\*\bkmkend T\u97?rget}";
    for wrapper in [
        r"{\field{\*\fldinst PAGE}{\fldrslt @}}",
        r"{\object\objemb{\*\objdata 00}{\result @}}",
        r"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt @}}}",
        r"{\header @}",
        r"{\footnote @}",
        r"{\upr{{\*\ud @}}{\*\ud Safe}}",
    ] {
        for (raw, replacement) in [(r"S\u101?cond", "Second"), (r"R\'c1", "RБ")] {
            let neighbor = wrapper.replace(
                '@',
                &format!(r"{{\f1{{\*\bkmkstart {raw}}}Text{{\*\bkmkend {raw}}}}}"),
            );
            for (left, right) in [(target, neighbor.as_str()), (neighbor.as_str(), target)] {
                let input = format!(
                    r"{{\rtf1\ansi\ansicpg1252{{\fonttbl{{\f0\fnil\fcharset0 Arial;}}{{\f1\fnil\fcharset204 Other;}}}}\pard A{left}B{right}C\par}}"
                );
                let source = Package::parse(&input).unwrap();
                assert_eq!(source.raw().bookmarks().bookmarks().len(), 1);
                let mut edit = source.edit();
                edit.rename_bookmark(0, replacement).unwrap();
                assert!(matches!(edit.commit(), Err(Error::Refused(_))), "{wrapper}");
                assert_eq!(bytes(&source), input);
                let mut edit = source.edit();
                edit.rename_bookmark(0, "Unique").unwrap();
                assert_eq!(
                    bytes(edit.commit().unwrap().package()),
                    input.replace(r"T\u97?rget", "Unique")
                );
            }
        }
    }
}

#[test]
fn skipped_bookmarks_do_not_reserve_names_in_the_document() {
    let input = r"{\rtf1\ansi\pard A{\*\bkmkstart Target}Text{\*\bkmkend Target}B{\*\vendor{\field{\*\fldinst PAGE}{\fldrslt {\*\bkmkstart Second}Hidden{\*\bkmkend Second}}}}C\par}";
    let source = Package::parse(input).unwrap();
    let mut edit = source.edit();
    edit.rename_bookmark(0, "Second").unwrap();
    assert_eq!(
        bytes(edit.commit().unwrap().package()),
        input.replace("Target", "Second")
    );
}

#[test]
fn split_dbcs_uncertainty_starts_after_complete_multibyte_characters() {
    for (page, prefix, split, other, collision) in [
        (932, r"N\'94\'4c", r"\'89{}\'d4", "N花", "N猫花"),
        (
            932,
            r"N\'94\'4c\'94\'4c",
            r"\'89{\b \'d4}",
            "N猫花",
            "N猫猫花",
        ),
        (936, r"N\'cb\'ae", r"\'b9\b0 \'fa", "N国", "N水国"),
        (949, r"N\'b0\'a1", r"\'b3{}\'aa", "N나", "N가나"),
    ] {
        let name = format!("{prefix}{split}");
        let neighbor = format!(r"{{\*\bkmkstart {name}}}Text{{\*\bkmkend {name}}}");
        for reverse in [false, true] {
            let first = r"{\*\bkmkstart A}One{\*\bkmkend A}";
            let (a, b, index) = if reverse {
                (neighbor.as_str(), first, 1)
            } else {
                (first, neighbor.as_str(), 0)
            };
            let input = format!(r"{{\rtf1\ansi\ansicpg{page}\pard {a} Next {b} End\par}}");
            let package = Package::parse(&input).unwrap();
            let mut edit = package.edit();
            edit.rename_bookmark(index, other).unwrap();
            let result = edit.commit().unwrap();
            assert!(bytes(result.package()).contains(&neighbor));
            assert!(result.package().raw().bookmarks().contains(other));
            let mut edit = package.edit();
            edit.rename_bookmark(index, collision).unwrap();
            assert!(matches!(edit.commit(), Err(Error::Refused(_))));
            assert_eq!(bytes(&package), input);
        }
    }
}

#[test]
fn a_skipped_shape_fallback_inside_an_object_does_not_reserve_a_name() {
    let input = r"{\rtf1\ansi\pard X{\*\bkmkstart Live}Text{\*\bkmkend Live}Y{\object\objemb{\*\objdata 00}{\result {\shp{\*\shpinst{\sp{\sn shapeType}{\sv 1}}}{\shprslt {\*\bkmkstart Taken}Image{\*\bkmkend Taken}}}}}Z\par}";
    let package = Package::parse(input).unwrap();
    let mut edit = package.edit();
    edit.rename_bookmark(0, "Taken").unwrap();
    assert_eq!(
        bytes(edit.commit().unwrap().package()),
        input.replace("Live", "Taken")
    );
}

#[test]
fn known_starred_metadata_reserves_bookmark_names_without_body_ordinals() {
    let target = r"{\*\bkmkstart T\u97?rget}First{\*\bkmkend T\u97?rget}";
    for word in [
        "company", "author", "title", "subject", "keywords", "operator", "comment", "doccomm",
    ] {
        let metadata =
            format!(r"{{\info{{\*\{word} {{\*\bkmkstart Other}}Text{{\*\bkmkend Other}}}}}}");
        let input = format!(r"{{\rtf1\ansi{metadata}\pard {target}C\par}}");
        let package = Package::parse(&input).unwrap();
        assert_eq!(package.raw().bookmarks().bookmarks().len(), 1);
        let mut edit = package.edit();
        edit.rename_bookmark(0, "Other").unwrap();
        assert!(matches!(edit.commit(), Err(Error::Refused(_))), "{word}");
        assert_eq!(bytes(&package), input);
        let mut edit = package.edit();
        edit.rename_bookmark(0, "Available").unwrap();
        assert_eq!(
            bytes(edit.commit().unwrap().package()),
            input.replace(r"T\u97?rget", "Available")
        );
    }
}

#[test]
fn only_independently_paired_bookmarks_can_be_renamed() {
    for name in ["Out", r"O\u117?t", "Inner"] {
        let first = r"{\*\bkmkstart O\u117?t}";
        let last = r"{\*\bkmkend Out}";
        let other = format!(r"{{\*\bkmkstart {name}}}two{{\*\bkmkend {name}}}");
        let nested = format!(r"{{\rtf1\ansi\pard Start {first}one{other}three{last} End\par}}");
        let separate = format!(r"{{\rtf1\ansi\pard Start {first}one{last} and {other} End\par}}");
        for i in [0, 1] {
            let package = Package::parse(&nested).unwrap();
            let mut edit = package.edit();
            edit.rename_bookmark(i, "Next").unwrap();
            assert!(matches!(edit.commit(), Err(Error::Refused(_))), "{nested}");
            assert_eq!(bytes(&package), nested);
            let package = Package::parse(&separate).unwrap();
            let mut edit = package.edit();
            edit.rename_bookmark(i, "Next").unwrap();
            let result = edit.commit().unwrap();
            let reopened = Package::parse(&bytes(result.package())).unwrap();
            assert_eq!(
                reopened.raw().bookmarks().get("Next").unwrap().content,
                if i == 0 { "one" } else { "two" }
            );
        }
    }
}

#[test]
fn a_known_bookmark_suffix_distinguishes_names_after_a_split_character() {
    for (page, spelling, different, possible) in [
        (932, r"N\'89{}\'d4Keep", "N花", "N花Keep"),
        (932, r"N\'89{\i \'d4}XYZ", "N花Other", "N花XYZ"),
        (932, r"N\'89{\*\future keep}\'d4Stamp", "NΩ", "N花Stamp"),
        (932, r"N\'94\'4c\'89{}\'d4Keep", "N猫花", "N猫花Keep"),
        (932, r"N\'89{}\'d4\'4b\'65\'65\'70", "N花", "N花Keep"),
        (936, r"N\'b9{}\'faTail", "N国", "N国Tail"),
        (949, r"N\'b3{\i \'aa}End", "N나Other", "N나End"),
    ] {
        let neighbor = format!(r"{{\*\bkmkstart {spelling}}}Text{{\*\bkmkend {spelling}}}");
        for reversed in [true, false] {
            let target = r"{\*\bkmkstart A}Text{\*\bkmkend A}";
            let (first, last, index) = if reversed {
                (neighbor.as_str(), target, 1)
            } else {
                (target, neighbor.as_str(), 0)
            };
            let input = format!(r"{{\rtf1\ansi\ansicpg{page}\pard {first} Next {last} End\par}}");
            let source = Package::parse(&input).unwrap();
            let mut edit = source.edit();
            edit.rename_bookmark(index, different).unwrap();
            let result = edit.commit().unwrap();
            assert!(bytes(result.package()).contains(&neighbor));
            assert!(result.package().raw().bookmarks().contains(different));
            let mut edit = source.edit();
            edit.rename_bookmark(index, possible).unwrap();
            assert!(
                matches!(edit.commit(), Err(Error::Refused(_))),
                "{spelling}"
            );
            assert_eq!(bytes(&source), input);
        }
    }
}

#[test]
fn distinct_interleaved_ranges_keep_their_original_name_and_endpoint_order() {
    let input = r"{\rtf1\ansi\pard Start {\*\bkmkstart One}a{\*\bkmkstart Two}b{\*\bkmkend One}c{\*\bkmkend Two} End\par}";
    for (i, old) in [(0, "One"), (1, "Two")] {
        let package = Package::parse(input).unwrap();
        let mut edit = package.edit();
        edit.rename_bookmark(i, "Next").unwrap();
        let result = edit.commit().unwrap();
        assert_eq!(bytes(result.package()), input.replace(old, "Next"));
    }
}

#[test]
fn form_field_names_share_the_imported_bookmark_namespace() {
    let target = r"{\*\bkmkstart O\u110?e}Text{\*\bkmkend O\u110?e}";
    let data = r"{\*\datafield 66800000000000000944726f70646f776e31000000000000000000000000000c000300030000000a00060008000a00017801760164}";
    let field =
        r"{\*\formfield{\fftype2\ffhaslistbox{\*\ffname Dropd\u111?wn1}{\*\ffl x}{\*\ffl v}}}";
    for (extra, name) in [(field, "Dropdown1"), (data, "Dropdown1"), ("", "Bookmark")] {
        let form = format!(r"{{\field\fldpriv{{\*\fldinst FORMDROPDOWN {extra}}}{{\fldrslt }}}}");
        for body in [format!("{form}{target}"), format!("{target}{form}")] {
            let input = format!(r"{{\rtf1\ansi\pard A{body}B\par}}");
            let package = Package::parse(&input).unwrap();
            let mut edit = package.edit();
            edit.rename_bookmark(0, name).unwrap();
            assert!(matches!(edit.commit(), Err(Error::Refused(_))), "{input}");
            let mut edit = package.edit();
            edit.rename_bookmark(0, "Free").unwrap();
            assert_eq!(
                bytes(edit.commit().unwrap().package()),
                input.replace(r"O\u110?e", "Free")
            );
        }
    }
}

#[test]
fn automatically_numbered_form_names_are_already_reserved() {
    let form = r"{\field\fldpriv{\*\fldinst FORMDROPDOWN }{\fldrslt }}";
    let input =
        format!(r"{{\rtf1\ansi\pard {form}A{form}B{{\*\bkmkstart Mark}}X{{\*\bkmkend Mark}}\par}}");
    let doc = Package::parse(&input).unwrap();
    let mut edit = doc.edit();
    edit.rename_bookmark(0, "Bookmark_Copy_1").unwrap();
    assert!(matches!(edit.commit(), Err(Error::Refused(_))));
    assert_eq!(bytes(&doc), input);
}

#[test]
fn an_orphan_end_can_consume_the_selected_bookmark_start() {
    for name in ["Out", r"O\u117?t"] {
        for fragment in [
            r"{\*\bkmkend In}",
            r"{\field{\*\fldinst PAGE}{\fldrslt {\*\bkmkend In}}}",
        ] {
            let input = format!(
                r"{{\rtf1\ansi\pard Start {{\*\bkmkstart {name}}}one{fragment}two{{\*\bkmkend {name}}}three End\par}}"
            );
            let doc = Package::parse(&input).unwrap();
            let mut edit = doc.edit();
            edit.rename_bookmark(0, "Next").unwrap();
            assert!(matches!(edit.commit(), Err(Error::Refused(_))));
            assert_eq!(bytes(&doc), input);
        }
    }
}

#[test]
fn imported_ends_and_incomplete_inline_stories_cannot_shift_a_body_range() {
    for name in ["Outer", r"\u79?uter"] {
        let start = format!(r"{{\*\bkmkstart {name}}}");
        let end = format!(r"{{\*\bkmkend {name}}}");
        for body in [
            format!(r"{start}A{{\info{{\*\company {{\*\bkmkend Other}}}}}}B{end}"),
            format!(r"{start}A{{\upr{{X{{\*\ud {end}}}}}{{\*\ud Safe}}}}B{end}"),
            format!(r"{{\footnote {{\*\bkmkstart Inner}}Text}}{start}AB{end}"),
            format!(r"{{\footnote {{\*\bkmkend Inner}}Text}}{start}AB{end}"),
            format!(
                r"{{\shp{{\*\shpinst{{\sp{{\sn shapeType}}{{\sv 202}}}}{{\shptxt {{\*\bkmkend X}}A{{\*\bkmkstart X}}}}}}}}{start}AB{end}"
            ),
        ] {
            let input = format!(r"{{\rtf1\ansi\pard Start {body} End\par}}");
            let doc = Package::parse(&input).unwrap();
            let mut edit = doc.edit();
            edit.rename_bookmark(0, "Next").unwrap();
            assert!(matches!(edit.commit(), Err(Error::Refused(_))), "{body}");
            assert_eq!(bytes(&doc), input);
        }
    }
}

#[test]
fn unbound_breaks_in_property_text_do_not_move_a_root_section_reset() {
    for word in [
        "manager",
        "category",
        "hlinkbase",
        "hlfr",
        "buptim",
        "linkval",
        "objname",
        "objalias",
        "objtime",
        "fldtype",
    ] {
        let input = format!(
            r"{{\rtf1\ansi\sectd\cols2 \pard A{{\{word} A\sect B}}X\par\sect\sectd\cols4\pard Tail\par}}"
        );
        let doc = Package::parse(&input).unwrap();
        for (index, previous) in [(0, r"\cols2"), (1, r"\cols4")] {
            let mut edit = doc.edit();
            edit.set_section_values(index, &[SectionValue::Columns(3)])
                .unwrap();
            assert_eq!(
                bytes(edit.commit().unwrap().package()),
                input.replace(previous, r"\cols3"),
                "{word} {index}"
            );
        }
    }
}
