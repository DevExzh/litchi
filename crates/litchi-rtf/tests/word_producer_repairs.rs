//! Word producer syntax that the reader repairs and records instead of
//! rejecting, each case reduced from a real-world document.

mod repair_support;

use litchi_rtf::leniency::{Defect, DestinationDefect, FontDefect, ParameterDefect, ReviewDefect};
use litchi_rtf::raw::Tree;

fn parse(source: &str) -> Tree<'static> {
    Tree::parse(source, litchi_rtf::read::OpenOptions::default())
        .unwrap_or_else(|error| panic!("rejected {source}: {error}"))
}

fn records(document: &Tree<'_>, defect: impl Into<Defect>) -> bool {
    let defect = defect.into();
    document
        .tolerance_report()
        .iter()
        .any(|tolerated| tolerated.defect == defect)
}

#[test]
fn pn_list_linkage_controls_are_ignored() {
    let document = parse(r"{\rtf1{\*\pn\pnlvlblt\ilvl0\ls1\pnrnot0\pnf0{\pntxtb x}}Item\par}");
    assert_eq!(document.legacy_paragraph_numbering_records().len(), 1);
    assert!(
        !document.legacy_paragraph_numbering_records()[0]
            .revision
            .no_tracking
    );
    assert!(records(&document, DestinationDefect::IgnoredControl));
}

#[test]
fn a_paragraph_mark_inside_a_group_ends_the_paragraph_for_its_parent() {
    // The next paragraph's `{\*\pn ...}` follows the group that ended the
    // previous paragraph.
    let document = parse(
        r"{\rtf1{\*\pn\pnlvlblt{\pntxtb x}}{\fs28 One\par {\pntext x\tab}}\pard{\*\pn\pnlvlblt{\pntxtb x}}Two\par}",
    );
    assert_eq!(document.legacy_paragraph_numbering_records().len(), 2);
    assert!(document.tolerance_report().is_clean());
}

#[test]
fn table_pn_and_section_level_repeats_are_retained_or_ignored() {
    let table =
        parse(r"{\rtf1\trowd\cellx1000\pard\intbl{\*\pn\pnlvlblt{\pntxtb x}}Cell\cell\row}");
    assert!(table.legacy_paragraph_numbering_records().is_empty());
    assert!(records(
        &table,
        DestinationDefect::UninterpretableDestination
    ));

    let repeated = parse(
        r"{\rtf1{\*\pnseclvl1\pndec}{\*\pnseclvl2\pnlcltr}{\*\pnseclvl1\pndec}{\*\pnseclvl2\pnlcltr}Body}",
    );
    assert_eq!(repeated.legacy_section_numbering().levels().len(), 2);
    assert!(repeated.tolerance_report().is_clean());
}

#[test]
fn table_of_contents_controls_and_bookmarks_inside_entry_groups_are_read() {
    let nested = parse(r"{\rtf1{\tc {\b Heading \tcl2}}Body}");
    let litchi_rtf::NavigationEntry::TableOfContents(entry) = &nested.navigation_entries()[0]
    else {
        panic!("expected a table-of-contents entry");
    };
    assert_eq!(entry.level, 2);
    assert!(records(&nested, DestinationDefect::MisplacedEntryControl));

    let bookmarked = parse(r"{\rtf1{\tc {\b {\*\bkmkstart _Toc1}Heading{\*\bkmkend _Toc1}}}Body}");
    assert_eq!(bookmarked.bookmarks().bookmarks().len(), 1);
    assert!(bookmarked.tolerance_report().is_clean());
}

#[test]
fn out_of_range_values_are_clamped_or_ignored() {
    let level = parse(r"{\rtf1\ilvl12 Body}");
    assert_eq!(level.text(), "Body");
    assert!(records(&level, ParameterDefect::OutOfRangeValue));

    for source in [
        r"{\rtf1\trowd\trftsWidth2\trwWidth6199\cellx1000\pard\intbl Cell\cell\row}",
        r"{\rtf1\trowd\clftsWidth2\clwWidth5100\cellx1000\pard\intbl Cell\cell\row}",
    ] {
        repair_support::assert_repaired(source, ParameterDefect::OutOfRangeValue);
    }
}

#[test]
fn legacy_line_properties_before_geometry_are_applied() {
    let document = parse(
        r"{\rtf1{\*\do\dobxpage\dobypage\dodhgt1\dpline\dpptx0\dppty0\dpptx100\dppty0\dplinedash\dpx360\dpy500\dpxsize100\dpysize0\dplinew0}Body}",
    );
    assert_eq!(document.legacy_drawings().len(), 1);
    assert!(records(
        &document,
        DestinationDefect::DrawingPropertiesBeforeGeometry
    ));
}

#[test]
fn undecodable_alternate_font_names_are_substituted() {
    let document = parse(
        r"{\rtf1\ansi\ansicpg1257{\fonttbl{\f0\froman\fcharset186 Batang{\*\falt \'a1\'a7IoU}AA;}}Body}",
    );
    let font = document.font_table().get(0).unwrap();
    assert!(font.alternate_name.as_deref().unwrap().contains('\u{fffd}'));
    assert!(records(&document, FontDefect::UndecodableName));
}

#[test]
fn smart_tags_in_table_cells_are_retained_as_opaque_syntax() {
    let document = parse(
        r"{\rtf1\trowd\cellx1000\pard\intbl{\*\xmlopen\xmlns1{\factoidname City}}Normal{\*\xmlclose}\cell\row}",
    );
    assert!(document.smart_tags().is_empty());
    assert_eq!(document.tables()[0].rows()[0].cells()[0].text(), "Normal");
    assert!(records(&document, DestinationDefect::UnplacedMarkup));
}

#[test]
fn revisions_of_a_break_alone_are_read_as_ordinary_content() {
    let document = parse(r"{\rtf1{\*\revtbl{Unknown;}{A;}} A{\revised\revauth1 \page }B}");
    assert!(document.revisions().is_empty());
    assert!(records(&document, ReviewDefect::RevisionWithoutText));
}

#[test]
fn repeated_tab_positions_merge_and_the_tab_limit_is_typed() {
    let document = parse(r"{\rtf1\tx720\tqc\tx720\tx1440 Body}");
    let paragraph = document.paragraphs()[0];
    assert_eq!(paragraph.tab_stops.len(), 2);
    assert_eq!(
        paragraph.tab_stops.as_slice()[0].alignment,
        litchi_rtf::TabAlignment::Center
    );

    let mut overflowing = String::from(r"{\rtf1");
    for index in 0..=litchi_rtf::MAX_PARAGRAPH_TAB_STOPS {
        overflowing.push_str(&format!(r"\tx{}", (index + 1) * 10));
    }
    overflowing.push_str(" Body}");
    assert!(matches!(
        Tree::parse(&overflowing, litchi_rtf::read::OpenOptions::default()),
        Err(litchi_rtf::Error::LimitExceeded { .. })
    ));
}

#[test]
fn oversized_form_field_text_is_a_typed_limit() {
    let source = format!(
        r"{{\rtf1{{\field{{\*\fldinst FORMTEXT{{\*\formfield{{\fftype0}}}}}}{{\fldrslt {}}}}}}}",
        "x".repeat(65_537)
    );
    assert!(matches!(
        Tree::parse(&source, litchi_rtf::read::OpenOptions::default()),
        Err(litchi_rtf::Error::LimitExceeded { .. })
    ));
}

#[test]
fn empty_nonshppict_pictures_are_retained() {
    let document = parse(
        r"{\rtf1{\nonshppict{\pict\wmetafile8\bliptag1{\*\blipuid 2ab25f8b3f8a5382eb49e26af43a4f5e}}}Body}",
    );
    assert!(document.pictures().is_empty());
    assert_eq!(document.text(), "Body");
    assert!(records(
        &document,
        DestinationDefect::EmptyPictureCompatibility
    ));
}

#[test]
fn uninterpretable_numbering_and_picture_wrappers_are_retained_byte_exact() {
    for source in [
        r"{\rtf1{\*\pn\pnlvlbody\pndec\pnstart1{\pntxta {\field x}}}Body}",
        r"{\rtf1{\*\shppict{\pict\pngblip 00}{\pict\pngblip 00}}Body}",
    ] {
        let package = litchi_rtf::Package::parse(source).unwrap();
        assert_eq!(package.text(), "Body");
        assert_eq!(package.to_bytes().unwrap(), source.as_bytes());
        assert!(package.tolerance_report().iter().any(|tolerated| {
            tolerated.defect == Defect::from(DestinationDefect::UninterpretableDestination)
        }));
    }
}

#[test]
fn soft_breaks_outside_the_body_are_ignored() {
    let document = parse(r"{\rtf1{\header\softline H}Body}");
    assert_eq!(document.text(), "Body");
    assert!(records(&document, DestinationDefect::UnplacedMarkup));
}

#[test]
fn an_overflowing_binary_length_is_a_typed_limit() {
    // The payload must never be read as RTF syntax.
    for source in [
        r"{\rtf1 A\bin99999999999 {}}}B\par}",
        r"{\rtf1 A\bin4294967295 x}",
    ] {
        assert!(
            matches!(
                Tree::parse(source, litchi_rtf::read::OpenOptions::default()),
                Err(litchi_rtf::Error::Limit {
                    kind: litchi_rtf::SourceLimitKind::BinaryBytes,
                    ..
                })
            ),
            "{source}"
        );
    }
}

#[test]
fn an_overflowing_unicode_escape_reads_as_the_replacement_character() {
    let document = parse(r"{\rtf1\uc0\u999999999999 x}");
    assert_eq!(document.text(), "\u{fffd}x");
    assert!(records(&document, ParameterDefect::OverflowingParameter));
}

#[test]
fn numbering_holding_protection_syntax_is_never_retained() {
    for source in [
        r"{\rtf1{\*\pn\pnlvlbody\pndec\pnucrm{\*\password 1234}}X}",
        r"{\rtf1{\*\pn\pnlvlbody\pndec\pnucrm{\*\protusertbl {A;}}}X}",
    ] {
        assert!(
            Tree::parse(source, litchi_rtf::read::OpenOptions::default()).is_err(),
            "{source}"
        );
    }
}

#[test]
fn hsv_whitespace_over_its_limit_is_typed_and_not_retained() {
    let source = format!(
        r"{{\rtf1{{\*\shppict{{\pict{{\*\picprop{{\sp{{\sn fillColor}}{{\sv 255}}{{\*\hsv\caccentone\ctint255\cshade255 {}}}}}}}\pngblip 00}}}}Body}}",
        " ".repeat(4_097)
    );
    assert!(matches!(
        Tree::parse(&source, litchi_rtf::read::OpenOptions::default()),
        Err(litchi_rtf::Error::LimitExceeded { .. })
    ));
}

#[test]
fn numbering_layout_values_are_a_range_check() {
    // A starred out-of-range record is retained as inert syntax; an
    // unstarred one is refused.
    repair_support::assert_repaired(
        r"{\rtf1{\*\pn\pnlvlbody\pndec\pnindent20000000}X}",
        DestinationDefect::UninterpretableDestination,
    );
    assert!(
        Tree::parse(
            r"{\rtf1{\pn\pnlvlbody\pndec\pnindent20000000}X}",
            litchi_rtf::read::OpenOptions::default()
        )
        .is_err()
    );
}

#[test]
fn an_overflowing_negative_binary_length_is_malformed_not_a_byte_count() {
    let Err(error) = Tree::parse(
        r"{\rtf1 A\bin-99999999999 x}",
        litchi_rtf::read::OpenOptions::default(),
    ) else {
        panic!("a negative binary length opened");
    };
    assert!(
        matches!(&error, litchi_rtf::Error::MalformedDocument(message) if message.contains("negative")),
        "{error:?}"
    );
}
