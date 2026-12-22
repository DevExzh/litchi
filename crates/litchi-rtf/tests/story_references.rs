//! Read accessors for story anchors and style/list references.

use litchi_rtf::Package;

const PNG: &str = "89504e470d0a1a0a";

#[test]
fn pictures_between_table_controls_never_create_rows_or_cells() {
    fn layout(package: &Package) -> Vec<Vec<Vec<&str>>> {
        package
            .tables()
            .iter()
            .map(|table| {
                table
                    .rows()
                    .iter()
                    .map(|row| row.cells().iter().map(|cell| cell.text()).collect())
                    .collect()
            })
            .collect()
    }
    for rtf in [
        r"{\rtf1 a\par\pard\intbl\itap2 @\pard b\par}",
        r"{\rtf1 \trowd\cellx3000 \intbl c1\cell @\row\pard b\par}",
        r"{\rtf1 \trowd\cellx3000 \intbl c1\cell\row @\pard b\par}",
        r"{\rtf1 \trowd\cellx3000\cellx6000 \intbl c1\cell c2\cell @\row\trowd\cellx3000\cellx6000 \intbl d1\cell d2\cell\row\pard b\par}",
        r"{\rtf1 \trowd\cellx3000\cellx6000 \intbl c1\cell c2\cell\row @\trowd\cellx3000\cellx6000 \intbl d1\cell d2\cell\row\pard b\par}",
    ] {
        let plain = Package::parse(&rtf.replace('@', "")).unwrap();
        for group in [
            format!(r"{{\pict\pngblip {PNG}}}"),
            format!(r"{{\*\shppict{{\pict\pngblip {PNG}}}}}"),
        ] {
            let illustrated = Package::parse(&rtf.replace('@', &group)).unwrap();
            assert_eq!(layout(&plain), layout(&illustrated), "{rtf}");
            assert_eq!(plain.text(), illustrated.text());
            assert_eq!(illustrated.pictures().len(), 1);
            if let Some(table) = illustrated.tables().first() {
                let last = table.rows()[0].cells().last().unwrap();
                let refs = last.picture_references();
                assert_eq!(refs.len(), 1);
                assert_eq!((refs[0].index, refs[0].position), (0, last.text().len()));
            } else {
                assert_eq!(illustrated.raw().unplaced_cell_pictures(), &[0]);
            }
        }
    }
}

#[test]
fn picture_after_a_nested_cell_terminator_stays_with_that_cell() {
    let source = Package::parse(&format!(
        r"{{\rtf1 \trowd\cellx3000 \intbl o\par\pard\intbl\itap2 n1\nestcell {{\pict\pngblip {PNG}}}{{\*\nesttableprops\trowd\cellx1500\nestrow}}{{\nonesttables\par}}\pard\intbl\itap1 aft\cell\row\pard post\par}}"
    )).unwrap();
    let outer = &source.tables()[0].rows()[0].cells()[0];
    let nested = &outer.nested_tables()[0].table;
    assert_eq!(nested.row_count(), 1);
    assert_eq!(nested.rows()[0].cell_count(), 1);
    let pictures = nested.rows()[0].cells()[0].picture_references();
    assert_eq!(pictures.len(), 1);
    assert_eq!((pictures[0].index, pictures[0].position), (0, 2));
}

#[test]
fn hyperlink_results_exclude_picture_payloads() {
    let source = Package::parse(&format!(
        r#"{{\rtf1 {{\field{{\*\fldinst HYPERLINK "https://example.org"}}{{\fldrslt a{{\pict\pngblip {PNG}}}b}}}}\par}}"#
    )).unwrap();
    assert_eq!(source.fields()[0].result, "ab");
    assert!(source.has_discarded_field_result_controls());
}

#[test]
fn body_pictures_report_their_body_offset() {
    let source = Package::parse(&format!(
        r"{{\rtf1\ansi\pard Lead{{\pict\pngblip\picw10\pich10 {PNG}}}tail\par\trowd\cellx1000\pard\intbl {{\pict\pngblip {PNG}}}\cell\row\pard End{{\pict\pngblip {PNG}}}\par}}"
    ))
    .unwrap();
    assert_eq!(source.pictures().len(), 3);
    assert_eq!(source.text(), "Leadtail\nEnd\n");
    assert_eq!(source.picture_body_offset(0), Some(4));
    // Table-cell pictures are not anchored in the main story.
    assert_eq!(source.picture_body_offset(1), None);
    assert_eq!(source.picture_body_offset(2), Some(12));
    assert_eq!(source.document().picture_body_offset(2), Some(12));
    assert_eq!(source.picture_body_offset(3), None);
}

#[test]
fn paragraphs_and_runs_expose_style_and_list_references() {
    let source = Package::parse(
        r"{\rtf1\ansi{\stylesheet{\s0 Normal;}{\s1 heading 1;}{\*\cs10 Emph;}}{\*\listtable{\list\listtemplateid1{\listlevel\levelnfc0\levelstartat1{\leveltext\'02\'00.;}{\levelnumbers\'01;}}\listid7}}{\*\listoverridetable{\listoverride\listid7\listoverridecount0\ls1}}\pard\s1 Title\par\pard\ls1\ilvl0 Item {\cs10 emph}\par}",
    )
    .unwrap();
    let paragraphs = source.body().paragraphs().collect::<Vec<_>>();
    assert_eq!(paragraphs[0].format().style(), Some(1));
    assert_eq!(paragraphs[0].format().list_override(), None);
    assert_eq!(paragraphs[1].format().style(), None);
    assert_eq!(paragraphs[1].format().list_override(), Some(1));
    assert_eq!(paragraphs[1].format().list_level(), Some(0));
    assert_eq!(paragraphs[1].text_range(), 6..15);
    let runs = paragraphs[1].runs().collect::<Vec<_>>();
    assert_eq!(runs.last().unwrap().text(), "emph");
    assert_eq!(runs.last().unwrap().format().character_style(), Some(10));
    assert_eq!(runs[0].format().character_style(), None);
}

#[test]
fn ftnalt_marks_an_endnote_and_round_trips() {
    let source =
        Package::parse(r"{\rtf1\ansi A{\footnote\chftn Foot}B{\footnote\ftnalt\chftn End}C{\footnote\ftnalt Plain}\par}")
            .unwrap();
    let kinds = source
        .notes()
        .iter()
        .map(|note| {
            (
                note.is_footnote,
                note.content.as_ref(),
                note.reference.as_ref(),
            )
        })
        .collect::<Vec<_>>();
    // `\chftn` carries an explicit reference; an unmarked endnote keeps the
    // endnote default.
    assert_eq!(
        kinds,
        [
            (true, "Foot", "1"),
            (false, "End", "1"),
            (false, "Plain", "i")
        ]
    );
    assert!(source.opaque().is_empty());
    assert_eq!(source.endnotes().count(), 2);
}
