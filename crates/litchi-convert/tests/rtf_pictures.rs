//! Word stores two renditions of a single inline picture.
#![cfg(feature = "rtf")]

use litchi_convert::{FileFormat, Options, convert};

const PNG: &str = "89504e470d0a1a0a0000000d4948445200000001000000010802000000907753de0000000c49444154789c63606060000000040001f61738550000000049454e44ae426082";

#[test]
fn one_picture_per_pair_in_source_order() {
    for first in [PNG, "00", "89504e470d0a1a0a"] {
        let gap = if first == "00" { "\r\n" } else { "" };
        let source = format!(
            r"{{\rtf1 A{{\*\shppict{{\pict\pngblip\picwgoal100 {first}}}}}{gap}{{\nonshppict{{\pict\pngblip\picwgoal200 {PNG}}}}}B}}"
        );
        let out = convert(source.as_bytes(), FileFormat::Docx, &Options::new()).unwrap();
        let pkg = litchi_docx::Package::from_bytes(&out.output).unwrap();
        let xml = pkg.part_xml("/word/document.xml").unwrap().unwrap();
        let xml = std::str::from_utf8(&xml).unwrap();
        assert_eq!(xml.matches("<w:drawing").count(), 1, "{xml}");
        let width = if first == PNG { 100 } else { 200 };
        assert!(xml.contains(&format!("cx=\"{}\"", width * 635)), "{xml}");
        let out = convert(source.as_bytes(), FileFormat::Doc, &Options::new()).unwrap();
        let pkg = litchi_doc::Package::from_bytes(&out.output).unwrap();
        let paras = pkg.document().paragraphs().unwrap();
        assert_eq!(paras[0].text().unwrap(), "A\u{1}B");
    }
}

#[test]
fn doc_displays_mac_pictures_as_png_and_reports_the_conversion() {
    use litchi_convert::{ImageKind, Reason};
    use std::fmt::Write;

    let mut source = String::from(r"{\rtf1 A{\pict\macpict\picwgoal1440\pichgoal720 ");
    for byte in
        include_bytes!("../../../test-data/metafiles/pict/govdocs1-002680-doc-b2e139a62a.pict")
    {
        write!(source, "{byte:02x}").unwrap();
    }
    source.push_str("}B}");
    let out = convert(source.as_bytes(), FileFormat::Doc, &Options::new()).unwrap();
    assert!(out.report.findings().iter().any(|f| matches!(
        f.reason,
        Reason::Transcoded {
            from: ImageKind::Pict,
            to: ImageKind::Png
        }
    )));
    let doc = litchi_doc::Package::from_bytes(&out.output)
        .unwrap()
        .document();
    let p = &doc.paragraphs().unwrap()[0];
    assert_eq!(p.text().unwrap(), "A\u{1}B");
    let runs = p.runs().unwrap();
    let image = doc.image_data(runs[1].image().unwrap()).unwrap();
    assert!(image.data().unwrap().starts_with(b"\x89PNG"));
}

fn picture(width: usize) -> String {
    format!(r"{{\pict\pngblip\picwgoal{width}\pichgoal200 {PNG}}}")
}

fn pair() -> String {
    format!(
        r"{{\*\shppict{}}}{{\nonshppict{}}}",
        picture(100),
        picture(200)
    )
}

fn assert_order(xml: &str, parts: &[&str]) {
    let mut rest = xml;
    for part in parts {
        rest = rest
            .split_once(part)
            .unwrap_or_else(|| panic!("missing {part} in {xml}"))
            .1;
    }
}

fn xml(source: &str, part: &str) -> String {
    let out = convert(source.as_bytes(), FileFormat::Docx, &Options::new()).unwrap();
    let pkg = litchi_docx::Package::from_bytes(&out.output).unwrap();
    let data = pkg.part_xml(&format!("/word/{part}.xml")).unwrap().unwrap();
    String::from_utf8(data.to_vec()).unwrap()
}

#[test]
fn pictures_keep_their_story_and_position() {
    let pair = pair();
    let one = picture(300);
    let input = format!(
        r"{{\rtf1{{\header H1{pair}H2\par}}{{\footer F1{one}F2\par}}Body\chftn{{\footnote\chftn N1{pair}N2}}\chftn{{\footnote\ftnalt\chftn E1{one}E2}}Tail}}"
    );
    assert!(!xml(&input, "document").contains("<w:drawing"));
    for (part, left, right, extent) in [
        ("header1", "H1", "H2", "cx=\"63500\""),
        ("footer1", "F1", "F2", "cx=\"190500\""),
        ("footnotes", "N1", "N2", "cx=\"63500\""),
        ("endnotes", "E1", "E2", "cx=\"190500\""),
    ] {
        let part = xml(&input, part);
        assert_eq!(part.matches("<w:drawing").count(), 1, "{part}");
        assert_order(&part, &[left, "<w:drawing", extent, right]);
    }
    let out = convert(input.as_bytes(), FileFormat::Doc, &Options::new()).unwrap();
    let doc = litchi_doc::Package::from_bytes(&out.output)
        .unwrap()
        .document();
    use litchi_doc::body_text::Story;
    for (story, expected) in [
        (Story::Footnote, "N1\u{1}N2"),
        (Story::Endnote, "E1\u{1}E2"),
    ] {
        let paragraphs = doc.story_paragraphs(story).unwrap();
        assert!(paragraphs[0].text().unwrap().ends_with(expected));
        let runs = paragraphs[0].runs().unwrap();
        assert_eq!(runs.iter().filter(|run| run.has_image()).count(), 1);
    }
    assert!(
        !out.report
            .findings_in(litchi_convert::Category::Images)
            .any(|f| { matches!(f.reason, litchi_convert::Reason::StoryPicture { .. }) })
    );
    #[cfg(feature = "odt")]
    check_odt(&input);
}

#[cfg(feature = "odt")]
fn check_odt(input: &str) {
    let out = convert(input.as_bytes(), FileFormat::Odt, &Options::new()).unwrap();
    let pkg = litchi_odf_common::core::OwnedPackage::from_bytes(out.output).unwrap();
    for (part, left, right) in [
        ("styles.xml", "H1", "H2"),
        ("styles.xml", "F1", "F2"),
        ("content.xml", "N1", "N2"),
        ("content.xml", "E1", "E2"),
    ] {
        let data = pkg.get_file(part).unwrap();
        assert_order(
            std::str::from_utf8(&data).unwrap(),
            &[left, "<draw:image", right],
        );
    }
}

#[test]
fn pictures_between_deletions_keep_their_story_order() {
    let content = format!(
        r"{{\deleted left}}{}{{\deleted middle}}{{\mmath{{\mr x}}}}{}{{\deleted right}}",
        pair(),
        picture(300),
    );
    let input = format!(
        r"{{\rtf1{{\header H{content}I\par}}A{{\footnote N{content}Z}}B{{\*\atnid AB}}{{\*\atnauthor Ann}}\chatn{{\*\annotation{{\*\atnref 1}}C{content}D}}}}"
    );
    for part in ["header1", "footnotes", "comments"] {
        let part = xml(&input, part);
        assert_eq!(part.matches("<w:drawing").count(), 2, "{part}");
        assert_order(
            &part,
            &[">left<", "<w:drawing", ">middle<", "<w:drawing", ">right<"],
        );
    }
}

#[test]
fn adjacent_fields_and_equations_keep_their_order() {
    let pair = pair();
    let one = picture(300);
    let input = format!(
        r"{{\rtf1{{\header \u945?{pair}{{\mmath{{\mr x}}}}{one}{{\field{{\*\fldinst PAGE}}{{\fldrslt 1}}}}{pair}end}}Body}}"
    );
    let part = xml(&input, "header1");
    assert_eq!(part.matches("<w:drawing").count(), 3);
    assert_order(
        &part,
        &[
            "α",
            "<w:drawing",
            "<m:oMath",
            "<w:drawing",
            "PAGE",
            "<w:drawing",
            "end",
        ],
    );
}

#[test]
fn text_box_and_comment_pictures_are_not_body_duplicates() {
    let pair = pair();
    let input = format!(
        r"{{\rtf1 A{{\shp{{\*\shpinst{{\sp{{\sn shapeType}}{{\sv 202}}}}{{\shptxt X1{pair}X2}}}}}}B{{\*\atnid AB}}{{\*\atnauthor Ann}}\chatn{{\*\annotation{{\*\atnref 1}}C1{pair}C2}}D}}"
    );
    for (part, left, right) in [("comments", "C1", "C2"), ("document", "X1", "X2")] {
        let data = xml(&input, part);
        assert_eq!(data.matches("<w:drawing").count(), 1, "{data}");
        assert_order(&data, &[left, "<w:drawing", right]);
    }
}

#[test]
fn single_and_paired_cell_pictures_stay_between_their_runs() {
    let input = format!(
        r"{{\rtf1\trowd\cellx2400\cellx4800\pard\intbl A{}B\cell C{}D\cell\row\pard End}}",
        pair(),
        picture(300)
    );
    let data = xml(&input, "document");
    assert_eq!(data.matches("<w:drawing").count(), 2);
    assert_order(
        &data,
        &[
            ">A<",
            "<w:drawing",
            ">B<",
            "</w:tc>",
            ">C<",
            "<w:drawing",
            ">D<",
            "</w:tc>",
            "End",
        ],
    );
    let out = convert(input.as_bytes(), FileFormat::Doc, &Options::new()).unwrap();
    let doc = litchi_doc::Package::from_bytes(&out.output).unwrap();
    let paragraphs = doc.document().paragraphs().unwrap();
    for (index, text) in ["A\u{1}B", "C\u{1}D"].into_iter().enumerate() {
        assert_eq!(paragraphs[index].text().unwrap(), text);
        assert_eq!(paragraphs[index].properties().table_depth(), 1);
    }
}
#[test]
fn two_preferred_pictures_without_fallbacks_survive() {
    let input = format!(
        r"{{\rtf1 A{{\*\shppict{}}}{{\*\shppict{}}}B}}",
        picture(100),
        picture(300)
    );
    let data = xml(&input, "document");
    assert_eq!(data.matches("<w:drawing").count(), 2);
    assert_order(&data, &[">A<", "cx=\"63500\"", "cx=\"190500\"", ">B<"]);
}

#[test]
fn a_nested_cell_can_start_with_a_picture() {
    let source = format!(
        r"{{\rtf1\trowd\cellx5000\pard\intbl Outer{}\par\pard\intbl\itap2 {}Inner\nestcell{{\*\nesttableprops\trowd\cellx2400\nestrow}}{{\nonesttables\par}}\pard\intbl\itap1 {}After\cell\row}}",
        picture(300),
        pair(),
        picture(400)
    );
    let data = xml(&source, "document");
    assert_order(
        &data,
        &[
            "Outer",
            "cx=\"190500\"",
            "<w:tbl>",
            "cx=\"63500\"",
            "Inner",
            "</w:tbl>",
            "cx=\"254000\"",
            "After",
        ],
    );
    assert_eq!(data.matches("<w:drawing").count(), 3);
}

#[test]
fn an_isolated_table_flag_keeps_the_wrappers_body_position() {
    let source = format!(
        r"{{\rtf1 Before\par\pard\intbl\itap2 {}\pard After}}",
        pair()
    );
    let data = xml(&source, "document");
    assert_order(&data, &["Before", "<w:drawing", "After"]);
    assert!(!data.contains("<w:tbl>"));
}

#[test]
fn invalid_wrappers_do_not_publish_a_partial_picture() {
    let pic = picture(300);
    for wrapper in [
        format!(r"\shppict{pic}"),
        format!(r"\*\shppict1{pic}"),
        format!(r"\*\shppict{pic}{pic}"),
        format!(r"\*\shppict{pic} tail"),
    ] {
        let source = format!(r"{{\rtf1{{\header before{{{wrapper}}}after}}body}}");
        for part in ["header1", "document"] {
            assert!(!xml(&source, part).contains("<w:drawing"), "{wrapper}");
        }
    }
    let source = format!(
        r"{{\rtf1{{\header A{{\*\shppict{{\pict\pngblip 0}}}}{{\nonshppict{pic}}}B}}body}}"
    );
    assert_order(&xml(&source, "header1"), &[">A<", "cx=\"190500\"", ">B<"]);
}

#[test]
fn doc_cell_marks_do_not_inherit_the_last_picture() {
    use litchi_doc::parts::{
        chp_bin_table::ChpBinTable, fib::FileInformationBlock, piece_table::PieceTable,
    };
    let source = format!(
        r"{{\rtf1\trowd\cellx3000\cellx6000\pard\intbl {}\cell {}\cell\row\pard Tail}}",
        pair(),
        picture(300)
    );
    let out = convert(source.as_bytes(), FileFormat::Doc, &Options::new()).unwrap();
    let mut ole =
        litchi_cfb::OleFile::open(std::io::Cursor::new(out.output), Default::default()).unwrap();
    let word = ole.open_stream(&["WordDocument"]).unwrap();
    let fib = FileInformationBlock::parse(&word).unwrap();
    let table = ole
        .open_stream(&[if fib.which_table_stream() {
            "1Table"
        } else {
            "0Table"
        }])
        .unwrap();
    let part = |index| {
        let (offset, len) = fib.get_table_pointer(index).unwrap();
        &table[offset as usize..(offset + len) as usize]
    };
    let pieces = PieceTable::parse(part(33)).unwrap();
    let chp = ChpBinTable::parse(part(12), &word, &pieces).unwrap();
    let pictures: Vec<_> = chp
        .runs()
        .iter()
        .filter(|r| r.properties.pic_offset.is_some())
        .map(|r| r.start_cp..r.end_cp)
        .collect();
    assert_eq!(pictures, [0..1, 2..3]);
}
