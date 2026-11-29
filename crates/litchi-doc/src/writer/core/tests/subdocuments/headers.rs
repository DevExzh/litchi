use super::super::support::*;

#[test]
fn test_headers_and_footers() {
    let mut writer = Builder::new();
    writer.set_odd_header("Odd Header");
    writer.set_even_header("Even Header");
    writer.set_first_header("First Header");
    writer.set_odd_footer("Odd Footer");
    writer.set_even_footer("Even Footer");
    writer.set_first_footer("First Footer");
    fn first_run(blocks: &[HeaderFooterBlockData]) -> &str {
        match &blocks[0] {
            HeaderFooterBlockData::Paragraph(paragraph) => &paragraph.runs[0].text,
            HeaderFooterBlockData::Table(_) => panic!("expected paragraph"),
        }
    }
    assert_eq!(first_run(writer.header_odd.as_ref().unwrap()), "Odd Header");
    assert_eq!(
        first_run(writer.header_even.as_ref().unwrap()),
        "Even Header"
    );
    assert_eq!(
        first_run(writer.header_first.as_ref().unwrap()),
        "First Header"
    );
    assert_eq!(first_run(writer.footer_odd.as_ref().unwrap()), "Odd Footer");
    assert_eq!(
        first_run(writer.footer_even.as_ref().unwrap()),
        "Even Footer"
    );
    assert_eq!(
        first_run(writer.footer_first.as_ref().unwrap()),
        "First Footer"
    );
}

#[test]
fn header_tables_keep_neighbor_paragraphs_and_cells() {
    let mut writer = Builder::new();
    let row = HeaderFooterTableRow {
        formatting: crate::writer::TableRow {
            cells: vec![
                crate::writer::TableCell {
                    width: 1800,
                    ..crate::writer::TableCell::default()
                },
                crate::writer::TableCell {
                    width: 1800,
                    ..crate::writer::TableCell::default()
                },
            ],
            ..crate::writer::TableRow::default()
        },
        cells: vec![
            HeaderFooterTableCell {
                blocks: vec![HeaderFooterBlock::Paragraph(HeaderFooterParagraph::plain(
                    "left",
                ))],
            },
            HeaderFooterTableCell {
                blocks: vec![HeaderFooterBlock::Paragraph(HeaderFooterParagraph::plain(
                    "right",
                ))],
            },
        ],
    };
    writer
        .set_section_header_footer_blocks(
            0,
            SectionHeaderFooterKind::OddHeader,
            vec![
                HeaderFooterBlock::Paragraph(HeaderFooterParagraph::plain("before")),
                HeaderFooterBlock::Table(HeaderFooterTable { rows: vec![row] }),
                HeaderFooterBlock::Paragraph(HeaderFooterParagraph::plain("after")),
            ],
        )
        .unwrap();
    let package = writer.build().unwrap();
    let bytes = package.to_bytes().unwrap();
    let package = crate::Package::from_bytes(&bytes).unwrap();
    let document = package.document();
    let blocks = document
        .story_blocks(crate::body_text::Story::Header)
        .unwrap();
    assert!(
        blocks
            .iter()
            .any(|block| block.kind() == crate::StoryBlockKind::Table)
    );
    let paragraphs = document
        .story_paragraphs(crate::body_text::Story::Header)
        .unwrap();
    let text: Vec<_> = paragraphs
        .iter()
        .map(|paragraph| paragraph.text().unwrap())
        .collect();
    assert!(text.iter().any(|text| *text == "before"));
    assert!(text.iter().any(|text| *text == "left"));
    assert!(text.iter().any(|text| *text == "right"));
    assert!(text.iter().any(|text| *text == "after"));
}

#[test]
fn header_table_mixed_picture_items_keep_inline_and_floating_wires() {
    let picture_bytes =
        include_bytes!("../../../../../../../test-data/officecli/examples/word/pictures-logo.png");
    let picture = crate::writer::images::Picture::new(picture_bytes.to_vec()).unwrap();
    let row = HeaderFooterTableRow {
        formatting: crate::writer::TableRow {
            cells: vec![crate::writer::TableCell {
                width: 2880,
                ..crate::writer::TableCell::default()
            }],
            ..crate::writer::TableRow::default()
        },
        cells: vec![HeaderFooterTableCell {
            blocks: vec![HeaderFooterBlock::Paragraph(
                HeaderFooterParagraph::from_items(
                    vec![
                        ParagraphItem::Picture(picture.clone(), CharacterFormatting::default()),
                        ParagraphItem::FloatingPicture(
                            picture,
                            crate::writer::images::FloatingPosition::new(120, 240),
                            CharacterFormatting::default(),
                        ),
                    ],
                    ParagraphFormatting::default(),
                ),
            )],
        }],
    };
    let mut writer = Builder::new();
    writer
        .set_section_header_footer_blocks(
            0,
            SectionHeaderFooterKind::OddHeader,
            vec![HeaderFooterBlock::Table(HeaderFooterTable {
                rows: vec![row],
            })],
        )
        .unwrap();
    let package = writer.build().unwrap();
    let bytes = package.to_bytes().unwrap();
    let package = crate::Package::from_bytes(&bytes).unwrap();
    let document = package.document();
    assert_eq!(document.header_shape_positions().len(), 1);
    assert_eq!(document.header_shape_positions()[0].spa.left, 120);
    assert_eq!(document.header_shape_positions()[0].spa.top, 240);
    let header = document
        .story_paragraphs(crate::body_text::Story::Header)
        .unwrap();
    assert!(
        header
            .iter()
            .any(|paragraph| paragraph.text().unwrap().is_empty())
    );
}

#[test]
fn section_header_slots_preserve_inheritance_and_explicit_reset() {
    let mut writer = Builder::new();
    writer.add_paragraph("one").unwrap();
    writer.add_section_break_at_cp(4).unwrap();
    writer.add_paragraph("two").unwrap();
    writer.add_section_break_at_cp(8).unwrap();
    writer.add_paragraph("three").unwrap();
    writer
        .set_section_header_footer_blocks(
            0,
            SectionHeaderFooterKind::OddHeader,
            vec![HeaderFooterBlock::Paragraph(HeaderFooterParagraph::plain(
                "first",
            ))],
        )
        .unwrap();
    writer
        .set_section_header_footer_blocks(
            2,
            SectionHeaderFooterKind::OddHeader,
            vec![HeaderFooterBlock::Paragraph(HeaderFooterParagraph::plain(
                "third",
            ))],
        )
        .unwrap();
    let package = writer.build().unwrap();
    let bytes = package.to_bytes().unwrap();
    let package = crate::Package::from_bytes(&bytes).unwrap();
    let document = package.document();
    let kind = crate::parts::headers::HeaderFooterType::OddPageHeader;
    let slots = document.header_footer_slots();
    let odd: Vec<_> = slots.iter().filter(|slot| slot.kind() == kind).collect();
    assert_eq!(odd.len(), 3);
    assert_eq!(odd[0].source_section().unwrap().get(), 0);
    assert_eq!(odd[1].source_section().unwrap().get(), 0);
    assert_eq!(odd[2].source_section().unwrap().get(), 2);
    assert_eq!(
        document
            .section_header_footer(litchi_core::Position::new(1), kind)
            .unwrap()
            .unwrap()
            .text()
            .trim_end_matches('\r'),
        "first"
    );
    assert_eq!(
        document
            .section_header_footer(litchi_core::Position::new(2), kind)
            .unwrap()
            .unwrap()
            .text()
            .trim_end_matches('\r'),
        "third"
    );
}

#[cfg(test)]
mod header_kind_tests {
    pub(super) use super::super::super::support::*;

    #[test]
    fn header_kinds_map_to_plcfhdd_slots() {
        assert_eq!(HeaderKind::Odd.slot(), HEADER_SLOT_ODD);
        assert_eq!(HeaderKind::Even.slot(), HEADER_SLOT_EVEN);
        assert_eq!(HeaderKind::FirstPage.slot(), HEADER_SLOT_FIRST);
        // The writer's slot assignment matches the MS-DOC PlcfHdd layout:
        // even header 6, odd header 7, first-page header 10.
        assert_eq!(
            (HEADER_SLOT_EVEN, HEADER_SLOT_ODD, HEADER_SLOT_FIRST),
            (6, 7, 10)
        );
    }

    #[test]
    fn header_shape_ids_use_the_header_cluster() {
        let mut writer = Builder::new();
        writer
            .insert_header_picture(
                HeaderKind::Odd,
                crate::writer::images::Picture::from_parts(
                    vec![0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A],
                    480,
                    240,
                )
                .unwrap(),
                crate::writer::images::FloatingPosition::new(0, 0),
            )
            .unwrap();
        writer
            .insert_header_text_box(
                HeaderKind::Even,
                crate::writer::shapes::Shape::new(
                    crate::writer::shapes::Kind::Rectangle,
                    1440,
                    720,
                )
                .unwrap(),
                crate::writer::images::FloatingPosition::new(0, 0),
                "box",
            )
            .unwrap();
        // One shared cluster for both kinds, in insertion order.
        assert_eq!(writer.header_pictures[0].shape_id, 2049);
        assert_eq!(writer.header_shapes[0].shape_id, 2050);
        // Anchors landed in the right header paragraph lists.
        assert_eq!(writer.header_odd.as_ref().unwrap().len(), 1);
        assert_eq!(writer.header_even.as_ref().unwrap().len(), 1);
        assert!(writer.header_first.is_none());
    }
}
