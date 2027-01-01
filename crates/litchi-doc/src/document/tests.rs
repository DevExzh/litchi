//! Focused tests for the document owner.

#[cfg(test)]
mod lazy_auxiliary_tests {
    use crate::builder::Builder;
    use crate::parts::fib::FileInformationBlock;
    use crate::raw::Reader;
    use litchi_ole_common::object::{
        Edit as PackageEditor, Limits, OpenOptions, Package as ObjectPackage, Targets,
    };
    use std::io::Cursor;

    fn open_object(bytes: Vec<u8>) -> PackageEditor {
        ObjectPackage::open_with_options(
            bytes,
            OpenOptions::new()
                .targets(Targets::default())
                .limits(Limits::default()),
        )
        .unwrap()
        .edit()
        .unwrap()
    }

    #[test]
    fn malformed_optional_auxiliary_tables_are_deferred_until_access() {
        let mut writer = Builder::new();
        writer.add_paragraph("Body").expect("fixture paragraph");
        let mut output = Cursor::new(Vec::new());
        writer
            .build()
            .unwrap()
            .write_to(&mut output)
            .expect("fixture DOC");
        let mut package = open_object(output.into_inner());
        let word_path = ["WordDocument".to_string()];
        let mut word = package
            .stream(&word_path)
            .expect("WordDocument stream")
            .to_vec();
        for index in [27usize, 28, 29, 30, 60, 99, 109] {
            let pair = 154 + index * 8;
            word[pair..pair + 4].copy_from_slice(&0u32.to_le_bytes());
            word[pair + 4..pair + 8].copy_from_slice(&1u32.to_le_bytes());
        }
        let pgp_pair = 154 + crate::parts::paragraph_groups::FIB_INDEX_PGP * 8;
        word[pgp_pair + 4..pgp_pair + 8].copy_from_slice(
            &u32::try_from(crate::parts::paragraph_groups::MAX_PGP_BYTES + 1)
                .expect("PGP limit")
                .to_le_bytes(),
        );
        let dofr_pair = 154 + crate::parts::dofr::FIB_INDEX_RG_DOFR * 8;
        word[dofr_pair..dofr_pair + 4].copy_from_slice(&u32::MAX.to_le_bytes());
        package
            .put_stream(&word_path, word)
            .expect("malformed optional pointers");
        let bytes = crate::package::object_edit_bytes(&package).expect("fixture package finish");

        let mut package = Reader::from_reader(Cursor::new(bytes)).expect("package open");
        let document = package
            .document()
            .expect("unrelated document open must not parse optional tables");
        assert!(document.0.paragraph_groups_source.is_err());
        assert!(document.0.dofr_records_source.is_err());
        // The saved selection is validated at open: the one-byte record reads
        // as absent and is recorded.
        assert!(document.saved_selection().unwrap().is_none());
        assert!(document.tolerance_report().defects().iter().any(|defect| {
            defect.defect
                == crate::leniency::Defect::AuxiliaryTable(
                    crate::leniency::AuxiliaryTableDefect::SavedSelection,
                )
                && defect.context == 30
        }));
        let paragraph_error = document
            .paragraph_groups()
            .expect_err("malformed PGP metadata");
        assert_eq!(
            document
                .paragraph_groups()
                .expect_err("cached malformed PGP metadata")
                .to_string(),
            paragraph_error.to_string()
        );
        let dofr_error = document
            .dofr_records()
            .expect_err("malformed RgDofr metadata");
        assert_eq!(
            document
                .dofr_records()
                .expect_err("cached malformed RgDofr metadata")
                .to_string(),
            dofr_error.to_string()
        );
        let print_error = document
            .print_environment()
            .expect_err("malformed print metadata");
        assert_eq!(
            document
                .print_environment()
                .expect_err("cached malformed print metadata")
                .to_string(),
            print_error.to_string()
        );
        assert!(document.vba_signatures().is_err());
    }

    #[test]
    fn deferred_auxiliary_sources_retain_only_selected_ranges() {
        let mut writer = Builder::new();
        writer.add_paragraph("Body").expect("fixture paragraph");
        let mut output = Cursor::new(Vec::new());
        writer
            .build()
            .unwrap()
            .write_to(&mut output)
            .expect("fixture DOC");
        let mut package = open_object(output.into_inner());
        let word_path = ["WordDocument".to_string()];
        let mut word = package
            .stream(&word_path)
            .expect("WordDocument stream")
            .to_vec();
        let fib = FileInformationBlock::parse(&word).expect("fixture FIB");
        let table_name = if fib.which_table_stream() {
            "1Table"
        } else {
            "0Table"
        };
        let table_path = [table_name.to_string()];
        let mut table = package.stream(&table_path).expect("table stream").to_vec();
        let pgp_offset = u32::try_from(table.len()).expect("table offset");
        let pgp = [0u8, 0u8];
        table.extend_from_slice(&pgp);
        table.extend(std::iter::repeat_n(0xA5, 1024 * 1024));
        package
            .put_stream(&table_path, table.clone())
            .expect("expanded table stream");

        for index in [
            crate::parts::print_environment::FIB_INDEX_PR_DRVR,
            crate::parts::print_environment::FIB_INDEX_PR_ENV_PORT,
            crate::parts::print_environment::FIB_INDEX_PR_ENV_LAND,
            crate::parts::dofr::FIB_INDEX_RG_DOFR,
        ] {
            let pointer = 154 + index * 8;
            word[pointer..pointer + 8].fill(0);
        }
        let pointer = 154 + crate::parts::paragraph_groups::FIB_INDEX_PGP * 8;
        word[pointer..pointer + 4].copy_from_slice(&pgp_offset.to_le_bytes());
        word[pointer + 4..pointer + 8]
            .copy_from_slice(&(u32::try_from(pgp.len()).expect("PGP length")).to_le_bytes());
        package.put_stream(&word_path, word).expect("PGP pointer");
        let bytes = crate::package::object_edit_bytes(&package).expect("fixture package finish");

        let mut package = Reader::from_reader(Cursor::new(bytes)).expect("package open");
        let document = package.document().expect("document open");
        let source = document
            .0
            .paragraph_groups_source
            .as_ref()
            .expect("PGP range capture")
            .as_ref()
            .expect("PGP range present");
        assert_eq!(source, &pgp);
        assert!(source.len() < table.len());
        assert!(
            document
                .paragraph_groups()
                .expect("lazy PGP parse")
                .expect("PGP metadata")
                .is_empty()
        );
        assert!(matches!(&document.0.dofr_records_source, Ok(None)));
    }
}

#[cfg(all(test, feature = "equation"))]
mod embedded_equation_tests {
    use crate::Document;
    use std::collections::HashMap;

    /// MTEF 3 holding the MathType math-font character `=`.
    const EQUALS: [u8; 10] = [0x03, 0x01, 0x01, 0x03, 0x00, 0x02, 0x86, 0x3d, 0x00, 0x00];

    #[test]
    fn undecodable_equations_get_no_latex_and_are_reported_by_storage_id() {
        let mut inputs = HashMap::new();
        inputs.insert("_17".to_string(), vec![0xAA; 7]);
        inputs.insert("_5".to_string(), vec![0xBB; 13]);
        inputs.insert("_9".to_string(), EQUALS.to_vec());

        let (equations, undecodable) = Document::decode_equations(&inputs);
        assert_eq!(equations.len(), 1);
        assert_eq!(&*equations["_9"], "=");
        assert_eq!(undecodable, [5, 17]);
    }
}

use crate::raw::Reader;
use crate::{Builder, Image, ImageError};
use std::io::Cursor;
use std::path::Path;

#[test]
fn test_extract_png_image_from_doc() {
    let base = Path::new(env!("CARGO_MANIFEST_DIR"))
        .parent()
        .unwrap()
        .parent()
        .unwrap();
    let doc_path = base
        .join("test-data")
        .join("ole")
        .join("doc")
        .join("PngPicture.doc");

    let mut pkg = Reader::open(&doc_path).expect("open doc");
    let doc = pkg.document().expect("load document");
    const PNG_SIGNATURE: [u8; 8] = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A];

    let mut found_signature = doc
        .0
        .word_document
        .windows(PNG_SIGNATURE.len())
        .any(|window| window == PNG_SIGNATURE);

    if let Some(data_stream) = doc.0.data_stream.as_ref() {
        found_signature |= data_stream
            .windows(PNG_SIGNATURE.len())
            .any(|window| window == PNG_SIGNATURE);
    }

    assert!(
        found_signature,
        "expected PNG signature in document streams"
    );
}

#[test]
fn opened_document_exposes_versioned_document_properties() {
    let mut writer = Builder::new();
    writer.add_paragraph("Body").unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    let mut package = Reader::from_reader(Cursor::new(output.into_inner())).unwrap();
    let document = package.document().expect("load document");
    let properties = document
        .document_properties()
        .expect("valid DopBase")
        .expect("document carries a Dop");

    assert_eq!(
        properties.to_bytes().unwrap().len(),
        properties.version().byte_len()
    );
    assert!(matches!(
        properties
            .versioned()
            .expect("valid versioned Dop extension"),
        crate::VersionedDocumentProperties::Word2002(_)
    ));
}

#[test]
fn test_image_data_with_invalid_offset() {
    let base = Path::new(env!("CARGO_MANIFEST_DIR"))
        .parent()
        .unwrap()
        .parent()
        .unwrap();
    let doc_path = base
        .join("test-data")
        .join("ole")
        .join("doc")
        .join("PngPicture.doc");

    let mut pkg = Reader::open(&doc_path).expect("open doc");
    let doc = pkg.document().expect("load document");

    let img = Image::new(u32::MAX);
    let err = doc.image_data(&img).expect_err("expected invalid offset");
    assert!(matches!(err, ImageError::InvalidPicOffset(_)));
}

/// Word 6.0 and Word 95 keep the structures MS-DOC places in a table
/// stream inside `WordDocument`, so they have no `0Table`/`1Table`. The
/// reader opens them through the Word 6 FIB instead of looking for one.
#[test]
fn word_6_documents_read_without_a_table_stream() {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/ole/doc/word6-no-table-stream.doc");
    let mut package = Reader::open(&path).expect("the CFB container opens");

    let document = package.document().expect("a Word 6.0 document reads");
    assert_eq!(document.word_version(), Some(crate::word6::Version::Word6));
    assert!(
        document
            .text()
            .unwrap()
            .contains("The quick brown fox jumps over the lazy dog")
    );
}

#[test]
fn note_references_stop_before_the_host_paragraph_break() {
    use crate::parts::chp::VerticalPosition;
    use crate::writer::{CharacterFormatting, FootnoteEntry};
    let mut writer = Builder::new();
    let reference = writer.add_footnote_with_marks(
        FootnoteEntry::new(1, "one", 1),
        Vec::new(),
        CharacterFormatting {
            superscript: Some(true),
            font_size: Some(34),
            ..Default::default()
        }
        .into(),
        Default::default(),
        CharacterFormatting {
            font_size: Some(22),
            ..Default::default()
        }
        .into(),
    );
    writer
        .add_note_host("A", Default::default(), Default::default(), reference)
        .unwrap();
    writer.add_paragraph("B").unwrap();
    writer.add_endnote(FootnoteEntry::new(4, "two", 1));
    let doc = writer.build().unwrap().document();
    use crate::body_text::Story;
    for (story, notes) in [
        (Story::Footnote, doc.footnotes().unwrap()),
        (Story::Endnote, doc.endnotes().unwrap()),
    ] {
        assert!(
            doc.note_texts_for_conversion(story)
                .eq(notes.iter().map(|note| (note.number, note.text())))
        );
    }
    let runs = doc.0.chp_bin_table.as_ref().unwrap().runs();
    for cp in [1, 4] {
        let reference = runs.iter().find(|r| r.start_cp == cp).unwrap();
        assert!(reference.properties.is_spec);
        assert_eq!(reference.end_cp, cp + 1);
        let cr = runs.iter().find(|r| r.start_cp == cp + 1).unwrap();
        assert!(!cr.properties.is_spec);
        if cp == 1 {
            assert_eq!(
                reference.properties.vertical_position,
                VerticalPosition::Superscript
            );
            assert_eq!(reference.properties.font_size, Some(34));
            assert_ne!(
                cr.properties.vertical_position,
                VerticalPosition::Superscript
            );
            assert_eq!(cr.properties.font_size, Some(22));
        }
    }
}

#[test]
fn an_unresolved_header_anchor_cannot_select_a_partial_watermark() {
    let package = crate::Package::from_bytes(include_bytes!(
        "../../../../test-data/word/watermarks/text.doc"
    ))
    .unwrap();
    let doc = package.document();
    let wire = doc.0.drawing_images.bytes().unwrap();
    let mut anchors = doc.header_shape_positions().to_vec();
    for id in [anchors[0].spa.shape_id, u32::MAX] {
        anchors[1].spa.shape_id = id;
        assert!(crate::tracked_revision::header_watermarks(wire, &anchors, &|_| true).is_err());
    }
}
