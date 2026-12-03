//! The one-byte sequence properties of flat Word 2 and Macintosh 4/5 files.

use litchi_doc::parts::numbering::ListFollowCharacter;
use litchi_doc::word6::Word2Defect;
use litchi_doc::{Defect, Package};

#[derive(Clone, Copy)]
enum Dialect {
    Windows,
    Mac,
}

impl Dialect {
    fn word(self, file: &mut [u8], offset: usize, value: u16) {
        let bytes = match self {
            Self::Windows => value.to_le_bytes(),
            Self::Mac => value.to_be_bytes(),
        };
        file[offset..offset + 2].copy_from_slice(&bytes);
    }

    fn long(self, file: &mut [u8], offset: usize, value: usize) {
        let value = u32::try_from(value).unwrap();
        let bytes = match self {
            Self::Windows => value.to_le_bytes(),
            Self::Mac => value.to_be_bytes(),
        };
        file[offset..offset + 4].copy_from_slice(&bytes);
    }

    /// A flat document with contiguous text and one paragraph and one character FKP.
    fn document(self, paragraphs: &[(&str, &[u8])]) -> Vec<u8> {
        let mut file = vec![0u8; 2048];
        let (fc_min, story_lengths, page_counts, chp_pair, pap_pair, mark) = match self {
            Self::Windows => {
                self.word(&mut file, 0, 0xA5DB);
                self.word(&mut file, 2, 0x2D);
                self.word(&mut file, 6, 0x0409);
                self.word(&mut file, 0x13E, 2);
                self.word(&mut file, 0x140, 1);
                (
                    0x18,
                    0x34,
                    0x142,
                    0x58 + 12 * 6,
                    0x58 + 13 * 6,
                    &b"\r\n"[..],
                )
            },
            Self::Mac => {
                self.word(&mut file, 0, 0xFE37);
                self.word(&mut file, 2, 0x23);
                (0x14, 0x24, 0xB8, 0x40 + 9 * 6, 0x40 + 10 * 6, &b"\r"[..])
            },
        };
        let first = 0x180;
        let mut end = first;
        let pap_page = 512;
        let chp_page = 1024;
        let n = paragraphs.len();
        let bx = pap_page + 4 * (n + 1);
        for (index, (text, sprms)) in paragraphs.iter().enumerate() {
            self.long(&mut file, pap_page + 4 * index, end);
            for bytes in [text.as_bytes(), mark] {
                file[end..end + bytes.len()].copy_from_slice(bytes);
                end += bytes.len();
            }
            // The PAPX length counts words after the length byte. The style
            // code and six-byte PHE precede the property group.
            let at = 128 + 16 * index;
            file[bx + index] = u8::try_from(at / 2).unwrap();
            file[pap_page + at] = u8::try_from((7 + sprms.len()).div_ceil(2)).unwrap();
            file[pap_page + at + 8..pap_page + at + 8 + sprms.len()].copy_from_slice(sprms);
        }
        assert!(end <= pap_page);
        self.long(&mut file, pap_page + 4 * n, end);
        file[pap_page + 511] = u8::try_from(n).unwrap();
        self.long(&mut file, chp_page, first);
        self.long(&mut file, chp_page + 4, end);
        file[chp_page + 511] = 1;
        self.long(&mut file, fc_min, first);
        self.long(&mut file, fc_min + 4, end);
        self.long(&mut file, fc_min + 8, 2048);
        self.long(&mut file, story_lengths, end - first);
        self.word(&mut file, page_counts, 1);
        self.word(&mut file, page_counts + 2, 1);
        for (pair, page, at) in [(pap_pair, 1, 1536), (chp_pair, 2, 1548)] {
            self.long(&mut file, pair, at);
            self.word(&mut file, pair + 4, 10);
            self.long(&mut file, at, first);
            self.long(&mut file, at + 4, end);
            self.word(&mut file, at + 8, page);
        }
        file
    }
}

#[test]
fn word2_pauses_continue_the_first_two_outline_levels() {
    let bytes = Dialect::Windows.document(&[
        ("A", &[12, 0, 13, 1]),
        ("B", &[13, 2]),
        ("C", &[13, 2]),
        ("Pause", &[13, 12]),
        ("D", &[13, 2]),
        ("Child", &[13, 3]),
        ("Next child", &[13, 3]),
        ("Pause", &[13, 12]),
        ("New child", &[13, 3]),
        ("Sibling", &[13, 2]),
        ("E", &[13, 1]),
        ("F", &[13, 10]),
        ("G", &[13, 10]),
        ("Plain", &[]),
        ("H", &[13, 10]),
        // LibreOffice leaves "H" unlabeled if it follows "Plain" as the final paragraph.
        ("End", &[]),
    ]);
    let package = Package::from_bytes(&bytes).unwrap();
    let doc = package.document();
    let elements = doc.elements_with_list_labels().unwrap();
    let labels: Vec<_> = elements
        .iter()
        .map(|e| {
            e.label.as_ref().map(|v| {
                let label = v.as_ref().unwrap();
                assert_eq!(label.follow(), ListFollowCharacter::Tab);
                (label.level(), label.text())
            })
        })
        .collect();
    assert_eq!(
        labels,
        [
            Some((0, "1.")),
            Some((1, "1.")),
            Some((1, "2.")),
            None,
            Some((1, "3.")),
            Some((2, "1.")),
            Some((2, "2.")),
            None,
            Some((2, "1.")),
            Some((1, "4.")),
            Some((0, "2.")),
            Some((0, "1.")),
            Some((0, "2.")),
            None,
            Some((0, "1.")),
            None
        ]
    );
    assert!(
        !doc.tolerance_report()
            .defects()
            .iter()
            .any(|d| d.defect == Defect::Word2(Word2Defect::UnresolvedSequenceNumbering))
    );
    assert_eq!(package.to_bytes().unwrap(), bytes);
}

#[test]
fn word2_labels_a_numbered_run_that_starts_in_the_final_paragraph() {
    let numbered = ("Last", &[13, 10][..]);
    for paragraphs in [vec![numbered], vec![("Plain", &[]), numbered]] {
        let bytes = Dialect::Windows.document(&paragraphs);
        let package = Package::from_bytes(&bytes).unwrap();
        let mut elements = package.document().elements_with_list_labels().unwrap();
        assert_eq!(elements.len(), paragraphs.len());
        let last = elements.pop().unwrap();
        assert_eq!(last.label.unwrap().unwrap().text(), "1.");
    }
}

#[test]
fn word2_keeps_the_stored_numbered_run_alongside_its_paragraph_label() {
    let mut bytes = Dialect::Windows.document(&[("1. Typed", &[12, 0, 13, 10])]);
    // Split the character FKP after "1.". Only its first run has a CHPX.
    let page = &mut bytes[1024..1536];
    page.copy_within(4..8, 8);
    Dialect::Windows.long(page, 4, 0x180 + 2);
    page[511] = 2;
    page[12] = 64; // Word offset of the first run's CHPX.
    page[128] = 9;
    page[129 + 8] = 0x80; // fNumRun in CHP byte 8.

    let package = Package::from_bytes(&bytes).unwrap();
    let doc = package.document();
    let elements = doc.elements_with_list_labels().unwrap();
    let litchi_doc::Element::Paragraph(p) = &elements[0].element else {
        panic!("expected paragraph")
    };
    assert_eq!(p.list_label().unwrap().as_ref().unwrap().text(), "1.");
    assert_eq!(p.text().unwrap(), "1. Typed");
    let word2_defects: Vec<_> = doc
        .tolerance_report()
        .defects()
        .iter()
        .filter_map(|d| match d.defect {
            Defect::Word2(defect) => Some(defect),
            _ => None,
        })
        .collect();
    assert_eq!(word2_defects, [Word2Defect::UnresolvedSequenceNumbering]);
}

#[test]
fn word2_unknown_formats_and_mac_sequence_properties_preserve_literal_text() {
    for dialect in [Dialect::Windows, Dialect::Mac] {
        let paragraphs: &[(&str, &[u8])] = &[
            ("1. Typed", &[12, 0, 13, 10]),
            ("II. Typed", &[12, 1, 13, 10]),
            ("Next", &[13, 10]),
            ("* Typed", &[12, 23, 13, 11]),
            ("Plain", &[13, 0]),
        ];
        let bytes = dialect.document(paragraphs);
        let package = Package::from_bytes(&bytes).unwrap();
        let doc = package.document();
        let elements = doc.elements_with_list_labels().unwrap();
        let expected = match dialect {
            Dialect::Windows => [Some("1."), None, Some("3."), None, None],
            Dialect::Mac => [None; 5],
        };
        for ((element, (text, _)), label) in elements.iter().zip(paragraphs).zip(expected) {
            let litchi_doc::Element::Paragraph(p) = &element.element else {
                panic!("expected paragraph")
            };
            assert_eq!(p.text().unwrap(), *text);
            assert_eq!(p.list_label().map(|l| l.as_ref().unwrap().text()), label);
        }
        assert_eq!(
            doc.tolerance_report()
                .defects()
                .iter()
                .filter(|d| d.defect == Defect::Word2(Word2Defect::UnresolvedSequenceNumbering))
                .count(),
            1
        );
        assert_eq!(package.to_bytes().unwrap(), bytes);
    }
}
